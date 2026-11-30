"""Unit tests for OOXML schema validation and round-trip fidelity (`power_docx.validation`)."""

from __future__ import annotations

import io
import warnings
import zipfile
from pathlib import Path

import pytest
from lxml import etree

from power_docx import Document, ValidationReport, validate_document
from power_docx.oxml.ns import qn
from power_docx.validation import (
    assert_schema_valid,
    document_bytes,
    iter_schema_violations,
    roundtrip_changes,
    schema_validation_available,
)


def _rewrite_zip_part(data: bytes, part_name: str, new_bytes: bytes | None) -> bytes:
    """Return a copy of zip *data* with *part_name* replaced (or removed if *new_bytes* is None)."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data), "r") as zin, zipfile.ZipFile(out, "w") as zout:
        for item in zin.infolist():
            if item.filename == part_name:
                if new_bytes is not None:
                    zout.writestr(item, new_bytes)
                continue
            zout.writestr(item, zin.read(item.filename))
    return out.getvalue()


def _add_zip_member(data: bytes, member_name: str, payload: bytes) -> bytes:
    """Return a copy of zip *data* with *member_name* appended (even if duplicate)."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data), "r") as zin, zipfile.ZipFile(out, "w") as zout:
        for item in zin.infolist():
            zout.writestr(item, zin.read(item.filename))
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", UserWarning)
            zout.writestr(member_name, payload)
    return out.getvalue()


class DescribeBundledSchemas:
    def it_reports_schema_validation_available_and_matches_ref_xsd_byte_for_byte(self) -> None:
        assert schema_validation_available() is True

        repo_root = Path(__file__).resolve().parent.parent
        ref_dir = repo_root / "ref" / "xsd"
        pkg_dir = repo_root / "src" / "power_docx" / "schemas"
        assert ref_dir.is_dir()
        assert pkg_dir.is_dir()

        ref_files = sorted(p.relative_to(ref_dir) for p in ref_dir.rglob("*.xsd"))
        pkg_files = sorted(p.relative_to(pkg_dir) for p in pkg_dir.rglob("*.xsd"))
        assert pkg_files == ref_files
        for rel in ref_files:
            assert (pkg_dir / rel).read_bytes() == (ref_dir / rel).read_bytes(), (
                f"Packaged XSD {rel} drifted from ref/xsd/{rel}"
            )


class DescribeValidateDocument:
    def it_validates_a_clean_document_and_roundtrips_with_zero_changed_parts(self) -> None:
        doc = Document()
        doc.core_properties.title = "Validation Smoke Test"
        h = doc.add_heading("Section 1", level=1, keep_with_next=True)
        assert h.paragraph_format.keep_with_next is True
        doc.add_paragraph("Clean paragraph text.")

        report = doc.validate()
        assert isinstance(report, ValidationReport)
        assert report.is_valid is True
        assert report.has_errors is False
        assert report.schema_checked is True
        assert report.roundtrip_checked is True
        assert report.schema_violations == []
        assert report.roundtrip_changed_parts == []
        assert report.section_count == 1
        assert report.paragraph_count == 2
        assert "VALID" in report.summary()

        raw = document_bytes(doc)
        assert_schema_valid(raw)

        # Open -> save produces zero semantic changes
        reopened = Document(io.BytesIO(raw))
        assert roundtrip_changes(raw, document_bytes(reopened)) == []

        # to_dict / to_json round-trip cleanly
        payload = report.to_dict()
        assert payload["is_valid"] is True
        assert '"is_valid": true' in report.to_json()

    def it_catches_out_of_order_wml_elements_against_wml_xsd(self) -> None:
        doc = Document()
        p = doc.add_paragraph("Paragraph")
        # Deliberately insert <w:pBdr> AFTER <w:spacing> in <w:pPr> (violates CT_PPrBase sequence)
        pPr = p._p.get_or_add_pPr()  # pyright: ignore[reportPrivateUsage]
        spacing = etree.SubElement(pPr, qn("w:spacing"))
        spacing.set(qn("w:after"), "120")
        pBdr = etree.SubElement(pPr, qn("w:pBdr"))
        left = etree.SubElement(pBdr, qn("w:left"))
        left.set(qn("w:val"), "single")

        raw = document_bytes(doc)
        violations = list(iter_schema_violations(raw))
        assert any(part == "word/document.xml" and "pBdr" in msg for part, msg in violations)

        with pytest.raises(AssertionError, match="OOXML schema violation"):
            assert_schema_valid(raw)

        report = validate_document(raw)
        assert report.is_valid is False
        assert "INVALID" in report.summary()


class DescribeRepairTriggerChecks:
    def it_detects_duplicate_zip_members_and_forbidden_dtd_declarations(self) -> None:
        base = document_bytes(Document())

        dup = _add_zip_member(base, "word/document.xml", b"<w:document/>")
        dup_v = list(iter_schema_violations(dup))
        assert any("appears more than once" in msg for _, msg in dup_v)

        dtd_xml = (
            b'<?xml version="1.0" encoding="UTF-8"?>\n'
            b'<!DOCTYPE root [<!ENTITY x "boom">]>\n'
            b'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>'
        )
        dtd_pkg = _rewrite_zip_part(base, "word/document.xml", dtd_xml)
        dtd_v = list(iter_schema_violations(dtd_pkg))
        assert any("declares a DTD" in msg for _, msg in dtd_v)

    def it_detects_missing_content_types_and_dangling_or_mistyped_relationships(self) -> None:
        base = document_bytes(Document())

        # Unregistered part missing from [Content_Types].xml
        orphan_ct = _add_zip_member(base, "word/custom.fooext", b"hello")
        ct_v = list(iter_schema_violations(orphan_ct))
        assert any(part == "word/custom.fooext" and "Content_Types" in msg for part, msg in ct_v)

        # Dangling relationship target in word/_rels/document.xml.rels
        with zipfile.ZipFile(io.BytesIO(base)) as z:
            rels = etree.fromstring(z.read("word/_rels/document.xml.rels"))
        rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
        bad_rel = etree.SubElement(rels, f"{{{rel_ns}}}Relationship")
        bad_rel.set("Id", "rId999")
        bad_rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header")
        bad_rel.set("Target", "header999.xml")
        dangling_pkg = _rewrite_zip_part(
            base,
            "word/_rels/document.xml.rels",
            etree.tostring(rels, xml_declaration=True, encoding="UTF-8"),
        )
        rel_v = list(iter_schema_violations(dangling_pkg))
        assert any("targets missing part" in msg and "rId999" in msg for _, msg in rel_v)

        # Wrong relationship type on headerReference (pointing at styles.xml rId)
        doc = Document()
        doc.sections[0].header.paragraphs[0].text = "Hdr"
        hdr_bytes = document_bytes(doc)
        with zipfile.ZipFile(io.BytesIO(hdr_bytes)) as z:
            doc_xml = etree.fromstring(z.read("word/document.xml"))
            rels_xml = etree.fromstring(z.read("word/_rels/document.xml.rels"))
        styles_rid = next(
            el.get("Id")
            for el in rels_xml.iter(f"{{{rel_ns}}}Relationship")
            if (el.get("Type") or "").endswith("/styles")
        )
        assert styles_rid is not None
        r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        hdr_ref = next(doc_xml.iter(qn("w:headerReference")))
        hdr_ref.set(f"{{{r_ns}}}id", styles_rid)
        mistyped_pkg = _rewrite_zip_part(
            hdr_bytes,
            "word/document.xml",
            etree.tostring(doc_xml, xml_declaration=True, encoding="UTF-8"),
        )
        mistyped_v = list(iter_schema_violations(mistyped_pkg))
        assert any("expected .../header" in msg for _, msg in mistyped_v)

    def it_detects_dangling_comment_references_and_duplicate_docpr_ids(self) -> None:
        doc = Document()
        p = doc.add_paragraph("Annotated text")
        doc.add_comment(p.runs[0], text="Note", author="Tester")
        raw = document_bytes(doc)

        # Corrupt comment ID in word/comments.xml so document.xml reference dangles
        with zipfile.ZipFile(io.BytesIO(raw)) as z:
            c_xml = etree.fromstring(z.read("word/comments.xml"))
        c_el = next(c_xml.iter(qn("w:comment")))
        c_el.set(qn("w:id"), "777")
        broken_c = _rewrite_zip_part(
            raw,
            "word/comments.xml",
            etree.tostring(c_xml, xml_declaration=True, encoding="UTF-8"),
        )
        c_v = list(iter_schema_violations(broken_c))
        assert any("no matching w:comment" in msg for _, msg in c_v)

        # Duplicate wp:docPr id inside word/document.xml
        import struct
        import zlib

        def _tiny_png() -> bytes:
            def chunk(tag: bytes, payload: bytes) -> bytes:
                crc = zlib.crc32(tag + payload) & 0xFFFFFFFF
                return struct.pack(">I", len(payload)) + tag + payload + struct.pack(">I", crc)

            ihdr = struct.pack(">IIBBBBB", 4, 4, 8, 2, 0, 0, 0)
            body = b"".join(b"\x00" + b"\x11\x22\x33" * 4 for _ in range(4))
            return (
                b"\x89PNG\r\n\x1a\n"
                + chunk(b"IHDR", ihdr)
                + chunk(b"IDAT", zlib.compress(body))
                + chunk(b"IEND", b"")
            )

        pic_doc = Document()
        pic_doc.add_picture(io.BytesIO(_tiny_png()))
        pic_doc.add_picture(io.BytesIO(_tiny_png()))
        pic_bytes = document_bytes(pic_doc)
        with zipfile.ZipFile(io.BytesIO(pic_bytes)) as z:
            pic_xml = etree.fromstring(z.read("word/document.xml"))
        wp_ns = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
        doc_prs = list(pic_xml.iter(f"{{{wp_ns}}}docPr"))
        assert len(doc_prs) == 2
        doc_prs[1].set("id", doc_prs[0].get("id") or "1")
        dup_id_pkg = _rewrite_zip_part(
            pic_bytes,
            "word/document.xml",
            etree.tostring(pic_xml, xml_declaration=True, encoding="UTF-8"),
        )
        id_v = list(iter_schema_violations(dup_id_pkg))
        assert any("duplicate wp:docPr id" in msg for _, msg in id_v)
