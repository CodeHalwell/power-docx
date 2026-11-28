"""Unit tests for whole-document read-only audit (`power_docx.audit`)."""

from __future__ import annotations

import json
import struct
import zlib
from io import BytesIO

from power_docx import Document, audit
from power_docx.audit import AuditReport
from power_docx.shared import Inches


def _png_bytes(width_px: int, height_px: int) -> bytes:
    def chunk(tag: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(tag + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", crc)

    raw = b"\x00" + b"\x00" * width_px
    ihdr = struct.pack(">IIBBBBB", width_px, height_px, 8, 0, 0, 0, 0)
    idat = zlib.compress(raw * height_px)
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", ihdr)
        + chunk(b"IDAT", idat)
        + chunk(b"IEND", b"")
    )


class DescribeAudit:
    def it_reports_clean_document_without_mutating_parts_or_xml(self):
        doc = Document()
        doc.add_heading("Overview", level=1)
        doc.add_paragraph("Clean paragraph in default font.")

        pkg = doc.part.package
        assert pkg is not None
        before_xml = doc._element.xml  # pyright: ignore[reportPrivateUsage]
        before_parts = {str(p.partname) for p in pkg.iter_parts()}

        report = audit(doc)

        assert isinstance(report, AuditReport)
        assert report == doc.audit()
        assert report.is_clean
        assert not report.has_errors
        assert report.section_count == 1
        assert report.paragraph_count == 2
        assert report.table_count == 0
        assert report.image_count == 0
        assert report.comment_count == 0
        assert "**No issues found.**" in report.markdown()
        assert doc._element.xml == before_xml  # pyright: ignore[reportPrivateUsage]
        assert {str(p.partname) for p in pkg.iter_parts()} == before_parts

    def it_detects_empty_sections_fonts_large_images_comments_and_lint_issues(self):
        doc = Document()
        p = doc.add_paragraph("Section 0 ")
        r = p.add_run("in exotic font")
        r.font.name = "MyCustomCorporateFont"
        doc.add_comment(r, text="Check font license.", author="QA")
        doc.add_table(rows=1, cols=2, col_widths=[Inches(4.0), Inches(4.0)])
        doc.add_picture(BytesIO(_png_bytes(144, 72)))

        # Add an empty second section
        doc.add_section()

        report = audit(doc, size_warn_bytes=10)

        assert not report.is_clean
        assert report.has_errors
        assert report.section_count == 2
        assert report.table_count == 1
        assert report.image_count == 1
        assert report.comment_count == 1
        assert report.empty_sections == [1]
        assert report.font_warnings == ["MyCustomCorporateFont"]
        assert len(report.size_warnings) == 1
        assert len(report.lint_issues) == 1

        md = report.markdown()
        assert "## Lint issues" in md
        assert "## Empty sections" in md
        assert "## Font warnings" in md
        assert "## Large images" in md

        parsed = json.loads(report.to_json())
        assert parsed["has_errors"] is True
        assert parsed["counts"]["comments"] == 1
        assert parsed["empty_sections"] == [1]
        assert parsed["font_warnings"] == ["MyCustomCorporateFont"]

    def it_detects_broken_image_relationships(self):
        doc = Document()
        doc.add_picture(BytesIO(_png_bytes(72, 72)))
        # Drop the image relationship to simulate a broken reference in a corrupt .docx
        img_rids = [
            rId
            for rId, rel in list(doc.part.rels.items())
            if rel.reltype.endswith("/image")
        ]
        for rId in img_rids:
            doc.part.drop_rel(rId)

        report = audit(doc)
        assert report.has_errors
        assert len(report.broken_images) == 1
        assert "Missing image relationship" in report.broken_images[0]
        assert "## Broken images" in report.markdown()
