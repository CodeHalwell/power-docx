"""Step definitions for Phase 8 validation and round-trip gates."""

from __future__ import annotations

import io
import struct
import zlib

from behave import given, then, when
from lxml import etree

from power_docx import Document, validate_document
from power_docx.design import report as report_recipe
from power_docx.oxml.ns import qn
from power_docx.validation import assert_schema_valid, document_bytes, iter_schema_violations


def _tiny_png() -> bytes:
    def chunk(tag: bytes, payload: bytes) -> bytes:
        crc = zlib.crc32(tag + payload) & 0xFFFFFFFF
        return struct.pack(">I", len(payload)) + tag + payload + struct.pack(">I", crc)

    ihdr = struct.pack(">IIBBBBB", 16, 12, 8, 2, 0, 0, 0)
    raw = b"".join(b"\x00" + b"\x1E\x40\xAF" * 16 for _ in range(12))
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", ihdr)
        + chunk(b"IDAT", zlib.compress(raw))
        + chunk(b"IEND", b"")
    )


@given("a rich Word document with styles, tables, images, headers, footers, and comments")
def given_rich_valid_document(context):
    doc = report_recipe(
        title="Validation Gate Report",
        subtitle="Schema + Round-Trip",
        author="Engineering",
        executive_summary="All XML parts conform to ECMA-376.",
        key_metrics=[("Schemas", "Valid"), ("Round-trip", "Clean")],
        tokens="corporate_navy",
    )
    p = doc.add_paragraph("Annotated finding.")
    doc.add_comment(p.runs[0], text="Reviewed.", author="QA", initials="QA")
    doc.add_picture(io.BytesIO(_tiny_png()), fit_to_width=True)
    context.val_doc = doc


@given("a Word document whose XML violates WML element sequence order")
def given_invalid_wml_order_document(context):
    doc = Document()
    p = doc.add_paragraph("Bad XML order")
    pPr = p._p.get_or_add_pPr()
    spacing = etree.SubElement(pPr, qn("w:spacing"))
    spacing.set(qn("w:after"), "120")
    pBdr = etree.SubElement(pPr, qn("w:pBdr"))
    left = etree.SubElement(pBdr, qn("w:left"))
    left.set(qn("w:val"), "single")
    context.invalid_doc_bytes = document_bytes(doc)


@when("I validate the document with validate_document()")
def when_validate_document(context):
    context.validation_report = validate_document(context.val_doc)


@when("I inspect the package with iter_schema_violations()")
def when_inspect_schema_violations(context):
    context.schema_violations = list(iter_schema_violations(context.invalid_doc_bytes))


@then(
    "the validation report is valid with zero schema violations and zero round-trip changes"
)
def then_validation_report_is_valid(context):
    rep = context.validation_report
    assert rep.is_valid, rep.summary()
    assert rep.schema_checked is True
    assert rep.roundtrip_checked is True
    assert rep.schema_violations == []
    assert rep.roundtrip_changed_parts == []


@then("schema violations are reported pinpointing word/document.xml")
def then_schema_violations_pinpoint_document(context):
    assert any(
        part == "word/document.xml" and "pBdr" in msg for part, msg in context.schema_violations
    )


@then("assert_schema_valid() raises AssertionError")
def then_assert_schema_valid_raises(context):
    caught = None
    try:
        assert_schema_valid(context.invalid_doc_bytes)
    except AssertionError as exc:
        caught = exc
    assert caught is not None
    assert "OOXML schema violation" in str(caught)
