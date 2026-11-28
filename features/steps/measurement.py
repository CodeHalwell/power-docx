"""Step implementations for Phase 4 measurement engine and pagination features."""

from __future__ import annotations

import json
import os
import warnings
from io import BytesIO

from behave import given, then, when
from behave.runner import Context

from power_docx import (
    Document,
    FontMetricsWarning,
    FontNotFoundError,
    font_is_installed,
    measure_text,
)
from power_docx.enum.section import WD_ORIENT
from power_docx.shared import Inches, Pt
from power_docx.text.fonts import (
    CollectionFace,
    find_font_file,
    installed_font_families,
)


def _installed_font_family() -> str:
    for preferred in ("DejaVu Sans", "Liberation Sans", "FreeSans", "Arial", "Helvetica"):
        if font_is_installed(preferred):
            path = find_font_file(preferred)
            if path is not None and not isinstance(path, CollectionFace):
                return preferred
    for family in installed_font_families():
        path = find_font_file(family)
        if (
            path is not None
            and not isinstance(path, CollectionFace)
            and os.path.splitext(path)[1].lower() in (".ttf", ".otf")
            and os.path.isfile(path)
        ):
            return family
    raise AssertionError("No standalone installed font found on host")


# given ====================================================


@given("an available system font family for measurement")
def given_an_available_system_font(context: Context):
    context.font_family = _installed_font_family()


@given("a document with a long paragraph styled with an installed font")
def given_a_doc_with_long_paragraph(context: Context):
    family = _installed_font_family()
    doc = Document()
    doc.styles["Normal"].font.name = family  # pyright: ignore[reportOptionalMemberAccess]
    doc.styles["Normal"].font.size = Pt(11)  # pyright: ignore[reportOptionalMemberAccess]
    context.paragraph = doc.add_paragraph(" ".join(["Measurement"] * 45))
    context.document = doc


@given("a document with an installed font and multiple paragraphs")
def given_a_doc_with_multiple_paragraphs(context: Context):
    family = _installed_font_family()
    doc = Document()
    doc.styles["Normal"].font.name = family  # pyright: ignore[reportOptionalMemberAccess]
    doc.styles["Normal"].font.size = Pt(11)  # pyright: ignore[reportOptionalMemberAccess]
    for i in range(6):
        doc.add_paragraph(f"Paragraph {i}: summary content for estimation.")
    context.document = doc


@given("a document with headings, body paragraphs, and a table")
def given_a_doc_with_headings_body_and_table(context: Context):
    doc = Document()
    context.heading = doc.add_heading("Section One", level=1, keep_with_next=False)
    context.body = doc.add_paragraph("Body content.").set_pagination(widow_control=False)
    context.docx_table = doc.add_table(rows=3, cols=2)
    context.document = doc


# when =====================================================


@when("I measure a 40-word paragraph at 6.0 inches and 2.0 inches")
def when_I_measure_paragraph_widths(context: Context):
    text = " ".join(["Report"] * 40)
    context.wide_m = measure_text(text, Inches(6.0), size_pt=11, font_family=context.font_family)
    context.narrow_m = measure_text(text, Inches(2.0), size_pt=11, font_family=context.font_family)


@when("I estimate lines for the paragraph in portrait and then in landscape")
def when_I_estimate_lines_portrait_and_landscape(context: Context):
    doc = context.document
    p = context.paragraph
    context.xml_before = doc._element.xml
    context.est_portrait = p.estimate_lines(strict=True)
    context.xml_after = doc._element.xml
    doc.sections[0].set_orientation(WD_ORIENT.LANDSCAPE)
    context.est_landscape = p.estimate_lines(strict=True)


@when("I estimate pages before and after adding a deliberate page break")
def when_I_estimate_pages_with_break(context: Context):
    doc = context.document
    context.est_before = doc.estimate_pages(strict=True)
    p = doc.add_paragraph("Chapter 2 begins on a new page.")
    doc.add_page_break(before=p)
    context.est_after = doc.estimate_pages(strict=True)


@when("I apply pagination controls and round-trip save and reopen the document")
def when_I_apply_pagination_and_roundtrip(context: Context):
    doc = context.document
    doc.add_page_break(before=context.heading)
    context.docx_table.rows[0].is_header = True
    doc.apply_pagination_defaults(
        widow_control=True,
        keep_headings_with_next=True,
        keep_table_rows_together=True,
    )
    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    context.reopened = Document(buf)


# then =====================================================


@then("the narrower column measurement wraps into more lines")
def then_narrower_wraps_into_more_lines(context: Context):
    assert context.narrow_m.line_count > context.wide_m.line_count
    assert context.wide_m.used_fallback is False


@then("measuring with an unavailable font emits FontMetricsWarning and flags fallback")
def then_missing_font_warns(context: Context):
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        m = measure_text("Fallback test", Inches(4.0), font_family="NoSuchBehaveFont_XYZ")
    assert any(issubclass(w.category, FontMetricsWarning) for w in caught)
    assert m.used_fallback is True
    assert m.estimated is True


@then("measuring with an unavailable font and strict=True raises FontNotFoundError")
def then_missing_font_strict_raises(context: Context):
    try:
        measure_text("Strict test", Inches(4.0), font_family="NoSuchBehaveFont_XYZ", strict=True)
    except FontNotFoundError:
        return
    raise AssertionError("Expected FontNotFoundError under strict=True")


@then("the paragraph line estimate is flagged estimated=True and does not mutate XML")
def then_line_estimate_is_estimated_and_readonly(context: Context):
    assert context.est_portrait.estimated is True
    assert context.est_portrait.used_fallback is False
    assert context.xml_before == context.xml_after


@then("switching to landscape reduces the estimated line count")
def then_landscape_reduces_lines(context: Context):
    assert context.est_landscape.line_count < context.est_portrait.line_count


@then("the page estimate is flagged estimated=True and serializes to JSON")
def then_page_estimate_estimated_and_json(context: Context):
    assert context.est_before.estimated is True
    payload = json.loads(context.est_after.to_json())
    assert payload["estimated"] is True
    assert payload["page_count"] == context.est_after.page_count


@then("the deliberate page break increases the estimated page count by 1")
def then_page_break_increases_page_count(context: Context):
    assert context.est_after.page_count == context.est_before.page_count + 1


@then("the heading keep_with_next and page_break_before settings persist")
def then_heading_pagination_persists(context: Context):
    h = context.reopened.paragraphs[0]
    body = context.reopened.paragraphs[1]
    assert h.paragraph_format.keep_with_next is True
    assert h.paragraph_format.page_break_before is True
    assert body.paragraph_format.widow_control is True


@then("the table row cant_split and is_header settings persist")
def then_table_row_pagination_persists(context: Context):
    tbl = context.reopened.tables[0]
    assert tbl.rows[0].is_header is True
    assert all(r.cant_split is True for r in tbl.rows)
