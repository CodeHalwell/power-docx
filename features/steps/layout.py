"""Step implementations for Phase 2 page and geometry features."""

from __future__ import annotations

import struct
import zlib
from io import BytesIO

from behave import given, then, when
from behave.runner import Context

from power_docx import Document, PageSize
from power_docx.enum.section import WD_ORIENT, WD_SECTION
from power_docx.shared import Emu, Inches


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


# given ====================================================


@given("a new blank document")
def given_a_new_blank_document(context: Context):
    context.document = Document()


@given("a new blank document with 1.0 inch margins")
def given_a_new_blank_document_with_1_inch_margins(context: Context):
    doc = Document()
    doc.sections[0].set_margins(all=Inches(1.0))
    context.document = doc


@given('a new blank document with a primary header "{text}"')
def given_a_new_blank_document_with_primary_header(context: Context, text: str):
    doc = Document()
    doc.sections[0].header.paragraphs[0].text = text
    context.document = doc


# when =====================================================


@when("I configure section 0 as A4 landscape with 1.0 inch margins and 0.25 inch gutter")
def when_I_configure_section_0_as_a4_landscape(context: Context):
    sec = context.document.sections[0]
    sec.set_page_size(PageSize.A4, orientation=WD_ORIENT.LANDSCAPE)
    sec.set_margins(all=Inches(1.0), gutter=Inches(0.25))


@when("I add a wide 720x360 picture with fit_to_width enabled")
def when_I_add_a_wide_picture_with_fit_to_width(context: Context):
    context.shape = context.document.add_picture(BytesIO(_png_bytes(720, 360)), fit_to_width=True)


@when("I add a 2x3 table with column ratios 1, 2, 1")
def when_I_add_a_2x3_table_with_column_ratios(context: Context):
    context.table_obj = context.document.add_table(
        rows=2, cols=3, style="Table Grid", col_ratios=[1, 2, 1]
    )


@when('I add an unlinked landscape section with header "{text}"')
def when_I_add_an_unlinked_landscape_section(context: Context, text: str):
    sec = context.document.add_landscape_section(link_headers_and_footers=False)
    sec.header.paragraphs[0].text = text


@when("I add a continuous section")
def when_I_add_a_continuous_section(context: Context):
    context.document.add_continuous_section()


# then =====================================================


@then("document.content_width is {inches:g} inches")
def then_document_content_width_is(context: Context, inches: float):
    assert context.document.content_width == Inches(inches)


@then("document.content_height is {inches:g} inches")
def then_document_content_height_is(context: Context, inches: float):
    assert context.document.content_height == Inches(inches)


@then("section {idx:d} orientation is {orient}")
def then_section_orientation_is(context: Context, idx: int, orient: str):
    expected = getattr(WD_ORIENT, orient)
    assert context.document.sections[idx].orientation == expected


@then("section {idx:d} content_box is landscape")
def then_section_content_box_is_landscape(context: Context, idx: int):
    assert context.document.sections[idx].content_box.is_landscape


@then("section {idx:d} content_width matches page minus margins and gutter")
def then_section_content_width_matches_formula(context: Context, idx: int):
    sec = context.document.sections[idx]
    expected = Emu(
        int(sec.page_width) - int(sec.left_margin) - int(sec.right_margin) - int(sec.gutter)
    )
    assert sec.content_width == expected


@then("the added picture width equals document.content_width")
def then_added_picture_width_equals_content_width(context: Context):
    assert context.shape.width == context.document.content_width


@then("the added picture height preserves the 2:1 aspect ratio")
def then_added_picture_height_preserves_2_to_1_ratio(context: Context):
    assert context.shape.height == Emu(int(context.shape.width) // 2)


@then("the table autofit is False")
def then_table_autofit_is_false(context: Context):
    assert context.table_obj.autofit is False


@then("the table total_width equals document.content_width")
def then_table_total_width_equals_content_width(context: Context):
    assert context.table_obj.total_width == context.document.content_width


@then("the table round-trips with unchanged column widths")
def then_table_round_trips_with_unchanged_column_widths(context: Context):
    expected_widths = context.table_obj.column_widths
    buf = BytesIO()
    context.document.save(buf)
    buf.seek(0)
    reloaded = Document(buf)
    assert reloaded.tables[0].column_widths == expected_widths


@then('section {idx:d} header text is still "{text}"')
def then_section_header_text_is_still(context: Context, idx: int, text: str):
    assert context.document.sections[idx].header.paragraphs[0].text == text


@then("section {idx:d} start_type is {start_type}")
def then_section_start_type_is(context: Context, idx: int, start_type: str):
    expected = getattr(WD_SECTION, start_type)
    assert context.document.sections[idx].start_type == expected
