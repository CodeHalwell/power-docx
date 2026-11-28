"""Unit and round-trip tests for Phase 2 page and geometry model (`power_docx.layout`)."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import cast

import pytest

from power_docx import ContentBox, Document, PageSize
from power_docx.document import Document as DocumentObject
from power_docx.enum.section import WD_ORIENT, WD_SECTION
from power_docx.layout import (
    DEFAULT_MARGIN,
    DEFAULT_PAGE_HEIGHT,
    DEFAULT_PAGE_WIDTH,
    PAGE_SIZES,
    clamp_dimensions,
    content_box,
    distribute_widths,
    set_margins,
    set_page_size,
    set_section_orientation,
)
from power_docx.oxml.section import CT_SectPr
from power_docx.shared import Emu, Inches, Mm, Pt, Twips

from .unitutil.cxml import element
from .unitutil.file import test_file


def _round_trip(doc: DocumentObject) -> DocumentObject:
    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    return Document(buf)


def _minimal_png_bytes(width_px: int, height_px: int) -> bytes:
    """Build a minimal valid PNG image header + IHDR/IDAT/IEND of given pixel size."""
    import struct
    import zlib

    def chunk(tag: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(tag + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", crc)

    # 8-bit grayscale with 1-row minimal zlib stream isn't needed for header parse,
    # but generating valid compressed scanlines ensures round-trip validity too.
    raw = b"\x00" + b"\x00" * width_px
    ihdr = struct.pack(">IIBBBBB", width_px, height_px, 8, 0, 0, 0, 0)
    idat = zlib.compress(raw * height_px)
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", ihdr)
        + chunk(b"IDAT", idat)
        + chunk(b"IEND", b"")
    )


class DescribePageSize:
    def it_exposes_standard_presets_in_portrait(self):
        assert PageSize.LETTER.width == Inches(8.5)
        assert PageSize.LETTER.height == Inches(11.0)
        assert PageSize.LETTER.is_portrait
        assert not PageSize.LETTER.is_landscape
        assert PageSize.LETTER.orientation == WD_ORIENT.PORTRAIT

        assert PageSize.A4.width == Mm(210)
        assert PageSize.A4.height == Mm(297)
        assert set(PAGE_SIZES) == {"letter", "legal", "tabloid", "executive", "a3", "a4", "a5"}

    def it_derives_landscape_and_portrait_idempotently(self):
        land = PageSize.LETTER.landscape
        assert land.width == Inches(11.0)
        assert land.height == Inches(8.5)
        assert land.is_landscape
        assert land.orientation == WD_ORIENT.LANDSCAPE
        assert land.landscape == land

        back = land.portrait
        assert back == PageSize.LETTER
        assert back.portrait == back
        assert PageSize.A4.for_orientation(WD_ORIENT.LANDSCAPE) == PageSize.A4.landscape
        assert PageSize.A4.landscape.for_orientation(WD_ORIENT.PORTRAIT) == PageSize.A4

    @pytest.mark.parametrize(
        ("name", "expected"),
        [
            ("letter", PageSize.LETTER),
            ("US-Letter", PageSize.LETTER),
            ("A4", PageSize.A4),
            ("legal", PageSize.LEGAL),
            ("ledger", PageSize.TABLOID),
            ("a5", PageSize.A5),
        ],
    )
    def it_resolves_presets_by_name(self, name: str, expected: PageSize):
        assert PageSize.from_name(name) == expected

    def it_rejects_unknown_name_or_non_positive_dimensions(self):
        with pytest.raises(ValueError, match="unknown page size"):
            PageSize.from_name("b99")
        with pytest.raises(ValueError, match="width must be > 0"):
            PageSize(Emu(0), Emu(Inches(11)))
        with pytest.raises(ValueError, match="height must be > 0"):
            PageSize(Emu(Inches(8.5)), Emu(-1))


class DescribeContentBox:
    def it_computes_default_template_content_box(self):
        doc = Document()
        box = doc.content_box

        # default.docx is 8.5" x 11" with 1.25" L/R margins, 1.0" T/B margins, 0 gutter
        assert box == doc.sections[0].content_box
        assert box == content_box(doc.sections[0])
        assert box.page_width == Inches(8.5)
        assert box.page_height == Inches(11.0)
        assert box.left == Inches(1.25)
        assert box.top == Inches(1.0)
        assert box.width == Inches(6.0)
        assert box.height == Inches(9.0)
        assert box.right == Inches(7.25)
        assert box.bottom == Inches(10.0)
        assert box.is_portrait
        assert not box.is_landscape
        assert doc.content_width == Inches(6.0)
        assert doc.content_height == Inches(9.0)

    def it_accounts_for_gutter_and_custom_margins(self):
        doc = Document()
        sec = doc.sections[0]
        sec.set_margins(
            top=Inches(0.75),
            bottom=Inches(0.75),
            left=Inches(1.0),
            right=Inches(1.0),
            gutter=Inches(0.5),
        )

        box = sec.content_box
        assert box.left == Inches(1.5)
        assert box.width == Inches(6.0)
        assert box.height == Inches(9.5)
        assert doc.content_width == Inches(6.0)

    def it_never_mutates_xml_when_reading_unset_section_properties(self):
        doc = Document()
        bare_sectPr = cast(CT_SectPr, element("w:sectPr"))
        # Swap a bare <w:sectPr/> onto a Section proxy to verify pure read semantics
        from power_docx.section import Section

        sec = Section(bare_sectPr, doc.part)
        before_xml = bare_sectPr.xml

        box = sec.content_box

        assert bare_sectPr.xml == before_xml
        assert box.page_width == DEFAULT_PAGE_WIDTH
        assert box.page_height == DEFAULT_PAGE_HEIGHT
        assert box.width == Emu(int(DEFAULT_PAGE_WIDTH) - 2 * int(DEFAULT_MARGIN))
        assert box.height == Emu(int(DEFAULT_PAGE_HEIGHT) - 2 * int(DEFAULT_MARGIN))

    def it_supports_from_page_inset_fraction_fits_and_clamp(self):
        box = ContentBox.from_page(Inches(8.5), Inches(11.0), margins=Inches(1.0))
        assert box.width == Inches(6.5)
        assert box.height == Inches(9.0)
        assert box.fraction(0.5) == Inches(3.25)
        assert box.fits_width(Inches(6.5))
        assert not box.fits_width(Inches(6.6))
        assert box.fits(Inches(6.0), Inches(8.0))
        assert not box.fits(Inches(6.0), Inches(9.5))

        inner = box.inset(x=Inches(0.25), y=Inches(0.5))
        assert inner.left == Inches(1.25)
        assert inner.top == Inches(1.5)
        assert inner.width == Inches(6.0)
        assert inner.height == Inches(8.0)

        # Clamping preserves aspect ratio and never upscales
        w, h = box.clamp_size(Inches(13.0), Inches(6.5))
        assert w == Inches(6.5)
        assert h == Inches(3.25)
        assert box.clamp_size(Inches(3.0), Inches(2.0)) == (Inches(3.0), Inches(2.0))

        # Optional height clamping
        w2, h2 = box.clamp_size(Inches(4.0), Inches(18.0), clamp_height=True)
        assert w2 == Inches(2.0)
        assert h2 == Inches(9.0)

    def it_computes_exact_column_widths_without_drift(self):
        box = ContentBox.from_page(Inches(8.5), Inches(11.0), margins=Inches(1.0))
        cols = box.column_widths([1, 2, 1])
        assert sum(cols) == box.width
        assert cols == [Inches(1.625), Inches(3.25), Inches(1.625)]

        with_gap = box.column_widths(3, gap=Inches(0.25))
        assert len(with_gap) == 3
        assert sum(with_gap) + 2 * int(Inches(0.25)) == int(box.width)

        # Twip-aligned 7-column split sums cleanly to exact twips
        twip_cols = box.column_widths(7, align_twips=True)
        assert sum(c.twips for c in twip_cols) == box.width.twips
        assert sum(twip_cols) == box.width


class DescribeDistributeWidthsAndClamp:
    def it_rejects_invalid_inputs(self):
        with pytest.raises(ValueError, match="column count"):
            distribute_widths(Inches(6.0), 0)
        with pytest.raises(ValueError, match="not bool"):
            distribute_widths(Inches(6.0), True)
        with pytest.raises(ValueError, match="must not be empty"):
            distribute_widths(Inches(6.0), [])
        with pytest.raises(ValueError, match="must be > 0"):
            distribute_widths(Inches(6.0), [1, 0])
        with pytest.raises(ValueError, match="too small"):
            distribute_widths(Inches(1.0), 3, gap=Inches(0.6))
        with pytest.raises(ValueError, match="max_width"):
            clamp_dimensions(Inches(2), Inches(2), max_width=0)


class DescribeSectionGeometryHelpers:
    def it_flips_orientation_idempotently_and_round_trips(self):
        doc = Document()
        sec = doc.sections[0]

        sec.set_orientation(WD_ORIENT.LANDSCAPE)
        assert sec.orientation == WD_ORIENT.LANDSCAPE
        assert sec.page_width == Inches(11.0)
        assert sec.page_height == Inches(8.5)
        assert sec.content_box.is_landscape
        assert sec.content_width == Inches(8.5)  # 11.0 - 2 * 1.25

        # Calling again is a no-op (does NOT flip back!)
        set_section_orientation(sec, WD_ORIENT.LANDSCAPE)
        assert sec.page_width == Inches(11.0)
        assert sec.page_height == Inches(8.5)

        sec.set_orientation(WD_ORIENT.PORTRAIT)
        assert sec.orientation == WD_ORIENT.PORTRAIT
        assert sec.page_width == Inches(8.5)
        assert sec.page_height == Inches(11.0)

        reloaded = _round_trip(doc)
        assert reloaded.sections[0].orientation == WD_ORIENT.PORTRAIT
        assert reloaded.sections[0].page_width == Inches(8.5)

    def it_applies_page_size_presets_and_margins(self):
        doc = Document()
        sec = doc.sections[0]
        set_page_size(sec, "A4", orientation=WD_ORIENT.LANDSCAPE)
        set_margins(sec, all=Inches(0.75), left=Inches(1.0), gutter=Inches(0.25))

        assert sec.orientation == WD_ORIENT.LANDSCAPE
        assert sec.page_width is not None
        assert sec.page_width.twips == Mm(297).twips
        assert sec.page_height is not None
        assert sec.page_height.twips == Mm(210).twips
        assert sec.top_margin == Inches(0.75)
        assert sec.bottom_margin == Inches(0.75)
        assert sec.left_margin == Inches(1.0)
        assert sec.right_margin == Inches(0.75)
        assert sec.gutter == Inches(0.25)

        reloaded = _round_trip(doc)
        rsec = reloaded.sections[0]
        assert rsec.orientation == WD_ORIENT.LANDSCAPE
        assert rsec.left_margin == Inches(1.0)
        assert rsec.gutter == Inches(0.25)

    def it_provides_section_creation_and_header_footer_linking_helpers(self):
        doc = Document()
        doc.sections[0].header.paragraphs[0].text = "Portrait Header"
        doc.sections[0].footer.paragraphs[0].text = "Portrait Footer"

        land = doc.add_landscape_section(link_headers_and_footers=False)
        assert land.start_type == WD_SECTION.NEW_PAGE
        assert land.orientation == WD_ORIENT.LANDSCAPE
        assert land.page_width == Inches(11.0)
        assert land.page_height == Inches(8.5)
        assert not land.header.is_linked_to_previous
        assert not land.footer.is_linked_to_previous
        land.header.paragraphs[0].text = "Landscape Header"
        land.footer.paragraphs[0].text = "Landscape Footer"

        # First section header/footer remained untouched
        assert doc.sections[0].header.paragraphs[0].text == "Portrait Header"
        assert doc.sections[0].footer.paragraphs[0].text == "Portrait Footer"

        # Active document content_width reflects the last (landscape) section
        assert doc.content_width == land.content_width

        cont = doc.add_continuous_section()
        assert cont.start_type == WD_SECTION.CONTINUOUS
        assert cont.header.is_linked_to_previous

        back = doc.add_portrait_section(link_headers_and_footers=False)
        assert back.orientation == WD_ORIENT.PORTRAIT
        assert back.page_width == Inches(8.5)
        assert back.page_height == Inches(11.0)
        assert not back.header.is_linked_to_previous

        # Re-link back to previous cleanly
        back.link_headers_and_footers()
        assert back.header.is_linked_to_previous
        assert back.footer.is_linked_to_previous

        reloaded = _round_trip(doc)
        assert len(reloaded.sections) == 4
        assert reloaded.sections[0].header.paragraphs[0].text == "Portrait Header"
        assert reloaded.sections[1].orientation == WD_ORIENT.LANDSCAPE
        assert reloaded.sections[1].header.paragraphs[0].text == "Landscape Header"
        assert reloaded.sections[2].start_type == WD_SECTION.CONTINUOUS
        assert reloaded.sections[3].orientation == WD_ORIENT.PORTRAIT


class DescribeColumnSafeAddPicture:
    def it_clamps_oversized_picture_to_document_content_width(self):
        doc = Document()
        # 720x360 px at default 72 dpi = 10.0" x 5.0" (wider than 6.0" default column)
        wide_png = BytesIO(_minimal_png_bytes(720, 360))

        shape = doc.add_picture(wide_png, fit_to_width=True)

        assert shape.width == doc.content_width == Inches(6.0)
        assert shape.height == Inches(3.0)

        reloaded = _round_trip(doc)
        assert reloaded.inline_shapes[0].width == Inches(6.0)
        assert reloaded.inline_shapes[0].height == Inches(3.0)

    def it_does_not_upscale_a_small_picture_when_fit_to_width(self):
        doc = Document()
        # 144x72 px at 72 dpi = 2.0" x 1.0"
        small_png = BytesIO(_minimal_png_bytes(144, 72))

        shape = doc.add_picture(small_png, fit_to_width=True)

        assert shape.width == Inches(2.0)
        assert shape.height == Inches(1.0)

    def it_clamps_with_explicit_max_width_and_max_height_on_document_and_run(self):
        doc = Document()
        img_path = Path(test_file("monty-truth.png"))

        shape = doc.add_picture(str(img_path), max_width=Inches(3.0), max_height=Inches(1.5))
        assert shape.width <= Inches(3.0)
        assert shape.height <= Inches(1.5)

        # Also works directly on Run.add_picture (e.g. inside table cells)
        p = doc.add_paragraph()
        run_shape = p.add_run().add_picture(
            BytesIO(_minimal_png_bytes(500, 500)),
            max_width=Inches(2.0),
        )
        assert run_shape.width == Inches(2.0)
        assert run_shape.height == Inches(2.0)

        # And InlineShape.fit_to clamps an existing shape in place
        run_shape.fit_to(max_width=Inches(1.0))
        assert run_shape.width == Inches(1.0)
        assert run_shape.height == Inches(1.0)


class DescribeTableWidthHelpers:
    def it_builds_tables_with_col_ratios_summing_to_content_width(self):
        doc = Document()
        doc.sections[0].set_margins(all=Inches(1.0))  # 6.5" = 9360 twips

        table = doc.add_table(rows=2, cols=3, style="Table Grid", col_ratios=[1, 2, 1])

        assert table.autofit is False
        assert table.total_width == Inches(6.5)
        assert table.width == Inches(6.5)
        assert table.column_widths == (Inches(1.625), Inches(3.25), Inches(1.625))
        for row in table.rows:
            assert [c.width for c in row.cells] == [Inches(1.625), Inches(3.25), Inches(1.625)]

        # Adding another row inherits grid column widths automatically
        new_row = table.add_row()
        assert [c.width for c in new_row.cells] == [Inches(1.625), Inches(3.25), Inches(1.625)]

        # Survives full save/reload round-trip with zero drift
        reloaded = _round_trip(doc)
        rt = reloaded.tables[0]
        assert rt.autofit is False
        assert rt.total_width == Inches(6.5)
        assert rt.width == Inches(6.5)
        assert rt.column_widths == (Inches(1.625), Inches(3.25), Inches(1.625))

    def it_scales_an_overflowing_table_proportionally_and_handles_merged_cells(self):
        doc = Document()
        table = doc.add_table(rows=2, cols=3, style="Table Grid")
        # Merge top row across all 3 columns
        table.cell(0, 0).merge(table.cell(0, 2))
        # Set overflowing widths totaling 10" (ratios 1:2:2)
        table.set_column_widths([Inches(2.0), Inches(4.0), Inches(4.0)])
        assert table.total_width == Inches(10.0)
        assert table.cell(0, 0).width == Inches(10.0)

        # Fit back down to 6.0" text column preserving 1:2:2 proportions -> 1.2", 2.4", 2.4"
        table.fit_to_width(doc.content_width)
        assert table.total_width == Inches(6.0)
        assert table.column_widths == (Inches(1.2), Inches(2.4), Inches(2.4))
        # Merged banner cell gets the exact sum of the 3 spanned columns
        assert table.cell(0, 0).width == Inches(6.0)
        assert [c.width for c in table.rows[1].cells] == [Inches(1.2), Inches(2.4), Inches(2.4)]

        reloaded = _round_trip(doc)
        rt = reloaded.tables[0]
        assert rt.total_width == Inches(6.0)
        assert rt.cell(0, 0).width == Inches(6.0)

    def it_handles_7_column_non_divisible_width_with_exact_twip_round_trip(self):
        doc = Document()
        doc.sections[0].set_margins(all=Inches(1.0))  # 9360 twips, 9360 % 7 == 1
        table = doc.add_table(rows=2, cols=7, style="Table Grid", width=doc.content_width)

        assert table.total_width == Inches(6.5)
        assert sum(w.twips for w in table.column_widths if w is not None) == Inches(6.5).twips

        reloaded = _round_trip(doc)
        assert reloaded.tables[0].total_width == Inches(6.5)

    def it_clears_explicit_table_width_when_assigned_none_and_rejects_bad_args(self):
        doc = Document()
        table = doc.add_table(rows=1, cols=2, col_widths=[Inches(2.0), Inches(3.0)])
        assert table.width == Inches(5.0)
        table.width = None
        assert table.width is None

        with pytest.raises(ValueError, match="at most one"):
            doc.add_table(1, 2, col_widths=[Inches(2), Inches(2)], col_ratios=[1, 1])
        with pytest.raises(ValueError, match="expected 2 column widths"):
            table.set_column_widths([Inches(2.0)])
        with pytest.raises(ValueError, match="expected 2 column ratios"):
            table.fit_to_width(Inches(6.0), ratios=[1, 2, 3])
        with pytest.raises(ValueError, match="must be > 0"):
            table.set_column_widths([Inches(2.0), Twips(0)])
        assert Pt(12) > 0
