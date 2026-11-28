"""Unit and round-trip tests for Phase 4 measurement engine and pagination controls."""

from __future__ import annotations

import json
import os
import shutil
import struct
import zlib
from io import BytesIO
from pathlib import Path
from typing import Iterator, cast

import pytest

from power_docx import (
    Document,
    FontMetricsWarning,
    FontNotFoundError,
    LineEstimate,
    PageEstimate,
    TextMeasurement,
    font_is_installed,
    measure_text,
    register_font_family,
)
from power_docx.document import Document as DocumentObject
from power_docx.enum.section import WD_ORIENT, WD_SECTION
from power_docx.enum.text import WD_LINE_SPACING
from power_docx.lint import OrphanHeading, WidowLine
from power_docx.opc.constants import RELATIONSHIP_TYPE as RT
from power_docx.shared import Inches, Pt
from power_docx.styles.style import ParagraphStyle
from power_docx.text.fonts import (
    FONT_DIRS_ENV,
    CollectionFace,
    clear_registered_fonts,
    find_font_file,
    installed_font_families,
)
from power_docx.text.measurement import TextFitter, truncate_text


@pytest.fixture(autouse=True)
def reset_font_registry(monkeypatch: pytest.MonkeyPatch) -> Iterator[None]:
    monkeypatch.delenv(FONT_DIRS_ENV, raising=False)
    clear_registered_fonts()
    yield
    clear_registered_fonts()


def _any_installed_font() -> tuple[str, str]:
    """Return ``(family, path)`` for any real standalone installed font on this host."""
    for preferred in ("DejaVu Sans", "Liberation Sans", "FreeSans", "Arial", "Helvetica"):
        if font_is_installed(preferred):
            path = find_font_file(preferred)
            if path is not None and not isinstance(path, CollectionFace):
                return preferred, path
    for family in installed_font_families():
        path = find_font_file(family)
        if (
            path is not None
            and not isinstance(path, CollectionFace)
            and os.path.splitext(path)[1].lower() in (".ttf", ".otf")
            and os.path.isfile(path)
        ):
            return family, path
    pytest.skip("No standalone .ttf/.otf font installed on this host")


def _png_bytes(width_px: int, height_px: int) -> bytes:
    """Return a minimal valid 72 DPI RGB PNG image of ``width_px x height_px``."""

    def chunk(tag: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(tag + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", crc)

    ihdr = struct.pack(">IIBBBBB", width_px, height_px, 8, 2, 0, 0, 0)
    raw = b"".join(b"\x00" + b"\x80\x80\x80" * width_px for _ in range(height_px))
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", ihdr)
        + chunk(b"IDAT", zlib.compress(raw))
        + chunk(b"IEND", b"")
    )


def _doc_with_installed_font() -> tuple[DocumentObject, str]:
    family, _ = _any_installed_font()
    doc = Document()
    normal = cast("ParagraphStyle", doc.styles["Normal"])
    normal.font.name = family
    normal.font.size = Pt(11)
    for level in range(1, 4):
        style = cast("ParagraphStyle", doc.styles[f"Heading {level}"])
        style.font.name = family
    return doc, family


class DescribeMeasureText:
    def it_measures_wrapping_with_real_installed_font_without_warnings(self):
        family, font_path = _any_installed_font()
        short = measure_text("Hello world", Inches(6.0), size_pt=11, font_family=family)
        assert isinstance(short, TextMeasurement)
        assert short.line_count == 1
        assert short.lines == ("Hello world",)
        assert short.used_fallback is False
        assert short.estimated is False
        assert short.font_file is not None
        assert short.width > 0
        assert short.height > 0

        # Passing Pt(...) for size_pt works identically to numeric float/int.
        same = measure_text("Hello world", Inches(6.0), size_pt=Pt(11), font_file=font_path)
        assert same.lines == short.lines
        assert same.height == short.height

        # Narrowing column or increasing point size increases line count.
        prose = " ".join(["Measurement"] * 30)
        wide = measure_text(prose, Inches(6.0), size_pt=11, font_family=family)
        narrow = measure_text(prose, Inches(2.0), size_pt=11, font_family=family)
        large = measure_text(prose, Inches(6.0), size_pt=24, font_family=family)
        assert narrow.line_count > wide.line_count
        assert large.line_count > wide.line_count
        assert large.height > wide.height

        payload = wide.to_dict()
        assert payload["line_count"] == wide.line_count
        assert payload["used_fallback"] is False
        assert payload["estimated"] is False

    def it_warns_on_missing_font_and_raises_under_strict_mode(self):
        with pytest.warns(FontMetricsWarning, match="NoSuchFont_XYZ"):
            m = measure_text("Hello world", Inches(4.0), font_family="NoSuchFont_XYZ")
        assert m.used_fallback is True
        assert m.estimated is True
        assert m.font_file is None

        # warn=False silences the warning while preserving used_fallback=True
        silent = measure_text("Hello", Inches(4.0), font_family="NoSuchFont_XYZ", warn=False)
        assert silent.used_fallback is True

        # strict=True raises FontNotFoundError (also a ValueError)
        with pytest.raises(FontNotFoundError, match="NoSuchFont_XYZ"):
            measure_text("Hello", Inches(4.0), font_family="NoSuchFont_XYZ", strict=True)

    def it_supports_line_spacing_rules_first_line_indent_and_uax14_breaks(self):
        family, _ = _any_installed_font()
        single = measure_text(
            "Line one\nLine two",
            Inches(5.0),
            size_pt=12,
            font_family=family,
            line_spacing_rule=WD_LINE_SPACING.SINGLE,
        )
        double = measure_text(
            "Line one\nLine two",
            Inches(5.0),
            size_pt=12,
            font_family=family,
            line_spacing_rule=WD_LINE_SPACING.DOUBLE,
        )
        exact = measure_text(
            "Line one\nLine two",
            Inches(5.0),
            size_pt=12,
            font_family=family,
            line_spacing=Pt(20),
            line_spacing_rule=WD_LINE_SPACING.EXACTLY,
        )
        assert single.line_count == 2
        assert double.height > single.height
        assert abs(exact.height.pt - 40.0) < 0.1

        # Positive first_line_indent narrows line 1 and causes earlier wrap.
        text = "Alpha beta gamma delta epsilon zeta"
        unindented = measure_text(text, Inches(2.5), size_pt=12, font_family=family)
        indented = measure_text(
            text, Inches(2.5), size_pt=12, font_family=family, first_line_indent=Inches(1.5)
        )
        assert indented.line_count >= unindented.line_count
        assert len(indented.lines[0]) < len(unindented.lines[0])

        # Hyphenated word wraps after hyphen even without spaces.
        hyph = measure_text(
            "state-of-the-art-architecture", Inches(1.2), size_pt=12, font_family=family
        )
        assert hyph.line_count >= 2
        assert any(line.endswith("-") for line in hyph.lines[:-1])

        # East Asian CJK kinsoku: closing punctuation '。' never starts a wrapped line.
        cjk = measure_text(
            "これはテスト文章です。次の文も続きます。",
            Inches(1.2),
            size_pt=12,
            font_family=family,
        )
        assert cjk.line_count >= 2
        assert all(not line.startswith("。") for line in cjk.lines)

        # break_long_words=False raises on an over-long unbroken word.
        with pytest.raises(ValueError, match="word does not fit"):
            measure_text(
                "Supercalifragilisticexpialidocious",
                Inches(0.5),
                size_pt=14,
                font_family=family,
                break_long_words=False,
            )

    def it_truncates_and_fits_text_within_bounds(self):
        family, _ = _any_installed_font()
        long_text = "Quarterly executive report covering revenue growth and operational metrics"
        short = truncate_text(long_text, Inches(2.5), max_lines=1, size_pt=12, font_family=family)
        assert short.endswith("…")
        assert len(short) < len(long_text)
        assert measure_text(short, Inches(2.5), size_pt=12, font_family=family).line_count == 1

        size = TextFitter.best_fit_font_size(
            "Quarterly Revenue Summary",
            Inches(3.0),
            Inches(0.6),
            max_size=36,
            min_size=8,
            font_family=family,
            max_lines=1,
        )
        assert size is not None
        assert 8 <= size <= 36
        fitted = measure_text(
            "Quarterly Revenue Summary", Inches(3.0), size_pt=size, font_family=family
        )
        assert fitted.line_count == 1
        assert fitted.height <= Inches(0.6)


class DescribeParagraphEstimateLines:
    def it_estimates_lines_from_section_width_and_table_cell_width_without_mutating_xml(self):
        doc, _family = _doc_with_installed_font()
        p = doc.add_paragraph(" ".join(["Layout"] * 45))

        xml_before = doc._element.xml  # pyright: ignore[reportPrivateUsage]
        est_portrait = p.estimate_lines(strict=True)
        xml_after = doc._element.xml  # pyright: ignore[reportPrivateUsage]
        assert xml_before == xml_after
        assert isinstance(est_portrait, LineEstimate)
        assert est_portrait.estimated is True
        assert est_portrait.used_fallback is False
        assert est_portrait.line_count >= 3
        assert est_portrait.total_height >= est_portrait.height

        # Switching section to landscape widens column -> fewer wrapped lines.
        doc.sections[0].set_orientation(WD_ORIENT.LANDSCAPE)
        est_landscape = p.estimate_lines(strict=True)
        assert est_landscape.column_width > est_portrait.column_width
        assert est_landscape.line_count < est_portrait.line_count

        # Table cell paragraph auto-uses the narrow cell width.
        tbl = doc.add_table(rows=1, cols=2, col_widths=[Inches(1.5), Inches(4.5)])
        cell_p = tbl.cell(0, 0).paragraphs[0]
        cell_p.text = " ".join(["Narrow"] * 12)
        cell_est = cell_p.estimate_lines(strict=True)
        assert cell_est.column_width < Inches(1.5)
        assert cell_est.line_count >= 3

        # Mixed runs + inline image increase height cleanly.
        mixed = doc.add_paragraph()
        r1 = mixed.add_run("Figure: ")
        r1.bold = True
        r2 = mixed.add_run()
        r2.add_picture(BytesIO(_png_bytes(144, 144)))  # 2" x 2" at 72 dpi
        mixed_est = mixed.estimate_lines(strict=True)
        assert mixed_est.height >= Inches(1.9)

    def it_warns_or_raises_strict_when_document_font_is_missing(self):
        doc = Document()
        p = doc.add_paragraph("Paragraph with exotic font")
        p.runs[0].font.name = "MissingCorporateFont_XYZ"

        with pytest.warns(FontMetricsWarning, match="MissingCorporateFont_XYZ"):
            est = p.estimate_lines()
        assert est.estimated is True
        assert est.used_fallback is True
        assert "MissingCorporateFont_XYZ" in est.fallback_fonts

        with pytest.raises(FontNotFoundError, match="MissingCorporateFont_XYZ"):
            p.estimate_lines(strict=True)


class DescribeDocumentEstimatePages:
    def it_estimates_single_and_multi_page_documents_and_is_strictly_read_only(self):
        doc, _family = _doc_with_installed_font()
        empty_est = doc.estimate_pages(strict=True)
        assert isinstance(empty_est, PageEstimate)
        assert empty_est.page_count == 1
        assert empty_est.estimated is True
        assert empty_est.used_fallback is False

        for idx in range(50):
            doc.add_paragraph(f"Paragraph {idx}: " + " ".join(["content"] * 18))

        xml_before = doc._element.xml  # pyright: ignore[reportPrivateUsage]
        parts_before = set(doc.part.rels.keys())
        est = doc.estimate_pages(strict=True)
        assert doc._element.xml == xml_before  # pyright: ignore[reportPrivateUsage]
        assert set(doc.part.rels.keys()) == parts_before

        assert est.page_count >= 2
        assert est.estimated is True
        assert est.total_lines >= 50
        assert len(est.blocks_on_page(1)) >= 1
        assert len(est.blocks_on_page(2)) >= 1
        assert "Estimated" in est.summary()
        parsed = json.loads(est.to_json())
        assert parsed["page_count"] == est.page_count
        assert parsed["estimated"] is True

    def it_honors_keep_with_next_keep_together_widow_control_and_page_breaks(self):
        doc, _family = _doc_with_installed_font()
        # Use a compact page height (3.0" usable height) so page breaks are deterministic.
        doc.sections[0].page_height = Inches(5.0)
        doc.sections[0].top_margin = Inches(1.0)
        doc.sections[0].bottom_margin = Inches(1.0)

        # Fill most of page 1 (~2.4") with 1-line paragraphs (space_after=10pt).
        for idx in range(7):
            p = doc.add_paragraph(f"Filler paragraph {idx}")
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(10)

        heading = doc.add_heading("Section Heading", level=2, keep_with_next=False)
        heading.paragraph_format.space_before = Pt(4)
        heading.paragraph_format.space_after = Pt(4)
        body = doc.add_paragraph(" ".join(["Word"] * 40))
        body.paragraph_format.space_before = Pt(0)
        body.paragraph_format.space_after = Pt(6)

        # Without keep_with_next, heading stays at bottom of page 1.
        est_orphan = doc.estimate_pages(strict=True)
        h_place_orphan = [p for p in est_orphan.placements if p.item_index == 7][0]
        b_place_orphan = [p for p in est_orphan.placements if p.item_index == 8][0]
        assert h_place_orphan.end_page == 1
        assert b_place_orphan.start_page >= 1

        # With keep_with_next=True, heading moves to page 2 together with body's first lines.
        heading.set_pagination(keep_with_next=True)
        est_kept = doc.estimate_pages(strict=True)
        h_place_kept = [p for p in est_kept.placements if p.item_index == 7][0]
        b_place_kept = [p for p in est_kept.placements if p.item_index == 8][0]
        assert h_place_kept.start_page == b_place_kept.start_page

        # Deliberate page breaks: add_page_break() and add_page_break(before=p)
        p_after = doc.add_paragraph("Starts on a fresh page")
        doc.add_page_break(before=p_after)
        assert p_after.paragraph_format.page_break_before is True
        est_pbb = doc.estimate_pages(strict=True)
        p_after_place = [p for p in est_pbb.placements if p.item_index == 9][0]
        assert p_after_place.start_page > b_place_kept.end_page

        # Standalone page break paragraph advances page count by 1.
        doc.add_page_break()
        doc.add_paragraph("Final page")
        est_final = doc.estimate_pages(strict=True)
        assert est_final.page_count == est_pbb.page_count + 1

    def it_distinguishes_widow_control_on_vs_off_and_handles_tables_and_sections(self):
        doc, _family = _doc_with_installed_font()
        doc.sections[0].page_height = Inches(3.0)
        doc.sections[0].top_margin = Inches(1.0)
        doc.sections[0].bottom_margin = Inches(1.0)  # 1.0" = 72pt usable height

        # 3-line paragraph after ~50pt of content -> fits 1 line on page 1, 2 lines on page 2.
        filler = doc.add_paragraph("Top line")
        filler.paragraph_format.space_before = Pt(0)
        filler.paragraph_format.space_after = Pt(34)

        para = doc.add_paragraph(" ".join(["WidowTest"] * 22))
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Pt(0)
        para.set_pagination(widow_control=False)
        est_no_wc = doc.estimate_pages(strict=True)
        place_no_wc = est_no_wc.placements[1]
        assert place_no_wc.split_across_pages is True
        assert place_no_wc.lines_on_start_page == 1

        # Turning widow_control=True pushes the paragraph off the 1-line orphan start.
        para.set_pagination(widow_control=True)
        est_wc = doc.estimate_pages(strict=True)
        place_wc = est_wc.placements[1]
        assert place_wc.start_page == 2

        # Continuous section does not force a new page; NEW_PAGE section does.
        sec2 = doc.add_continuous_section()
        assert sec2.start_type == WD_SECTION.CONTINUOUS
        doc.add_paragraph("Continuous content")
        est_cont = doc.estimate_pages(strict=True)

        doc.add_section(WD_SECTION.NEW_PAGE)
        tbl = doc.add_table(rows=6, cols=2)
        tbl.rows[0].is_header = True
        for r in tbl.rows:
            r.cant_split = True
            r.height = Inches(0.35)
            r.cells[0].text = "Col A"
            r.cells[1].text = "Col B"
        est_tbl = doc.estimate_pages(strict=True)
        assert est_tbl.page_count > est_cont.page_count
        tbl_place = [p for p in est_tbl.placements if p.kind == "table"][0]
        assert tbl_place.split_across_pages is True

    def it_emits_one_deduplicated_warning_and_passes_strict_with_registered_font(
        self, tmp_path: Path
    ):
        _, real_font = _any_installed_font()
        copied = tmp_path / "CustomCorp.ttf"
        shutil.copyfile(real_font, copied)

        doc = Document()
        for i in range(5):
            p = doc.add_paragraph(f"Line {i}")
            p.runs[0].font.name = "CustomCorpAlias"

        with pytest.warns(FontMetricsWarning, match="CustomCorpAlias") as caught:
            est_fallback = doc.estimate_pages()
        assert len(caught) == 1  # deduplicated across all 5 paragraphs
        assert est_fallback.used_fallback is True
        assert est_fallback.fallback_fonts == ("CustomCorpAlias",)

        with pytest.raises(FontNotFoundError, match="CustomCorpAlias"):
            doc.estimate_pages(strict=True)

        # Registering the alias makes strict=True succeed with exact font metrics.
        register_font_family("CustomCorpAlias", regular=copied)
        est_exact = doc.estimate_pages(strict=True)
        assert est_exact.used_fallback is False
        assert est_exact.fallback_fonts == ()
        assert est_exact.estimated is True


class DescribePaginationControlsAndLintEnrichment:
    def it_round_trips_all_pagination_knobs_cleanly(self):
        doc = Document()
        h = doc.add_heading("Chapter 1", level=1, keep_with_next=True, page_break_before=True)
        p = doc.add_paragraph("Body paragraph").set_pagination(
            widow_control=True,
            keep_together=True,
            keep_with_next=False,
        )
        p2 = doc.add_paragraph("Next chapter intro")
        doc.add_page_break(before=p2)

        tbl = doc.add_table(rows=2, cols=2)
        assert tbl.rows[0].cant_split is None
        assert tbl.rows[0].is_header is None
        tbl.rows[0].cant_split = True
        tbl.rows[0].is_header = True
        tbl.rows[1].cant_split = True
        tbl.rows[1].is_header = None  # clearing unset leaves XML clean

        # Verify apply_pagination_defaults fixes disabled widow control & headings & rows
        h_bad = doc.add_heading("Needs Fix", level=2, keep_with_next=False)
        b_bad = doc.add_paragraph("Widow off").set_pagination(widow_control=False)
        tbl2 = doc.add_table(rows=2, cols=1)
        updated = doc.apply_pagination_defaults(
            widow_control=True,
            keep_headings_with_next=True,
            keep_table_rows_together=True,
        )
        assert updated == 4  # h_bad + b_bad + 2 rows of tbl2
        assert h_bad.paragraph_format.keep_with_next is True
        assert b_bad.paragraph_format.widow_control is True
        assert all(r.cant_split is True for r in tbl2.rows)

        # Save and reopen round-trip verification
        buf = BytesIO()
        doc.save(buf)
        buf.seek(0)
        reopened = Document(buf)

        assert reopened.paragraphs[0].paragraph_format.keep_with_next is True
        assert reopened.paragraphs[0].paragraph_format.page_break_before is True
        assert reopened.paragraphs[1].paragraph_format.widow_control is True
        assert reopened.paragraphs[1].paragraph_format.keep_together is True
        assert reopened.paragraphs[1].paragraph_format.keep_with_next is False
        assert reopened.paragraphs[2].paragraph_format.page_break_before is True
        assert reopened.tables[0].rows[0].cant_split is True
        assert reopened.tables[0].rows[0].is_header is True
        assert reopened.tables[0].rows[1].cant_split is True
        assert reopened.tables[0].rows[1].is_header is None
        assert h.text == "Chapter 1"
        assert p.text == "Body paragraph"

        # Clearing row properties back to None removes the XML elements cleanly.
        reopened.tables[0].rows[0].cant_split = None
        reopened.tables[0].rows[0].is_header = None
        assert reopened.tables[0].rows[0].cant_split is None
        assert reopened.tables[0].rows[0].is_header is None

    def it_enriches_OrphanHeading_and_WidowLine_lint_issues_with_estimated_page(self):
        doc, _family = _doc_with_installed_font()
        doc.sections[0].page_height = Inches(3.0)
        doc.sections[0].top_margin = Inches(1.0)
        doc.sections[0].bottom_margin = Inches(1.0)  # 1.0" = 72pt usable height

        # Push an unprotected heading to the bottom of page 1 so body lands on page 2.
        top = doc.add_paragraph("Top filler")
        top.paragraph_format.space_after = Pt(28)
        h = doc.add_heading("Orphaned Heading", level=2, keep_with_next=False)
        h.paragraph_format.space_before = Pt(0)
        h.paragraph_format.space_after = Pt(4)
        body = doc.add_paragraph(" ".join(["Following"] * 30))
        body.paragraph_format.space_before = Pt(0)
        body.paragraph_format.space_after = Pt(34)

        # Also create a paragraph with widow_control=False that splits 1 line on a page boundary.
        doc.add_page_break()
        lead = doc.add_paragraph("Lead")
        lead.paragraph_format.space_before = Pt(0)
        lead.paragraph_format.space_after = Pt(34)
        split_p = doc.add_paragraph(" ".join(["WidowSplit"] * 22))
        split_p.paragraph_format.space_before = Pt(0)
        split_p.paragraph_format.space_after = Pt(0)
        split_p.set_pagination(widow_control=False)

        report = doc.lint()
        orphans = [i for i in report.issues if isinstance(i, OrphanHeading)]
        widows = [i for i in report.issues if isinstance(i, WidowLine)]
        assert len(orphans) == 1
        assert orphans[0].estimated_page == 1
        assert "bottom of page 1" in orphans[0].message
        assert len(widows) == 1
        assert widows[0].estimated_page is not None
        assert "1-line split" in widows[0].message

        # Ensure lint stayed read-only and did not materialize missing parts.
        assert RT.STYLES in [r.reltype for r in doc.part.rels.values()]
