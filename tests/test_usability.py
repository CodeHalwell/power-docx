"""Unit and schema tests for Stage 1 visual-QA usability APIs and bug fixes."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest
from PIL import Image

from power_docx import Document, PageSize, validate_document
from power_docx.compose import SpecError, from_spec
from power_docx.design import (
    DesignTokens,
    add_callout,
    add_divider,
    apply_tokens,
    set_table_cell_margins,
    style_table,
)
from power_docx.enum.text import WD_ALIGN_PARAGRAPH
from power_docx.oxml.ns import qn
from power_docx.render import make_contact_sheets
from power_docx.shared import Pt, RGBColor
from power_docx.validation import assert_schema_valid, document_bytes


class DescribeTableCellMargins:
    def it_writes_schema_ordered_tblCellMar_and_validates(self) -> None:
        doc = Document()
        tbl = doc.add_table(rows=2, cols=2, style="Table Grid")
        ret = tbl.set_cell_margins(top=Pt(4), bottom=Pt(5), left=Pt(6), right=Pt(7))
        assert ret is tbl

        tblPr = tbl._tbl.tblPr  # pyright: ignore[reportPrivateUsage]
        mar = tblPr.find(qn("w:tblCellMar"))
        assert mar is not None
        tags = [str(c.tag).rsplit("}", 1)[-1] for c in mar]
        assert tags == ["top", "left", "bottom", "right"]
        assert mar.find(qn("w:top")).get(qn("w:w")) == "80"  # type: ignore[union-attr]
        assert mar.find(qn("w:left")).get(qn("w:w")) == "120"  # type: ignore[union-attr]

        # Re-calling via design alias replaces cleanly rather than duplicating
        set_table_cell_margins(tbl, all=Pt(3))
        assert len(tblPr.findall(qn("w:tblCellMar"))) == 1
        assert_schema_valid(document_bytes(doc))

    def it_rejects_empty_or_negative_margins(self) -> None:
        doc = Document()
        tbl = doc.add_table(rows=1, cols=1)
        with pytest.raises(ValueError, match="at least one of"):
            tbl.set_cell_margins()
        with pytest.raises(ValueError, match="must be >= 0"):
            tbl.set_cell_margins(top=Pt(-1))


class DescribeHyperlinksAndFields:
    def it_creates_external_and_bookmark_hyperlinks_across_stories(self) -> None:
        doc = Document()
        p = doc.add_paragraph("See ")
        hl = p.add_hyperlink(
            "https://example.com/docs",
            "Documentation",
            bold=True,
            italic=True,
            font_size=Pt(11),
        )
        assert hl.address == "https://example.com/docs"
        assert hl.text == "Documentation"
        assert hl.runs[0].bold is True
        assert hl.runs[0].italic is True
        assert hl.runs[0].underline is True
        assert hl.runs[0].font.color.rgb == RGBColor(0x05, 0x63, 0xC1)

        # Internal bookmark link + footer link
        p2 = doc.add_paragraph("Jump to ")
        hl_local = p2.add_hyperlink(
            "#appendix_a",
            "Appendix A",
            color=RGBColor(0x1B, 0x36, 0x5D),
            underline=False,
        )
        assert hl_local.fragment == "appendix_a"
        assert hl_local.runs[0].underline is False

        footer_p = doc.sections[0].footer.paragraphs[0]
        footer_p.add_hyperlink("https://example.org", "example.org")

        with pytest.raises(ValueError, match="non-empty"):
            p.add_hyperlink("   ")
        with pytest.raises(ValueError, match="bookmark name"):
            p.add_hyperlink("#")

        assert validate_document(doc).is_valid

    def it_inserts_schema_valid_simple_fields_and_page_numbers(self) -> None:
        doc = Document()
        doc.add_paragraph("Body content.")
        footer_p = doc.sections[0].footer.paragraphs[0]
        footer_p.add_page_number(
            format="Page {page} of {numpages}",
            font_size=Pt(9),
            color=RGBColor(0x47, 0x55, 0x69),
        )
        flds = footer_p._p.findall(qn("w:fldSimple"))  # pyright: ignore[reportPrivateUsage]
        instrs = [f.get(qn("w:instr")) for f in flds]
        assert instrs == [" PAGE ", " NUMPAGES "]

        p_field = doc.add_paragraph()
        run = p_field.add_field("DATE", text="2026-11-30", bold=True)
        assert run.bold is True
        with pytest.raises(ValueError, match="non-empty"):
            p_field.add_field("")

        assert validate_document(doc).is_valid


class DescribeRestartedListNumbering:
    def it_allocates_distinct_start_overrides_for_independent_numbered_lists(self) -> None:
        doc = Document()
        first = doc.add_numbered_list(["Alpha", "Beta"])
        doc.add_paragraph("Intervening narrative.")
        second = doc.add_numbered_list(["One", "Two", "Three"])
        third = doc.add_numbered_list(["Five", "Six"], start=5)

        def _num_id(para: Any) -> int:
            num_pr = para._p.pPr.find(qn("w:numPr"))
            assert num_pr is not None
            return int(num_pr.find(qn("w:numId")).get(qn("w:val")))

        id1 = _num_id(first[0])
        assert _num_id(first[1]) == id1
        id2 = _num_id(second[0])
        assert id2 != id1
        id3 = _num_id(third[0])
        assert id3 not in (id1, id2)

        # Verify restart=False uses style numbering without adding per-paragraph <w:numPr>
        plain = doc.add_numbered_list(["Continue"], restart=False)
        plain_pPr = plain[0]._p.pPr  # pyright: ignore[reportPrivateUsage]
        assert plain_pPr is None or plain_pPr.find(qn("w:numPr")) is None

        # Non-numbered style raises clear ValueError
        with pytest.raises(ValueError, match="no numbering definition"):
            doc.new_list_numbering(style="Normal")

        assert validate_document(doc).is_valid


class DescribeDesignHelpers:
    def it_renders_callouts_dividers_and_styled_tables_cleanly(self) -> None:
        doc = Document()
        tokens = DesignTokens.from_preset("corporate_navy")
        apply_tokens(doc, tokens)

        add_divider(doc, tokens=tokens)
        for tone in ("info", "success", "warning", "danger"):
            p = add_callout(
                doc, f"Message for {tone}", title=tone.title(), tone=tone, tokens=tokens
            )
            assert p.text.startswith(f"{tone.title()}: ")
        add_callout(doc, "Token-derived note", tokens=tokens)

        with pytest.raises(ValueError, match="unknown callout tone"):
            add_callout(doc, "Bad", tone="critical")

        tbl = doc.add_table(rows=4, cols=3, width=doc.content_width)
        for c_idx, title in enumerate(("Metric", "Value", "Note")):
            tbl.cell(0, c_idx).text = title
        for r_idx in range(1, 4):
            for c_idx in range(3):
                tbl.cell(r_idx, c_idx).text = f"R{r_idx}C{c_idx}"
        tbl.cell(3, 0).merge(tbl.cell(3, 1))
        style_table(tbl, tokens=tokens)

        assert tbl.rows[0].is_header is True
        assert all(row.cant_split for row in tbl.rows)
        assert tbl.rows[0].cells[0].paragraphs[0].runs[0].bold is True
        assert validate_document(doc).is_valid


class DescribeComposeUpgradesAndFixes:
    def it_does_not_leak_different_first_page_into_unlinked_second_section(self) -> None:
        doc = from_spec(
            {
                "sections": [
                    {
                        "page_setup": {
                            "page_size": "letter",
                            "different_first_page_header_footer": True,
                        },
                        "header": {"text": "Section 1 Running Header"},
                        "footer": {"text": "Section 1 Footer", "page_numbers": True},
                        "blocks": [
                            {"type": "heading", "level": 1, "text": "Cover"},
                        ],
                    },
                    {
                        "start_type": "new_page",
                        "link_headers_and_footers": False,
                        "page_setup": {"page_size": "letter", "orientation": "landscape"},
                        "header": {"text": "Landscape Appendix Header"},
                        "footer": {
                            "text": "Landscape Appendix",
                            "page_numbers": "Page {page} / {numpages}",
                        },
                        "blocks": [
                            {"type": "heading", "level": 1, "text": "Wide Matrix"},
                        ],
                    },
                ],
                "lint": "raise",
            }
        )
        assert doc.sections[0].different_first_page_header_footer is True
        assert doc.sections[1].different_first_page_header_footer is False
        assert doc.sections[1].header.paragraphs[0].text == "Landscape Appendix Header"
        flds = doc.sections[1].footer.paragraphs[0]._p.findall(qn("w:fldSimple"))  # pyright: ignore[reportPrivateUsage]
        assert [f.get(qn("w:instr")) for f in flds] == [" PAGE ", " NUMPAGES "]
        assert validate_document(doc).is_valid

    def it_supports_callout_divider_hyperlinks_restarted_lists_and_styled_tables(self) -> None:
        doc = from_spec(
            {
                "design": "corporate_navy",
                "vars": {"portal": "https://portal.example.com"},
                "blocks": [
                    {"type": "heading", "level": 1, "text": "Operations Guide"},
                    {"type": "divider", "thickness_pt": 1.0},
                    {
                        "type": "callout",
                        "title": "Action Required",
                        "tone": "warning",
                        "text": "Review changes in {{portal}} before Friday.",
                    },
                    {
                        "type": "paragraph",
                        "runs": [
                            "Open ",
                            {"text": "Status Portal", "url": "{{portal}}", "bold": True},
                            " for live metrics.",
                        ],
                    },
                    {"type": "list", "ordered": True, "items": ["First A", "Second A"]},
                    {"type": "paragraph", "text": "Break between procedures."},
                    {
                        "type": "list",
                        "ordered": True,
                        "start": 1,
                        "items": ["First B", "Second B"],
                    },
                    {
                        "type": "table",
                        "styled": True,
                        "headers": ["Region", "ARR", "Growth"],
                        "rows": [["NA", "$4.2M", "+24%"], ["EMEA", "$2.8M", "+19%"]],
                        "col_ratios": [2, 1, 1],
                        "col_alignments": ["left", "right", "right"],
                        "cell_padding": {"x": "8pt", "y": "5pt"},
                    },
                ],
                "lint": "raise",
            }
        )

        # Hyperlink exists and resolves to interpolated URL
        link_paras = [p for p in doc.paragraphs if p.hyperlinks]
        assert len(link_paras) == 1
        assert link_paras[0].hyperlinks[0].address == "https://portal.example.com"
        assert link_paras[0].hyperlinks[0].runs[0].bold is True

        # Two ordered lists got distinct numIds
        list_paras = [p for p in doc.paragraphs if p.text in ("First A", "First B")]
        num_ids = [
            int(p._p.pPr.find(qn("w:numPr")).find(qn("w:numId")).get(qn("w:val")))  # type: ignore[union-attr]  # pyright: ignore[reportPrivateUsage]
            for p in list_paras
        ]
        assert len(set(num_ids)) == 2

        # Styled table got alignment + margins + header shading
        tbl = doc.tables[0]
        assert tbl.cell(1, 1).paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.RIGHT
        assert tbl._tbl.tblPr.find(qn("w:tblCellMar")) is not None  # pyright: ignore[reportPrivateUsage]
        assert validate_document(doc).is_valid

    def it_raises_spec_error_for_invalid_callout_tone(self) -> None:
        with pytest.raises(SpecError) as exc_info:
            from_spec({"blocks": [{"type": "callout", "text": "Oops", "tone": "bogus"}]})
        assert exc_info.value.path == "blocks[0].tone"


class DescribeContactSheetLandscapeFraming:
    def it_frames_landscape_pages_tightly_without_portrait_letterboxing(
        self, tmp_path: Path
    ) -> None:
        portrait = tmp_path / "page-01.png"
        landscape = tmp_path / "page-02.png"
        Image.new("RGB", (400, 520), (255, 255, 255)).save(str(portrait), format="PNG")
        Image.new("RGB", (660, 420), (255, 255, 255)).save(str(landscape), format="PNG")

        out_dir = tmp_path / "sheets"
        sheets = make_contact_sheets([portrait, landscape], out_dir, columns=2, rows=1)
        assert len(sheets) == 1
        # Also test a landscape-only sheet (should be compact vertically, not portrait-tall!)
        land_dir = tmp_path / "land_sheets"
        land_sheets = make_contact_sheets([landscape], land_dir, columns=1, rows=1, thumb_width=320)
        im: Any = Image.open(land_sheets[0])
        with im:
            assert int(im.width) > int(im.height)
        _ = PageSize.LETTER


class DescribeVisualQaLibraryFixes:
    def it_deduplicates_merged_row_cells_without_ephemeral_proxy_id_collisions(self) -> None:
        doc = Document()
        tbl = doc.add_table(rows=3, cols=7, style="Table Grid")
        tbl.cell(0, 0).merge(tbl.cell(1, 0)).text = "Procedure"
        tbl.cell(0, 1).text = "Screen"
        tbl.cell(0, 2).merge(tbl.cell(0, 5)).text = "Treatment"
        tbl.cell(0, 6).text = "Follow-Up"
        for idx, lbl in enumerate(("D-14", "Day 1", "Wk 4", "Wk 12", "Wk 24", "Wk 28"), start=1):
            tbl.cell(1, idx).text = lbl

        row0_texts = [c.text for c in tbl.rows[0].unique_cells]
        row1_texts = [c.text for c in tbl.rows[1].unique_cells]
        assert row0_texts == ["Procedure", "Screen", "Treatment", "Follow-Up"]
        assert row1_texts == ["Procedure", "D-14", "Day 1", "Wk 4", "Wk 12", "Wk 24", "Wk 28"]

        style_table(tbl, header_rows=2)
        for r_i in (0, 1):
            for c in tbl.rows[r_i].unique_cells:
                shd = c._tc.tcPr.find(qn("w:shd"))  # type: ignore[union-attr]  # pyright: ignore[reportPrivateUsage]
                assert shd is not None, f"Header cell {c.text!r} missed shading!"
        assert validate_document(doc).is_valid

    def it_unlinks_even_page_headers_and_footers_in_add_section_when_enabled(self) -> None:
        doc = Document()
        doc.settings.odd_and_even_pages_header_footer = True
        s0 = doc.sections[0]
        s0.header.paragraphs[0].text = "S0 Odd Header"
        s0.even_page_header.paragraphs[0].text = "S0 Even Header"
        s0.footer.paragraphs[0].text = "S0 Odd Footer"
        s0.even_page_footer.paragraphs[0].text = "S0 Even Footer"

        s1 = doc.add_landscape_section(link_headers_and_footers=False)
        assert s0._sectPr is not s1._sectPr  # pyright: ignore[reportPrivateUsage]
        assert s0.content_width != s1.content_width
        assert s1.header.is_linked_to_previous is False
        assert s1.footer.is_linked_to_previous is False
        assert s1.even_page_header.is_linked_to_previous is False
        assert s1.even_page_footer.is_linked_to_previous is False

        s1.even_page_header.paragraphs[0].text = "S1 Even Header"
        s1.even_page_footer.paragraphs[0].text = "S1 Even Footer"
        # Section 0's even header/footer MUST NOT have been clobbered!
        assert s0.even_page_header.paragraphs[0].text == "S0 Even Header"
        assert s0.even_page_footer.paragraphs[0].text == "S0 Even Footer"
        assert doc.sections[0].even_page_header.paragraphs[0].text == "S0 Even Header"
        assert doc.sections[1].even_page_header.paragraphs[0].text == "S1 Even Header"
        assert validate_document(doc).is_valid

    def it_clears_inherited_footer_style_tab_stops_in_add_right_tab_stop(self) -> None:
        from power_docx.shared import Inches

        doc = Document()
        sec = doc.sections[0]
        sec.set_margins(all=Inches(0.75))  # 7.0" content width (> default 6.5" Footer tab)
        p = sec.footer.paragraphs[0]
        p.add_right_tab_stop(sec.content_width)
        p.add_run("Left Label\t")
        p.add_page_number()

        tabs_elm = p._p.pPr.find(qn("w:tabs"))  # type: ignore[union-attr]  # pyright: ignore[reportPrivateUsage]
        assert tabs_elm is not None
        entries = [(t.get(qn("w:val")), t.get(qn("w:pos"))) for t in tabs_elm.findall(qn("w:tab"))]
        assert ("clear", "4680") in entries
        assert ("clear", "9360") in entries
        assert any(val == "right" and pos == "10080" for val, pos in entries)
        assert validate_document(doc).is_valid
