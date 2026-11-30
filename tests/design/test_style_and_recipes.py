"""Unit tests for token-to-style mapping, document recipes, and compose integration."""

from __future__ import annotations

import zipfile
from io import BytesIO
from typing import Any, cast

import pytest
from lxml import etree

from power_docx import Document, SpecError
from power_docx.compose import from_spec
from power_docx.design import (
    DesignTokens,
    apply_tokens,
    article,
    available_recipes,
    build_recipe,
    letter,
    memo,
    report,
)
from power_docx.design.style import (
    _PPR_TAG_ORDER,  # pyright: ignore[reportPrivateUsage]
    _TBLPR_TAG_ORDER,  # pyright: ignore[reportPrivateUsage]
    _TCPR_TAG_ORDER,  # pyright: ignore[reportPrivateUsage]
)
from power_docx.document import Document as DocumentObject
from power_docx.layout import PageSize
from power_docx.oxml.ns import qn
from power_docx.shared import Inches, Pt, RGBColor
from power_docx.styles.style import CharacterStyle, ParagraphStyle


def _assert_wml_element_order(doc: DocumentObject) -> None:
    """Assert every pPr, tcPr, and tblPr in *doc* follows ECMA-376 child sequence."""
    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    with zipfile.ZipFile(buf) as z:
        for name in z.namelist():
            if not name.startswith("word/") or not name.endswith(".xml"):
                continue
            if name.startswith("word/theme/"):
                continue
            root = etree.fromstring(z.read(name))
            for container, seq in (
                ("pPr", _PPR_TAG_ORDER),
                ("tcPr", _TCPR_TAG_ORDER),
                ("tblPr", _TBLPR_TAG_ORDER),
            ):
                idx_map = {tag: i for i, tag in enumerate(seq)}
                for elm in root.iter(qn(f"w:{container}")):
                    prev = -1
                    for child in elm:
                        local = str(child.tag).rsplit("}", 1)[-1]
                        if local in idx_map:
                            assert idx_map[local] >= prev, (
                                f"{name}: out-of-order <w:{local}> in <w:{container}>"
                            )
                            prev = idx_map[local]


class DescribeApplyTokens:
    def it_creates_and_updates_core_word_styles_and_theme(self) -> None:
        doc = Document()
        tokens = DesignTokens.from_preset("corporate_navy")
        updated = tokens.apply_to(doc)

        for expected in (
            "Normal",
            "Body",
            "Body Text",
            "Title",
            "Subtitle",
            "Heading 1",
            "Heading 2",
            "Heading 3",
            "Caption",
            "Quote",
            "Code",
            "Code Char",
        ):
            assert expected in updated
            assert expected in doc.styles

        # Verify Heading 1 typography, pagination protection, and theme-font attr cleanup
        h1 = cast(ParagraphStyle, doc.styles["Heading 1"])
        assert h1.font.name == "Georgia"
        assert h1.font.size == Pt(18)
        assert h1.font.bold is True
        assert h1.font.color.rgb == RGBColor(0x0B, 0x25, 0x45)
        assert h1.paragraph_format.keep_with_next is True
        assert h1.paragraph_format.keep_together is True

        # Ensure w:asciiTheme / w:hAnsiTheme were stripped so explicit font wins in Word
        h1_rfonts = h1._style_elm.find(f"{qn('w:rPr')}/{qn('w:rFonts')}")  # pyright: ignore[reportPrivateUsage]
        assert h1_rfonts is not None
        assert qn("w:asciiTheme") not in h1_rfonts.attrib
        assert qn("w:hAnsiTheme") not in h1_rfonts.attrib

        # Verify Body, Caption, Quote, Code, Code Char
        body = cast(ParagraphStyle, doc.styles["Body"])
        assert body.font.name == "Calibri"
        assert body.font.size == Pt(11)
        assert body.font.color.rgb == RGBColor(0x1C, 0x28, 0x33)

        caption = cast(ParagraphStyle, doc.styles["Caption"])
        caption_any: Any = caption
        assert caption_any.hidden is False
        assert caption.font.size == Pt(9)
        assert caption.font.italic is True
        assert caption.font.bold is False

        quote = cast(ParagraphStyle, doc.styles["Quote"])
        quote_pPr = quote._style_elm.find(qn("w:pPr"))  # pyright: ignore[reportPrivateUsage]
        assert quote_pPr is not None
        assert quote_pPr.find(f"{qn('w:pBdr')}/{qn('w:left')}") is not None
        assert quote_pPr.find(qn("w:shd")) is not None

        code = cast(ParagraphStyle, doc.styles["Code"])
        assert code.font.name == "Consolas"
        assert code.font.size == Pt(9.5)
        assert code.paragraph_format.keep_together is True
        code_pPr = code._style_elm.find(qn("w:pPr"))  # pyright: ignore[reportPrivateUsage]
        assert code_pPr is not None
        assert code_pPr.find(qn("w:shd")) is not None
        assert code_pPr.find(qn("w:pBdr")) is not None

        code_char = cast(CharacterStyle, doc.styles["Code Char"])
        assert code_char.font.name == "Consolas"

        # Theme synced
        assert doc.theme is not None
        assert doc.theme.colors["accent1"] == RGBColor(0x0B, 0x25, 0x45)
        assert doc.theme.fonts.major == "Georgia"
        assert doc.theme.fonts.minor == "Calibri"

        # Round-trip & WML sequence order check
        _assert_wml_element_order(doc)
        buf = BytesIO()
        doc.save(buf)
        buf.seek(0)
        reopened = Document(buf)
        assert "Code" in reopened.styles
        assert "Body" in reopened.styles
        assert cast(ParagraphStyle, reopened.styles["Heading 1"]).font.name == "Georgia"

    def it_respects_update_theme_False_and_create_missing_False(self) -> None:
        doc = Document()
        assert doc.theme is not None
        orig_accent1 = doc.theme.colors["accent1"]
        orig_major = doc.theme.fonts.major

        tokens = DesignTokens.from_preset("editorial")
        updated = apply_tokens(doc, tokens, update_theme=False, create_missing=False)

        assert doc.theme.colors["accent1"] == orig_accent1
        assert doc.theme.fonts.major == orig_major
        assert "Body" not in doc.styles
        assert "Code" not in doc.styles
        assert "Code Char" not in doc.styles
        assert "Heading 1" in updated


class DescribeDocumentRecipes:
    def it_lists_and_dispatches_all_four_recipes_lint_clean(self) -> None:
        assert available_recipes() == ("article", "letter", "memo", "report")

        for name in available_recipes():
            doc = build_recipe(name)
            assert doc.lint().is_clean, f"{name} recipe failed lint: {doc.lint().summary()}"
            _assert_wml_element_order(doc)
            buf = BytesIO()
            doc.save(buf)
            buf.seek(0)
            reopened = Document(buf)
            assert reopened.lint().is_clean

        with pytest.raises(ValueError, match="unknown recipe"):
            build_recipe("poster")

    def it_builds_a_customized_report_with_cover_metrics_and_headers(self) -> None:
        tokens = DesignTokens.from_seed(
            "#1E40AF", harmony="analogous", heading_font="Georgia", body_font="Calibri"
        )
        doc = report(
            title="Q4 Operations Review",
            subtitle="Throughput & Reliability",
            author="Platform Team",
            organization="Acme Corp",
            date="2026-11-30",
            executive_summary="Throughput increased 24% YoY.\n\nLatency dropped 18%.",
            key_metrics=[("Throughput", "+24%"), ("p99 Latency", "-18%"), ("Uptime", "99.98%")],
            sections=[
                ("Regional Performance", "All regions remained below 65% CPU."),
                ("Next Quarter", ["Automate failover", "Upgrade clusters"]),
            ],
            tokens=tokens,
            page_size=PageSize.A4,
        )

        assert doc.lint().is_clean
        assert doc.core_properties.title == "Q4 Operations Review"
        assert doc.core_properties.author == "Platform Team"
        assert abs(doc.sections[0].page_width.mm - 210.0) < 0.5  # type: ignore[union-attr]
        assert doc.sections[0].different_first_page_header_footer is True
        assert "Q4 Operations Review" in doc.sections[0].header.paragraphs[0].text
        assert len(doc.tables) == 1
        metrics_tbl = doc.tables[0]
        assert metrics_tbl.rows[0].is_header is True
        assert all(r.cant_split is True for r in metrics_tbl.rows)
        assert metrics_tbl.total_width is not None
        assert int(metrics_tbl.total_width) <= int(doc.content_width) + Inches(0.02)
        _assert_wml_element_order(doc)

    def it_builds_a_customized_memo_with_metadata_table_summary_and_actions(self) -> None:
        doc = memo(
            to=["Engineering Leads", "Product Leads"],
            from_="VP Engineering",
            date="2026-11-30",
            subject="v2.6 Release Readiness",
            cc="Release Ops",
            summary="All Phase 6 milestones are complete and ready for sign-off.",
            sections=[("Release Scope", "DesignTokens, theme1.xml reader, and 4 recipes.")],
            action_items=["Review PR #7", "Tag release candidate"],
            tokens="minimal_mono",
        )

        assert doc.lint().is_clean
        assert doc.core_properties.title == "v2.6 Release Readiness"
        assert doc.core_properties.author == "VP Engineering"
        assert len(doc.tables) == 1
        meta_tbl = doc.tables[0]
        assert len(meta_tbl.rows) == 5  # TO, FROM, DATE, SUBJECT, CC
        assert meta_tbl.cell(0, 1).text == "Engineering Leads, Product Leads"
        assert meta_tbl.cell(3, 1).text == "v2.6 Release Readiness"
        assert meta_tbl.cell(4, 1).text == "Release Ops"
        texts = [p.text for p in doc.paragraphs]
        assert "MEMORANDUM" in texts
        assert "Action Items" in texts
        assert "Review PR #7" in texts
        _assert_wml_element_order(doc)

    def it_builds_a_customized_letter_and_article(self) -> None:
        ltr = letter(
            sender_name="Ada Lovelace",
            sender_address=["12 Analytical Way", "London SW1A 1AA"],
            date="30 November 2026",
            recipient_name="Charles Babbage",
            recipient_address=["1 Dorset Street", "London W1U 4EG"],
            subject="Engine Specification Notes",
            body=["Thank you for sharing the latest draft.", "Please find our notes enclosed."],
            signature_title="Chief Mathematician",
            tokens="editorial",
        )
        assert ltr.lint().is_clean
        ltr_texts = [p.text for p in ltr.paragraphs]
        assert any("Re: Engine Specification Notes" in t for t in ltr_texts)
        assert any("Dear Charles Babbage," in t for t in ltr_texts)
        assert any("Chief Mathematician" in t for t in ltr_texts)
        _assert_wml_element_order(ltr)

        art = article(
            title="Page-Aware Authoring in OOXML",
            subtitle="Deterministic Layout Without Office",
            authors=["Ada Lovelace", "Grace Hopper"],
            date="November 2026",
            abstract="We describe page-aware layout primitives for WordprocessingML.",
            keywords=["OOXML", "layout", "typography"],
            sections=[("Introduction", "Documents flow dynamically across pages.")],
            references=["ISO/IEC 29500-1:2016, Office Open XML File Formats."],
            tokens="editorial",
            page_size="a4",
        )
        assert art.lint().is_clean
        assert art.core_properties.author == "Ada Lovelace, Grace Hopper"
        assert art.core_properties.keywords == "OOXML, layout, typography"
        art_texts = [p.text for p in art.paragraphs]
        assert "Abstract" in art_texts
        assert "References" in art_texts
        _assert_wml_element_order(art)


class DescribeComposeDesignIntegration:
    def it_applies_design_preset_seed_and_overrides_in_from_spec(self) -> None:
        doc = from_spec(
            {
                "design": {
                    "preset": "corporate_navy",
                    "overrides": {"palette.primary": "#0F766E", "typography.body.size": 10.5},
                },
                "blocks": [
                    {"type": "heading", "level": 1, "text": "Executive Overview"},
                    {"type": "paragraph", "style": "Body", "text": "Styled from tokens."},
                    {"type": "paragraph", "style": "Quote", "text": "Key highlight."},
                    {"type": "paragraph", "style": "Code", "text": "power-docx lint report.docx"},
                ],
                "lint": "raise",
            }
        )

        assert doc.theme is not None
        assert doc.theme.colors["accent1"] == RGBColor(0x0F, 0x76, 0x6E)
        assert cast(ParagraphStyle, doc.styles["Heading 1"]).font.color.rgb == RGBColor(
            0x0F, 0x76, 0x6E
        )
        assert cast(ParagraphStyle, doc.styles["Body"]).font.size == Pt(10.5)

        # Also accepts a bare preset string
        doc2 = from_spec(
            {
                "design": "minimal_mono",
                "blocks": [{"type": "paragraph", "style": "Body", "text": "Hello"}],
                "lint": "raise",
            }
        )
        assert doc2.theme is not None
        assert doc2.theme.colors["accent1"] == RGBColor(0x0F, 0x76, 0x6E)

        # Invalid design raises SpecError pointing at 'design'
        with pytest.raises(SpecError) as exc_info:
            from_spec({"design": "unknown_preset_xyz", "blocks": []})
        assert exc_info.value.path == "design"
