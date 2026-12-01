"""Release-blocking integration harness: OOXML schema + save->open->save round-trip gates.

Every Phase 0–7 feature surface that emits XML is exercised end-to-end and
must pass BOTH:

1. Strict ECMA-376 WML/DML/OPC XSD validation + package repair-trigger checks
   (:func:`power_docx.validation.assert_schema_valid`).
2. Semantic save → reopen → save round-trip fidelity
   (:func:`power_docx.validation.roundtrip_changes` returns ``[]``).
"""

from __future__ import annotations

import io
import struct
import zlib
from pathlib import Path

import pytest

from power_docx import Document, PageSize, validate_document
from power_docx.compose import from_spec, from_yaml
from power_docx.design import (
    DesignTokens,
    article,
    available_presets,
    letter,
    memo,
    report,
)
from power_docx.document import Document as DocumentObject
from power_docx.enum.dml import MSO_THEME_COLOR
from power_docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from power_docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from power_docx.shared import Inches, Pt, RGBColor
from power_docx.validation import assert_schema_valid, document_bytes, roundtrip_changes


def _png_bytes(width: int = 120, height: int = 80) -> bytes:
    def chunk(tag: bytes, payload: bytes) -> bytes:
        crc = zlib.crc32(tag + payload) & 0xFFFFFFFF
        return struct.pack(">I", len(payload)) + tag + payload + struct.pack(">I", crc)

    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    raw = b"".join(b"\x00" + b"\x2B\x4A\xCB" * width for _ in range(height))
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", ihdr)
        + chunk(b"IDAT", zlib.compress(raw))
        + chunk(b"IEND", b"")
    )


def _assert_roundtrip_and_schema_clean(doc_or_bytes: DocumentObject | bytes) -> None:
    """Assert 0 schema violations, 0 save->open->save part diffs, and valid reopen."""
    save1 = document_bytes(doc_or_bytes)
    assert_schema_valid(save1)

    reopened = Document(io.BytesIO(save1))
    save2 = document_bytes(reopened)
    assert_schema_valid(save2)

    changed = roundtrip_changes(save1, save2)
    assert changed == [], f"Save->open->save mutated package parts: {changed}"

    # Verify a third reopen still parses cleanly
    _ = Document(io.BytesIO(save2))


class DescribeIntegrationRoundTripAndSchemaGate:
    def it_passes_on_blank_and_rich_imperative_multisection_document(self) -> None:
        # 1. Blank default document
        _assert_roundtrip_and_schema_clean(Document())

        # 2. Rich multi-section document hitting layout, tables, spans, images,
        # headers/footers, tabs, comments, pagination, and theme edits
        doc = Document()
        doc.core_properties.title = "Integration Gate Document"
        doc.core_properties.author = "QA Harness"
        doc.settings.odd_and_even_pages_header_footer = True

        s0 = doc.sections[0]
        s0.set_page_size(PageSize.LETTER).set_margins(all=Inches(1.0))
        s0.different_first_page_header_footer = True
        s0.first_page_header.paragraphs[0].text = "Cover Header"
        s0.header.paragraphs[0].text = "Primary Running Header"
        s0.even_page_header.paragraphs[0].text = "Even Running Header"
        hdr_tbl = s0.footer.add_table(rows=1, cols=2, width=s0.content_width)
        hdr_tbl.cell(0, 0).text = "Confidential"
        hdr_tbl.cell(0, 1).text = "2026"

        h1 = doc.add_heading("1. Overview", level=1, keep_with_next=True)
        assert h1.paragraph_format.keep_with_next is True

        p = doc.add_paragraph("Summary with ")
        r_bold = p.add_run("bold emphasis")
        r_bold.bold = True
        r_bold.font.color.rgb = RGBColor(0x1E, 0x40, 0xAF)
        p.add_run(" and tab\tvalue.")
        p.paragraph_format.tab_stops.add_tab_stop(  # type: ignore[reportUnknownMemberType]
            Inches(4.0), WD_TAB_ALIGNMENT.RIGHT
        )
        p.set_pagination(widow_control=True, keep_together=True)
        doc.add_comment(r_bold, text="Confirmed in ledger.", author="Auditor", initials="AU")

        # Column-fitted table with repeating header, cant_split, merges, margins, and alignment
        tbl = doc.add_table(rows=3, cols=3, style="Table Grid", col_ratios=[1, 2, 1])
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.set_cell_margins(top=Pt(4), bottom=Pt(4), left=Pt(6), right=Pt(6))
        tbl.rows[0].is_header = True
        for row in tbl.rows:
            row.cant_split = True
        for idx, text in enumerate(("Region", "Summary", "Delta")):
            cell = tbl.rows[0].cells[idx]
            cell.text = text
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        tbl.cell(1, 0).text = "EMEA"
        tbl.cell(1, 1).text = "Steady expansion"
        tbl.cell(1, 2).text = "+14%"
        merged = tbl.cell(2, 0).merge(tbl.cell(2, 1))
        merged.text = "Total (all regions)"
        tbl.cell(2, 2).text = "+24%"

        # Hyperlink, field, restarted numbered lists, callout, and divider
        p_link = doc.add_paragraph("Reference: ")
        p_link.add_hyperlink("https://example.com/spec", "Spec Portal", bold=True)
        doc.add_numbered_list(["First check", "Second check"])
        doc.add_numbered_list(["Restarted step 1", "Restarted step 2"])
        s0.footer.paragraphs[0].add_page_number(format="Page {page} of {numpages}", font_size=Pt(9))

        # Multiple inline pictures (verifies unique wp:docPr IDs + column clamping)
        doc.add_picture(io.BytesIO(_png_bytes(900, 300)), fit_to_width=True)
        doc.add_picture(io.BytesIO(_png_bytes(200, 150)), max_width=Inches(3.0))

        # Landscape section with unlinked header & page break
        s1 = doc.add_landscape_section(link_headers_and_footers=False)
        s1.header.paragraphs[0].text = "Landscape Appendix"
        doc.add_heading("Appendix A", level=1, keep_with_next=True)
        doc.add_paragraph("Wide landscape narrative.").alignment = WD_ALIGN_PARAGRAPH.LEFT

        # Theme mutations
        assert doc.theme is not None
        doc.theme.colors[MSO_THEME_COLOR.ACCENT_1] = "#0F766E"
        doc.theme.fonts.major = "Georgia"
        doc.theme.fonts.minor = "Calibri"

        doc.apply_pagination_defaults(keep_table_rows_together=True)
        assert doc.lint().is_clean

        _assert_roundtrip_and_schema_clean(doc)
        report_obj = validate_document(doc)
        assert report_obj.is_valid

    def it_passes_on_declarative_compose_spec_and_yaml(self, tmp_path: Path) -> None:
        img_path = tmp_path / "chart.png"
        img_path.write_bytes(_png_bytes(400, 200))

        doc = from_spec(
            {
                "properties": {"title": "Composed Integration Doc", "author": "Agent"},
                "design": {
                    "preset": "corporate_navy",
                    "overrides": {"palette.primary": "#0F766E"},
                },
                "sections": [
                    {
                        "page_setup": {"page_size": "letter", "margins": "1in"},
                        "header": {"text": "Composed Header", "alignment": "right"},
                        "blocks": [
                            {"type": "heading", "level": 1, "text": "Executive Brief"},
                            {
                                "type": "paragraph",
                                "style": "Body",
                                "runs": [
                                    "Growth hit ",
                                    {
                                        "text": "{{growth}}",
                                        "bold": True,
                                        "comment": {"text": "Verified", "author": "QA"},
                                    },
                                    ".",
                                ],
                            },
                            {"type": "paragraph", "style": "Quote", "text": "Key pull quote."},
                            {
                                "type": "paragraph",
                                "style": "Code",
                                "text": "power-docx lint a.docx",
                            },
                            {
                                "type": "list",
                                "ordered": False,
                                "items": ["First", {"text": "Second", "items": ["Nested"]}],
                            },
                            {
                                "type": "table",
                                "headers": ["Item", "Value"],
                                "rows": [["Revenue", "$4.2M"]],
                                "col_ratios": [1, 1],
                                "repeat_header": True,
                                "cant_split": True,
                            },
                            {
                                "type": "image",
                                "path": "chart.png",
                                "caption": "Figure 1: Trend",
                            },
                        ],
                    },
                    {
                        "start_type": "new_page",
                        "page_setup": {"page_size": "a4", "orientation": "landscape"},
                        "header": {"text": "Appendix"},
                        "blocks": [
                            {"type": "heading", "level": 1, "text": "Appendix"},
                            {"type": "paragraph", "style": "Body", "text": "Wide table page."},
                        ],
                    },
                ],
                "lint": "raise",
            },
            vars={"growth": "24%"},
            base_dir=tmp_path,
        )
        _assert_roundtrip_and_schema_clean(doc)

        yaml_spec = tmp_path / "doc.yaml"
        yaml_spec.write_text(
            "design: minimal_mono\n"
            "blocks:\n"
            "  - type: heading\n"
            "    level: 1\n"
            "    text: YAML Gate\n"
            "  - type: paragraph\n"
            "    style: Body\n"
            "    text: Round-trip clean.\n",
            encoding="utf-8",
        )
        yaml_doc = from_yaml(yaml_spec)
        _assert_roundtrip_and_schema_clean(yaml_doc)

    @pytest.mark.parametrize("preset", available_presets())
    def it_passes_for_every_design_preset_and_all_four_recipes(self, preset: str) -> None:
        tokens = DesignTokens.from_preset(preset)
        docs = [
            report(
                title=f"{preset} Report",
                subtitle="Validation Gate",
                author="Engineering",
                date="2026-11-30",
                executive_summary="Summary text.",
                key_metrics=[("Score", "100%"), ("Latency", "12ms")],
                tokens=tokens,
            ),
            memo(
                to="Team",
                from_="Lead",
                date="2026-11-30",
                subject=f"{preset} Memo",
                cc="Ops",
                summary="Short summary.",
                action_items=["Verify schema", "Ship release"],
                tokens=tokens,
            ),
            letter(
                sender_name="Ada Lovelace",
                sender_address=["12 Analytical Way"],
                date="2026-11-30",
                recipient_name="Charles Babbage",
                recipient_address=["1 Dorset Street"],
                subject="Schema Gate",
                signature_title="Engineer",
                tokens=tokens,
            ),
            article(
                title=f"{preset} Article",
                subtitle="Sub",
                authors=["Ada", "Grace"],
                date="2026-11-30",
                abstract="Abstract text.",
                keywords=["ooxml", "xsd"],
                references=["ISO/IEC 29500-1:2016"],
                tokens=tokens,
            ),
        ]
        for d in docs:
            assert d.lint().is_clean
            _assert_roundtrip_and_schema_clean(d)

    def it_preserves_seed_harmony_tokens_and_real_docx_roundtrip(self) -> None:
        seed_tokens = DesignTokens.from_seed(
            "#1E40AF",
            harmony="triadic",
            heading_font="Georgia",
            body_font="Calibri",
            code_font="Consolas",
        ).with_overrides({"typography.body.size": Pt(10.5)})

        doc = Document()
        seed_tokens.apply_to(doc)
        doc.add_heading("Seed Heading", level=1, keep_with_next=True)
        doc.add_paragraph("Body paragraph", style="Body")
        doc.add_paragraph("Quote paragraph", style="Quote")
        doc.add_paragraph("code = 42", style="Code")
        doc.add_paragraph("Figure caption", style="Caption")
        _assert_roundtrip_and_schema_clean(doc)
