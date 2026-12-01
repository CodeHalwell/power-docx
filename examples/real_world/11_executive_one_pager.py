"""11 — Executive One-Pager (dense 1-page strategy sheet, 2-col layout table, horizontal bars)."""

from __future__ import annotations

import io

from _brands import STRATEGY_CHARCOAL
from _common import (
    add_callout_box,
    add_divider,
    add_footer_with_page_numbers,
    add_kpi_strip,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    make_horizontal_bar_chart_png,
    pick_rgb,
    save_standalone,
)

ensure_repo_on_path()

from power_docx import Document, PageSize  # noqa: E402
from power_docx.design.style import set_cell_shading, set_table_borders  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.table import WD_TABLE_ALIGNMENT  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT  # noqa: E402
from power_docx.shared import Inches, Pt, RGBColor  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "FY2027 AI Document Platform — Executive One-Pager"
    doc.core_properties.author = "Corporate Strategy"

    sec = doc.sections[0]
    sec.set_page_size(PageSize.LETTER).set_margins(
        top=Inches(0.55), bottom=Inches(0.55), left=Inches(0.65), right=Inches(0.65)
    )
    STRATEGY_CHARCOAL.apply_to(doc)
    for name, before, after in (
        ("Title", 0, 1),
        ("Subtitle", 0, 4),
        ("Heading 1", 7, 2),
        ("Heading 2", 5, 2),
        ("Normal", 0, 3),
        ("Body", 0, 3),
        ("Caption", 2, 3),
    ):
        st = doc.styles[name]
        st.paragraph_format.space_before = Pt(before)  # type: ignore[union-attr]
        st.paragraph_format.space_after = Pt(after)  # type: ignore[union-attr]

    add_footer_with_page_numbers(
        sec,
        "Northstar Enterprise Cloud — Confidential Strategy Brief (FY2027)",
        tokens=STRATEGY_CHARCOAL,
    )

    primary = pick_rgb(STRATEGY_CHARCOAL, "primary", fallback=RGBColor(0x0F, 0x17, 0x2A))
    accent = pick_rgb(STRATEGY_CHARCOAL, "accent", fallback=RGBColor(0x0D, 0x94, 0x88))
    surface = pick_rgb(STRATEGY_CHARCOAL, "surface", fallback=RGBColor(0xF8, 0xFA, 0xFC))
    border = pick_rgb(STRATEGY_CHARCOAL, "border", fallback=RGBColor(0xCB, 0xD5, 0xE1))

    # Compact masthead with right-aligned classification tag
    p_top = doc.add_paragraph()
    p_top.paragraph_format.space_after = Pt(2)
    p_top.paragraph_format.tab_stops.add_tab_stop(  # type: ignore[reportUnknownMemberType]
        sec.content_width, WD_TAB_ALIGNMENT.RIGHT
    )
    r_h = p_top.add_run("FY2027 ENTERPRISE DOCUMENT AUTOMATION — ONE-PAGER")
    r_h.bold = True
    r_h.font.size = Pt(15)
    r_h.font.color.rgb = primary
    r_tag = p_top.add_run("\tBOARD STRATEGY | NOV 2026")
    r_tag.bold = True
    r_tag.font.size = Pt(8.5)
    r_tag.font.color.rgb = accent

    add_divider(
        doc, tokens=STRATEGY_CHARCOAL, thickness_pt=1.5, space_before=Pt(1), space_after=Pt(4)
    )

    add_kpi_strip(
        doc,
        [
            ("FY27 Target ARR", "$148M", "+31% YoY"),
            ("Gross Margin", "82.4%", "+180 bps"),
            ("Enterprise Win Rate", "44%", "+7 pp YoY"),
            ("Payback Period", "11.2 mo", "-2.4 mo"),
        ],
        tokens=STRATEGY_CHARCOAL,
    )

    # Borderless two-column executive brief layout table
    cols_tbl = doc.add_table(rows=1, cols=2, width=sec.content_width, col_ratios=[1.15, 0.85])
    cols_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(
        cols_tbl, color=border, outer_val="none", inner_h_val="none", inner_v_val="none"
    )
    cols_tbl.set_cell_margins(top=Pt(4), bottom=Pt(4), left=Pt(2), right=Pt(8))
    cols_tbl.rows[0].cant_split = True

    left = cols_tbl.cell(0, 0)
    p_l1 = left.paragraphs[0]
    r_l1 = p_l1.add_run("STRATEGIC THESIS & 3 PILLARS")
    r_l1.bold = True
    r_l1.font.size = Pt(10)
    r_l1.font.color.rgb = primary
    p_l1.paragraph_format.space_after = Pt(3)

    for bullet_title, bullet_text in (
        (
            "1. Regulated Workflows First: ",
            "Capture high-retention legal, financial, and clinical documentation teams where "
            "ISO/IEC 29500 schema compliance is non-negotiable.",
        ),
        (
            "2. Agent-Native Authoring: ",
            "Ship bundled AI skills + safe YAML pipelines so enterprise engineering teams "
            "generate verified Word packages in CI without human formatting passes.",
        ),
        (
            "3. Visual QA Automation: ",
            "Differentiate with headless rendering, contact sheets, and SARIF lint outputs "
            "integrated directly into GitHub and Jira approval workflows.",
        ),
    ):
        pb = left.add_paragraph()
        pb.paragraph_format.space_before = Pt(1)
        pb.paragraph_format.space_after = Pt(3)
        rt = pb.add_run(bullet_title)
        rt.bold = True
        rt.font.size = Pt(9)
        rt.font.color.rgb = accent
        rb = pb.add_run(bullet_text)
        rb.font.size = Pt(9)

    right = cols_tbl.cell(0, 1)
    set_cell_shading(right, surface)
    p_r1 = right.paragraphs[0]
    r_r1 = p_r1.add_run("TOP EXECUTION RISKS & MITIGATIONS")
    r_r1.bold = True
    r_r1.font.size = Pt(10)
    r_r1.font.color.rgb = primary
    p_r1.paragraph_format.space_after = Pt(3)

    for risk_k, risk_v in (
        ("Enterprise Security Review: ", "Pre-certify SOC 2 Type II + air-gapped XSD engine."),
        ("Legacy Template Drift: ", "Provide automated style-token extractor for .dotx files."),
        ("Field Capacity: ", "Certify 18 GSI implementation partners by Q1 2027."),
    ):
        pr = right.add_paragraph()
        pr.paragraph_format.space_before = Pt(1)
        pr.paragraph_format.space_after = Pt(3)
        rk = pr.add_run(risk_k)
        rk.bold = True
        rk.font.size = Pt(8.5)
        rv = pr.add_run(risk_v)
        rv.font.size = Pt(8.5)

    # Horizontal bar chart: Segment Readiness Index
    hbar = make_horizontal_bar_chart_png(
        [
            ("Financial Services", 92.0),
            ("Life Sciences & Reg", 86.0),
            ("Legal & Advisory", 78.0),
            ("Enterprise SaaS", 74.0),
            ("Public Sector", 61.0),
        ],
        tokens=STRATEGY_CHARCOAL,
        title="FY2027 Pipeline Readiness by Target Vertical (%)",
        value_fmt="{:.0f}%",
        max_val=100.0,
        width=1060,
        height=310,
    )
    doc.add_picture(io.BytesIO(hbar), fit_to_width=True, max_height=Inches(2.05))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_heading("FY2027 Investment Allocation & Gate Milestones", level=2, keep_with_next=True)
    add_styled_table(
        doc,
        headers=("Initiative", "Budget ($M)", "Owner", "Q2 Gate Metric", "Status"),
        rows=[
            ("Air-Gapped XSD & Render Tier", "$4.2M", "VP Eng", "< 500ms p99 compile", "On Track"),
            (
                "Declarative Spec Marketplace",
                "$2.8M",
                "VP Product",
                "45 certified templates",
                "Approved",
            ),
            ("Global SI Partner Program", "$3.1M", "CRO", "18 live GSI partners", "In Progress"),
            ("Total Strategic Spend", "$10.1M", "CFO", "Rule of 40 >= 48%", "Approved"),
        ],
        tokens=STRATEGY_CHARCOAL,
        col_ratios=[2.1, 0.9, 1.0, 1.8, 0.95],
        right_align_cols={1},
        status_col=4,
        font_size_pt=8.5,
        bold_last_row=True,
        compact=True,
    )

    add_callout_box(
        doc,
        "Board Decision Requested",
        "Approve the $10.1M FY2027 strategic envelope and authorize Q1 hiring of 14 distributed "
        "systems engineers; next checkpoint scheduled for April 15, 2027.",
        tokens=STRATEGY_CHARCOAL,
        tone="success",
    )

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
