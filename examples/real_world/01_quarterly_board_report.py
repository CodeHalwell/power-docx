"""01 — Quarterly Board Report (report recipe, KPI cards, labeled chart, landscape appendix)."""

from __future__ import annotations

import io

from _brands import BOARD_NAVY
from _common import (
    add_callout_box,
    add_footer_with_page_numbers,
    add_kpi_strip,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    make_bar_chart_png,
    save_standalone,
)

ensure_repo_on_path()

from power_docx.design import add_divider, report  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.dml import MSO_THEME_COLOR  # noqa: E402
from power_docx.enum.section import WD_ORIENT  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from power_docx.layout import PageSize  # noqa: E402
from power_docx.shared import Inches, Pt  # noqa: E402


def build() -> DocumentObject:
    doc = report(
        title="Q4 2026 Board of Directors Report",
        subtitle="Financial Performance, Operating Margin, and FY2027 Guidance",
        author="Office of the CFO",
        date="November 30, 2026",
        organization="Helios Industrial Technologies",
        executive_summary=(
            "Fourth-quarter revenue reached $184.6M (+22.4% YoY) with non-GAAP operating "
            "margin expanding 310 bps to 24.8%. Enterprise net dollar retention climbed to "
            "126%, supported by multi-year cloud telemetry renewals across North America "
            "and EMEA."
        ),
        sections=[
            (
                "1. Commercial Momentum",
                [
                    "Closed 41 new Fortune 1000 logos in Q4, lifting total annual recurring "
                    "revenue above $712M with an average contract duration of 38 months.",
                    "Partner-sourced pipeline contributed 34% of net-new bookings, up from "
                    "25% in Q4 2025, while sales efficiency (Magic Number) improved to 1.18.",
                ],
            ),
        ],
        tokens=BOARD_NAVY,
        page_size=PageSize.LETTER,
        cover_page=True,
        running_header="Helios Industrial Technologies — Q4 2026 Board Packet",
        running_footer="Confidential — Board of Directors Distribution Only",
    )

    # Upgrade Section 0 running footer with live PAGE / NUMPAGES fields
    add_footer_with_page_numbers(
        doc.sections[0],
        "Helios Industrial Technologies — Confidential Board Distribution",
        tokens=BOARD_NAVY,
    )

    # Verify theme1.xml synced cleanly with BOARD_NAVY
    assert doc.theme is not None
    assert doc.theme.colors[MSO_THEME_COLOR.ACCENT_1] == BOARD_NAVY.palette["primary"]

    # KPI card strip fitted to the text column
    doc.add_heading("2. Headline Operating Metrics", level=1, keep_with_next=True)
    add_kpi_strip(
        doc,
        [
            ("Q4 Revenue", "$184.6M", "+22.4% YoY"),
            ("Ending ARR", "$712.0M", "+24.1% YoY"),
            ("Operating Margin", "24.8%", "+310 bps"),
            ("Net Retention", "126%", "+4 pp QoQ"),
        ],
        tokens=BOARD_NAVY,
    )

    add_callout_box(
        doc,
        "FY2027 Guidance Note",
        "Management projects FY2027 revenue of $820M–$845M (19%–23% YoY) with free "
        "cash flow conversion exceeding 26% of revenue and Rule-of-40 performance of 47%.",
        tokens=BOARD_NAVY,
        accent_key="accent",
    )

    # Embedded TrueType-labeled bar chart scaled cleanly to the text column
    doc.add_heading("3. Quarterly Revenue Progression ($M)", level=1, keep_with_next=True)
    chart_png = make_bar_chart_png(
        [
            ("Q1 25", 136.0),
            ("Q2 25", 142.5),
            ("Q3 25", 146.8),
            ("Q4 25", 150.8),
            ("Q1 26", 158.4),
            ("Q2 26", 166.9),
            ("Q3 26", 174.2),
            ("Q4 26", 184.6),
        ],
        tokens=BOARD_NAVY,
        title="Eight-Quarter GAAP Revenue Trajectory",
        y_unit="USD ($M)",
        value_fmt="${:.1f}",
    )
    doc.add_picture(io.BytesIO(chart_png), fit_to_width=True, max_height=Inches(2.65))
    cap = doc.add_paragraph(
        "Figure 1: Eight-quarter GAAP revenue trajectory ($M); Q4 2026 highlighted in emerald.",
        style="Caption",
    )
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Unlinked A4 Landscape Financial Appendix for wide multi-column tables
    appendix = doc.add_landscape_section(link_headers_and_footers=False)
    appendix.set_page_size(PageSize.A4, orientation=WD_ORIENT.LANDSCAPE).set_margins(
        all=Inches(0.75)
    )
    appendix.different_first_page_header_footer = False
    appendix.header.paragraphs[
        0
    ].text = "Appendix A — Segment & Regional P&L Breakdown (A4 Landscape)"
    appendix.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_footer_with_page_numbers(
        appendix,
        "Helios Industrial Technologies — Unaudited Segment Data",
        tokens=BOARD_NAVY,
    )

    doc.add_heading("Appendix A: Business Segment Performance", level=1, keep_with_next=True)
    note = doc.add_paragraph("All segment figures reconciled to ", style="Body")
    r_audit = note.add_run("preliminary FY2026 audit workpapers")
    r_audit.bold = True
    note.add_run(" as of November 28, 2026. Investor materials are archived in the ")
    note.add_hyperlink("https://ir.helios-tech.example/q4-2026", "Board Data Room", bold=True)
    note.add_run(".")
    doc.add_comment(
        r_audit,
        text="External auditors completed revenue cut-off testing on Nov 29 with zero adjustments.",
        author="Audit Committee",
        initials="AC",
    )

    add_styled_table(
        doc,
        headers=(
            "Segment",
            "Q4 2025 ($M)",
            "Q4 2026 ($M)",
            "YoY Growth",
            "Gross Margin",
            "Op Margin",
            "Plan Status",
        ),
        rows=[
            ("Cloud Telemetry", "$68.4", "$87.2", "+27.5%", "81.4%", "29.2%", "Exceeded"),
            ("Grid Automation", "$49.1", "$57.8", "+17.7%", "69.8%", "22.6%", "On Track"),
            ("Predictive Fleet", "$21.6", "$26.9", "+24.5%", "76.2%", "21.4%", "Exceeded"),
            ("Advisory & Services", "$11.7", "$12.7", "+8.5%", "44.5%", "11.0%", "At Risk"),
            ("Consolidated Total", "$150.8", "$184.6", "+22.4%", "74.3%", "24.8%", "Exceeded"),
        ],
        tokens=BOARD_NAVY,
        width=appendix.content_width,
        col_ratios=[2.0, 1.1, 1.1, 1.0, 1.1, 1.0, 1.1],
        right_align_cols={1, 2, 3, 4, 5},
        status_col=6,
        bold_last_row=True,
    )

    doc.add_heading("Regional Revenue Mix & Cash Flow Bridge", level=2, keep_with_next=True)
    add_styled_table(
        doc,
        headers=(
            "Geography",
            "Q4 Revenue ($M)",
            "% of Total",
            "YoY Constant Currency",
            "Enterprise Logos",
            "Net Retention",
            "Outlook",
        ),
        rows=[
            ("North America", "$112.4", "60.9%", "+23.1%", "264", "128%", "Exceeded"),
            ("EMEA", "$48.9", "26.5%", "+21.4%", "118", "124%", "On Track"),
            ("APAC & Japan", "$17.6", "9.5%", "+26.8%", "43", "122%", "Exceeded"),
            ("Latin America", "$5.7", "3.1%", "+12.0%", "19", "114%", "Watch"),
            ("Global Consolidated", "$184.6", "100.0%", "+22.6%", "444", "126%", "Exceeded"),
        ],
        tokens=BOARD_NAVY,
        width=appendix.content_width,
        col_ratios=[1.8, 1.2, 0.95, 1.4, 1.1, 1.0, 1.0],
        right_align_cols={1, 2, 3, 4, 5},
        status_col=6,
        bold_last_row=True,
    )

    add_divider(doc, tokens=BOARD_NAVY, space_before=Pt(6), space_after=Pt(6))
    add_callout_box(
        doc,
        "Capital Allocation & Balance Sheet",
        "Ending cash and marketable securities stood at $418.2M with zero funded debt. "
        "Management recommends authorizing a $60M opportunistic share repurchase tranche "
        "and increasing R&D investment in edge telemetry firmware by $14M in FY2027.",
        tokens=BOARD_NAVY,
    )

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
