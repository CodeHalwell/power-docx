"""18 — Marketing Customer Case Study (2-page editorial story, KPIs, before/after chart, quotes)."""

from __future__ import annotations

import io

from _brands import EDITORIAL_PLUM
from _common import (
    add_callout_box,
    add_divider,
    add_footer_with_page_numbers,
    add_kpi_strip,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    make_bar_chart_png,
    pick_rgb,
    save_standalone,
)

ensure_repo_on_path()

from power_docx import Document, PageSize  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from power_docx.shared import Inches, Pt, RGBColor  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = (
        "Customer Case Study — How Northbridge Capital Cut Close Time by 74%"
    )
    doc.core_properties.author = "Customer Marketing"

    sec = doc.sections[0]
    sec.set_page_size(PageSize.LETTER).set_margins(all=Inches(0.8))
    EDITORIAL_PLUM.apply_to(doc)
    sec.different_first_page_header_footer = True
    sec.header.paragraphs[0].text = "Customer Case Study — Northbridge Capital Management"
    sec.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_footer_with_page_numbers(
        sec, "Customer Story — Northbridge Capital Management", tokens=EDITORIAL_PLUM
    )

    accent = pick_rgb(EDITORIAL_PLUM, "accent", fallback=RGBColor(0xB4, 0x53, 0x09))
    p_tag = doc.add_paragraph()
    p_tag.paragraph_format.space_after = Pt(2)
    rt = p_tag.add_run("CUSTOMER CASE STUDY  •  FINANCIAL SERVICES  •  LONDON & NEW YORK")
    rt.bold = True
    rt.font.size = Pt(9)
    rt.font.color.rgb = accent

    doc.add_heading(
        "How Northbridge Capital Automated 1,800 LP Quarterly Letters "
        "and Cut Reporting Close Time by 74%",
        level=0,
    )
    doc.add_paragraph(
        "Replacing manual copy-paste Word assembly with page-aware DesignTokens, "
        "declarative YAML specs, and automated visual review bundles",
        style="Subtitle",
    )
    add_divider(doc, tokens=EDITORIAL_PLUM, thickness_pt=1.5, space_before=Pt(2), space_after=Pt(8))

    add_kpi_strip(
        doc,
        [
            ("Close Cycle Time", "1.5 Days", "Down from 5.8d"),
            ("Formatting Escalations", "0", "Down from 37/qtr"),
            ("LP Packs Automated", "1,840 / qtr", "100% XSD Valid"),
            ("Annualized Savings", "$520K", "4.1 FTE Reclaimed"),
        ],
        tokens=EDITORIAL_PLUM,
    )

    doc.add_heading("The Challenge", level=1, keep_with_next=True)
    doc.add_paragraph(
        "Northbridge Capital Management oversees $24B across nine private credit and "
        "infrastructure funds. Every quarter, investor relations analysts compiled 1,840 "
        "bespoke Limited Partner (LP) letters mixing portfolio commentary, multi-page "
        "capital account tables, and landscape attribution charts. Legacy macro templates "
        "routinely broke column widths, orphaned section headers, and triggered Microsoft "
        "Word recovery warnings hours before LP distribution deadlines.",
        style="Body",
    )

    doc.add_paragraph(
        '"Our senior analysts were spending the first week of every quarter nudging table '
        "borders and fixing broken headers by hand instead of advising institutional "
        'investors." — Claire Thornton, Managing Director of Investor Relations',
        style="Quote",
    )

    doc.add_heading("The Solution", level=1, keep_with_next=True)
    doc.add_paragraph(
        "Northbridge's Platform Engineering team codified their brand identity once using "
        "DesignTokens—synchronizing Georgia headings, Calibri tables, and heritage plum "
        "palette accents directly into word/theme/theme1.xml. Fund accounting feeds now "
        "hydrate declarative YAML specifications validated with offline ECMA-376 XSD checks "
        "and rendered into visual contact sheets for compliance sign-off.",
        style="Body",
    )

    chart = make_bar_chart_png(
        [
            ("Q1 25\nManual", 5.8),
            ("Q2 25\nManual", 5.5),
            ("Q3 25\nPilot", 3.4),
            ("Q4 25\nWave 1", 2.3),
            ("Q1 26\nFull Auto", 1.8),
            ("Q2 26\nVisual QA", 1.5),
        ],
        tokens=EDITORIAL_PLUM,
        title="Quarterly LP Letter Production Turnaround (Business Days)",
        y_unit="Business Days",
        value_fmt="{:.1f}d",
        width=1040,
        height=390,
    )
    doc.add_picture(io.BytesIO(chart), fit_to_width=True, max_height=Inches(2.35))
    cap = doc.add_paragraph(
        "Figure 1: Turnaround reduction from 5.8 business days to 1.5 days following automation.",
        style="Caption",
    )
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_heading("Measurable Business Outcomes", level=1, keep_with_next=True)
    add_styled_table(
        doc,
        headers=("Operational Metric", "Before Automation", "After Automation", "Impact"),
        rows=[
            ("LP Packet Production Cycle", "5.8 business days", "1.5 business days", "-74% faster"),
            (
                "Word Repair / XML Warnings",
                "11–18 per quarter",
                "0 (3 consecutive qtrs)",
                "100% eliminated",
            ),
            (
                "Compliance Visual Sign-Off",
                "Manual PDF spot-check",
                "Automated contact sheets",
                "100% page coverage",
            ),
            (
                "New Fund Template Launch",
                "3 weeks agency design",
                "4 hours token override",
                "10x faster GTM",
            ),
        ],
        tokens=EDITORIAL_PLUM,
        col_ratios=[2.0, 1.5, 1.65, 1.3],
    )

    doc.add_paragraph(
        '"Visual contact sheets transformed compliance review. Our Chief Compliance Officer '
        "now scans every landscape table and disclaimer across all nine funds in fifteen "
        'minutes with total confidence." — Ravi Deshmukh, Head of Investment Technology',
        style="Quote",
    )

    add_callout_box(
        doc,
        "Explore the Architecture",
        "Read the technical blueprint and download Northbridge's sanitized YAML starter "
        "specification at atlas-docengine.example/stories/northbridge-capital.",
        tokens=EDITORIAL_PLUM,
        accent_key="accent",
    )

    p_cta = doc.add_paragraph("Want similar results for your reporting team? Visit ", style="Body")
    p_cta.add_hyperlink(
        "https://atlas-docengine.example/demo",
        "atlas-docengine.example/demo",
        bold=True,
    )
    p_cta.add_run(" to schedule a 30-minute benchmark on your own Word templates.")

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
