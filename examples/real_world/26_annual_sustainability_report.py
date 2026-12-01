"""26 — Annual Sustainability / ESG Report (5-6 pages, 3 charts, landscape multi-site ledger)."""

from __future__ import annotations

import io

from _brands import ESG_LEAF
from _common import (
    add_callout_box,
    add_footer_with_page_numbers,
    add_kpi_strip,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    make_bar_chart_png,
    make_dual_line_chart_png,
    make_risk_heatmap_png,
    save_standalone,
)

ensure_repo_on_path()

from power_docx.design import report  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.section import WD_ORIENT  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from power_docx.layout import PageSize  # noqa: E402
from power_docx.shared import Inches  # noqa: E402


def build() -> DocumentObject:
    doc = report(
        title="2026 Annual Sustainability & ESG Impact Report",
        subtitle="Decarbonization Progress, Renewable Operations & GRI / TCFD Disclosures",
        author="Office of Chief Sustainability Officer",
        date="November 30, 2026",
        organization="Verdant Global Logistics",
        executive_summary=(
            "In FY2026, Verdant Global Logistics cut Scope 1 and Scope 2 market-based GHG "
            "emissions by 41.2% against our 2021 SBTi baseline while expanding global freight "
            "volume by 19%. Renewable electricity reached 86.4% across 20 fulfillment hubs, "
            "and 100% of Tier-1 logistics suppliers adopted verified emissions reporting."
        ),
        sections=[
            (
                "1. Chief Executive & CSO Letter",
                [
                    "Climate resilience and operational excellence are inseparable. Over the "
                    "past twelve months we electrified 620 last-mile delivery vans, signed two "
                    "12-year solar power purchase agreements in Texas and Bavaria, and cut "
                    "corrugated packaging waste per shipment by 28%.",
                    "This report follows GRI Universal Standards 2021, SASB Air Freight & "
                    "Logistics metrics, and TCFD climate-risk governance disclosures, with "
                    "limited external assurance over Scope 1–3 inventories.",
                ],
            )
        ],
        tokens=ESG_LEAF,
        page_size=PageSize.LETTER,
        cover_page=True,
        running_header="Verdant Global Logistics — 2026 Sustainability & ESG Report",
        running_footer="GRI / TCFD Aligned Disclosures — Externally Assured",
    )

    add_footer_with_page_numbers(
        doc.sections[0],
        "Verdant Global Logistics — 2026 ESG Impact Report",
        tokens=ESG_LEAF,
    )

    doc.add_heading("2. Headline Environmental & Social Scorecard", level=1, keep_with_next=True)
    add_kpi_strip(
        doc,
        [
            ("Scope 1+2 Reduction", "-41.2%", "vs. 2021 Baseline"),
            ("Renewable Power", "86.4%", "+14.2 pp YoY"),
            ("EV Fleet Share", "38.5%", "620 EVs Active"),
            ("Safety TRIR", "0.74", "-22% Industry Avg"),
        ],
        tokens=ESG_LEAF,
    )

    doc.add_paragraph(
        '"Our 2030 Net-Zero Scope 1+2 commitment is backed by contracted PPAs, electrified '
        "fleet telemetry, and facility-level carbon budgets reviewed monthly alongside EBITDA."
        '" — Dr. Astrid Lindner, Chief Sustainability Officer',
        style="Quote",
    )

    # Chart 1: Bar Chart of Total Emissions Trajectory
    doc.add_heading("3. Multi-Year GHG Emissions Trajectory (ktCO2e)", level=1, keep_with_next=True)
    em_chart = make_bar_chart_png(
        [
            ("2021", 412.0),
            ("2022", 378.5),
            ("2023", 334.2),
            ("2024", 296.0),
            ("2025", 264.8),
            ("2026", 242.3),
        ],
        tokens=ESG_LEAF,
        title="Combined Scope 1 + Scope 2 Market-Based Emissions (ktCO2e)",
        y_unit="ktCO2e",
        value_fmt="{:.1f}",
    )
    doc.add_picture(io.BytesIO(em_chart), fit_to_width=True, max_height=Inches(2.45))
    cap1 = doc.add_paragraph(
        "Figure 1: Six-year Scope 1 & 2 market-based emissions trajectory (-41.2% cumulative).",
        style="Caption",
    )
    cap1.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Page 3: Renewable Energy Trend + Climate Materiality Heatmap
    doc.add_page_break()
    doc.add_heading(
        "4. Renewable Electricity & Fleet Electrification", level=1, keep_with_next=True
    )
    ren_chart = make_dual_line_chart_png(
        series_a=[32.0, 44.5, 58.0, 69.2, 72.2, 86.4],
        series_b=[4.5, 9.0, 15.8, 22.4, 30.1, 38.5],
        tokens=ESG_LEAF,
        x_labels=["2021", "2022", "2023", "2024", "2025", "2026"],
        label_a="Renewable Electricity (%)",
        label_b="Zero-Emission Fleet (%)",
        title="Clean Energy & Fleet Electrification Progress (%)",
        y_unit="Share (%)",
    )
    doc.add_picture(io.BytesIO(ren_chart), fit_to_width=True, max_height=Inches(2.35))
    cap2 = doc.add_paragraph(
        "Figure 2: Facility renewable electricity share vs. zero-emission delivery fleet share.",
        style="Caption",
    )
    cap2.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_heading(
        "5. TCFD Climate Materiality & Physical Risk Heatmap", level=1, keep_with_next=True
    )
    hm = make_risk_heatmap_png(
        [
            [1, 2, 3, 4],
            [1, 2, 3, 3],
            [0, 1, 2, 3],
            [0, 0, 1, 2],
        ],
        tokens=ESG_LEAF,
        row_labels=["High Likelihood", "Moderate", "Possible", "Remote"],
        col_labels=["Minor", "Moderate", "Major", "Severe"],
        cell_labels=[
            ["Grid Price", "Packaging", "Carbon Tax", "Port Flood"],
            ["Water Use", "EV Supply", "Heat Stress", "Grid Outage"],
            ["Land Use", "Biofuels", "Insurance", "Storm Surge"],
            ["Biodiv.", "Waste Reg", "Cold Chain", "Drought"],
        ],
        title="TCFD Transition & Physical Climate Risk Assessment (2026–2035)",
        width=980,
        height=370,
    )
    doc.add_picture(io.BytesIO(hm), max_width=Inches(6.2), max_height=Inches(2.35))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap3 = doc.add_paragraph(
        "Figure 3: Materiality matrix guiding FY2027–FY2030 resilience capital expenditure.",
        style="Caption",
    )
    cap3.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Section 1: Landscape Multi-Facility Scope 1-3 Inventory Table (20 sites!)
    s1 = doc.add_landscape_section(link_headers_and_footers=False)
    s1.set_page_size(PageSize.LETTER, orientation=WD_ORIENT.LANDSCAPE).set_margins(all=Inches(0.68))
    s1.different_first_page_header_footer = False
    s1.header.paragraphs[
        0
    ].text = "2026 ESG Report — Global Facility GHG Emissions Inventory (Landscape)"
    s1.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_footer_with_page_numbers(
        s1, "Verdant Global Logistics — Assured Facility Carbon Ledger", tokens=ESG_LEAF
    )

    doc.add_heading(
        "6. Global Facility Carbon Inventory (20 Fulfillment Hubs)", level=1, keep_with_next=True
    )
    sites = [
        ("US-DAL-01", "Dallas, TX", "28.4", "4.2", "18.6", "96%", "Exceeded"),
        ("US-PHX-02", "Phoenix, AZ", "24.1", "3.8", "15.2", "94%", "Exceeded"),
        ("US-ORD-03", "Chicago, IL", "31.2", "6.9", "21.0", "82%", "On Track"),
        ("US-EWR-04", "Newark, NJ", "29.8", "7.4", "22.4", "79%", "On Track"),
        ("US-SEA-05", "Seattle, WA", "16.5", "0.9", "12.1", "100%", "Exceeded"),
        ("US-ATL-06", "Atlanta, GA", "22.9", "5.1", "16.8", "84%", "On Track"),
        ("CA-YYZ-07", "Toronto, ON", "18.2", "1.4", "13.0", "98%", "Exceeded"),
        ("MX-MTY-08", "Monterrey, MX", "19.6", "6.2", "14.5", "68%", "Watch"),
        ("UK-LHR-09", "London, UK", "21.4", "2.1", "17.2", "95%", "Exceeded"),
        ("DE-MUC-10", "Munich, DE", "23.0", "1.8", "18.4", "97%", "Exceeded"),
        ("DE-HAM-11", "Hamburg, DE", "25.4", "2.6", "19.8", "92%", "Exceeded"),
        ("NL-RTM-12", "Rotterdam, NL", "27.1", "3.1", "23.5", "91%", "Exceeded"),
        ("FR-CDG-13", "Paris, FR", "19.8", "1.1", "15.6", "99%", "Exceeded"),
        ("ES-MAD-14", "Madrid, ES", "15.2", "1.9", "11.8", "93%", "Exceeded"),
        ("PL-WAW-15", "Warsaw, PL", "17.9", "5.8", "12.9", "64%", "Watch"),
        ("JP-NRT-16", "Tokyo, JP", "20.3", "4.5", "16.1", "78%", "On Track"),
        ("SG-SIN-17", "Singapore", "18.8", "4.1", "15.9", "81%", "On Track"),
        ("KR-ICN-18", "Seoul, KR", "17.4", "4.9", "14.2", "72%", "Watch"),
        ("AU-SYD-19", "Sydney, AU", "14.6", "2.2", "10.8", "90%", "On Track"),
        ("BR-GRU-20", "Sao Paulo, BR", "15.1", "1.7", "11.4", "94%", "Exceeded"),
        ("GLOBAL", "All 20 Hubs (Total / Avg)", "426.7", "70.7", "321.2", "86.4%", "Exceeded"),
    ]
    add_styled_table(
        doc,
        headers=(
            "Site ID",
            "Hub Location",
            "Scope 1 (kt)",
            "Scope 2 (kt)",
            "Scope 3 Cat4 (kt)",
            "Renewable %",
            "SBTi Target",
        ),
        rows=sites,
        tokens=ESG_LEAF,
        width=s1.content_width,
        col_ratios=[1.0, 1.5, 1.0, 1.0, 1.2, 1.0, 1.0],
        right_align_cols={2, 3, 4, 5},
        status_col=6,
        font_size_pt=8.2,
        bold_last_row=True,
        compact=True,
    )

    add_callout_box(
        doc,
        "Independent Limited Assurance Statement",
        "Deloitte Sustainability Assurance performed ISAE 3000 (Revised) limited assurance over "
        "FY2026 Scope 1, Scope 2, and Category 4 Scope 3 inventories with zero material "
        "restatements. Full assurance certificate available at esg.verdant-logistics.example.",
        tokens=ESG_LEAF,
        tone="success",
    )

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
