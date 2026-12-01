"""28 — M&A Due Diligence IC Memo (Letter Portrait -> Tabloid 11x17 Landscape DCF -> Portrait)."""

from __future__ import annotations

import io

from _brands import LEGAL_EMERALD
from _common import (
    add_callout_box,
    add_footer_with_page_numbers,
    add_kpi_strip,
    add_signature_block,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    make_bar_chart_png,
    save_standalone,
)

ensure_repo_on_path()

from power_docx import Document, PageSize  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.section import WD_ORIENT  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from power_docx.shared import Inches  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "Project Cascade — Investment Committee Due Diligence Report"
    doc.core_properties.author = "Corporate Development & M&A Advisory"

    # Section 0: Letter Portrait — Executive Thesis & Valuation Summary
    s0 = doc.sections[0]
    s0.set_page_size(PageSize.LETTER).set_margins(all=Inches(0.85))
    LEGAL_EMERALD.apply_to(doc)
    s0.different_first_page_header_footer = True
    s0.header.paragraphs[0].text = "PROJECT CASCADE — CONFIDENTIAL IC DUE DILIGENCE MEMORANDUM"
    s0.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_footer_with_page_numbers(
        s0, "STRICTLY CONFIDENTIAL — Investment Committee Eyes Only", tokens=LEGAL_EMERALD
    )

    doc.add_heading("PROJECT CASCADE: M&A DUE DILIGENCE REPORT", level=0)
    doc.add_paragraph(
        "Proposed Acquisition of Veridian RegTech Holdings AG  |  EV: $310.0M  |  Nov 30, 2026",
        style="Subtitle",
    )

    add_kpi_strip(
        doc,
        [
            ("Enterprise Value", "$310.0M", "6.4x FY27E ARR"),
            ("FY26E Target ARR", "$41.2M", "+34% YoY"),
            ("Run-Rate Synergies", "$18.5M", "Achieved Yr 2"),
            ("Projected IRR / MOIC", "26.4% / 3.1x", "5-Year Base Case"),
        ],
        tokens=LEGAL_EMERALD,
    )

    add_callout_box(
        doc,
        "Investment Committee Recommendation — PROCEED WITH BINDING OFFER",
        "Recommend authorizing a binding cash-and-stock offer of $310.0M ($248M cash, $62M "
        "rollover equity), contingent on $18M special indemnity escrow covering two German "
        "open-source license remediation items identified during technical diligence.",
        tokens=LEGAL_EMERALD,
        tone="success",
    )

    doc.add_heading("1. Strategic Rationale & Deal Overview", level=1, keep_with_next=True)
    p_rat = doc.add_paragraph(
        "Veridian RegTech Holdings AG (Zurich) provides automated regulatory filing and "
        "clinical/financial document verification software to 145 European banks and insurers. "
        "Combining Veridian's ",
        style="Body",
    )
    r_eu = p_rat.add_run("DACH & UK institutional client base (129% NRR)")
    r_eu.bold = True
    p_rat.add_run(
        " with our US enterprise document cloud immediately unlocks $64M of cross-sell "
        "white space and accelerates European regulatory compliance by 24 months."
    )
    doc.add_comment(
        r_eu,
        text="QoE audit by KPMG confirmed 129.2% net dollar retention with zero top-10 churn.",
        author="Deal Lead",
        initials="DL",
    )

    syn_chart = make_bar_chart_png(
        [
            ("Yr 1\nCost Syn", 4.8),
            ("Yr 1\nRev Syn", 3.2),
            ("Yr 2\nCost Syn", 8.9),
            ("Yr 2\nRev Syn", 9.6),
            ("Yr 3\nCost Syn", 10.2),
            ("Yr 3\nRev Syn", 16.4),
        ],
        tokens=LEGAL_EMERALD,
        title="Projected Annual Cost & Cross-Sell Revenue Synergies ($M)",
        y_unit="USD ($M)",
        value_fmt="${:.1f}M",
        width=1060,
        height=380,
    )
    doc.add_picture(io.BytesIO(syn_chart), fit_to_width=True, max_height=Inches(2.35))
    cap = doc.add_paragraph(
        "Figure 1: Phased annual run-rate EBITDA synergy realization ($M) over Years 1–3.",
        style="Caption",
    )
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Section 1: TABLOID (11in x 17in) LANDSCAPE — Wide 10-Column 5-Year DCF & Synergy Model!
    s1 = doc.add_landscape_section(link_headers_and_footers=False)
    s1.set_page_size(PageSize.TABLOID, orientation=WD_ORIENT.LANDSCAPE).set_margins(
        all=Inches(0.75)
    )
    s1.different_first_page_header_footer = False
    s1.header.paragraphs[
        0
    ].text = 'PROJECT CASCADE — 5-YEAR DCF & SYNERGY FINANCIAL MODEL (11"×17" TABLOID LANDSCAPE)'
    s1.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_footer_with_page_numbers(
        s1, "Project Cascade — Tabloid Financial Schedule ($ Millions)", tokens=LEGAL_EMERALD
    )

    doc.add_heading(
        '2. Five-Year Integrated DCF & Synergy Model (Tabloid 11" × 17" Spread)',
        level=1,
        keep_with_next=True,
    )
    add_styled_table(
        doc,
        headers=(
            "Financial Line Item ($M)",
            "FY24A",
            "FY25A",
            "FY26E",
            "FY27P",
            "FY28P",
            "FY29P",
            "FY30P",
            "FY31P",
            "CAGR (26-31)",
        ),
        rows=[
            (
                "Standalone Subscription ARR",
                "$23.8",
                "$30.7",
                "$41.2",
                "$53.6",
                "$68.6",
                "$86.4",
                "$107.1",
                "$130.7",
                "+26.0%",
            ),
            (
                "Cross-Sell Revenue Synergies",
                "$0.0",
                "$0.0",
                "$0.0",
                "$3.2",
                "$9.6",
                "$16.4",
                "$23.8",
                "$31.5",
                "n/a",
            ),
            (
                "Pro-Forma Total Revenue",
                "$22.4",
                "$29.1",
                "$38.9",
                "$53.8",
                "$74.1",
                "$98.0",
                "$125.6",
                "$156.2",
                "+32.1%",
            ),
            (
                "Pro-Forma Gross Profit",
                "$17.5",
                "$23.1",
                "$31.4",
                "$44.2",
                "$61.9",
                "$83.1",
                "$107.4",
                "$134.3",
                "+33.7%",
            ),
            (
                "Gross Margin (%)",
                "78.1%",
                "79.4%",
                "80.7%",
                "82.2%",
                "83.5%",
                "84.8%",
                "85.5%",
                "86.0%",
                "+530 bps",
            ),
            (
                "Standalone Operating Expenses",
                "($16.4)",
                "($20.2)",
                "($25.6)",
                "($32.1)",
                "($40.4)",
                "($49.8)",
                "($60.2)",
                "($71.4)",
                "+22.8%",
            ),
            (
                "Realized Cost Synergies",
                "$0.0",
                "$0.0",
                "$0.0",
                "$4.8",
                "$8.9",
                "$10.2",
                "$11.1",
                "$11.8",
                "n/a",
            ),
            (
                "Pro-Forma Adjusted EBITDA",
                "$1.1",
                "$2.9",
                "$5.8",
                "$16.9",
                "$30.4",
                "$43.5",
                "$58.3",
                "$74.7",
                "+66.8%",
            ),
            (
                "Adjusted EBITDA Margin (%)",
                "4.9%",
                "10.0%",
                "14.9%",
                "31.4%",
                "41.0%",
                "44.4%",
                "46.4%",
                "47.8%",
                "+3,290 bps",
            ),
            (
                "Less: Cash Taxes & CapEx / NWC",
                "($0.6)",
                "($1.1)",
                "($1.9)",
                "($4.6)",
                "($7.8)",
                "($10.9)",
                "($14.4)",
                "($18.1)",
                "+56.9%",
            ),
            (
                "Unlevered Free Cash Flow (UFCF)",
                "$0.5",
                "$1.8",
                "$3.9",
                "$12.3",
                "$22.6",
                "$32.6",
                "$43.9",
                "$56.6",
                "+70.7%",
            ),
        ],
        tokens=LEGAL_EMERALD,
        width=s1.content_width,
        col_ratios=[2.8, 0.9, 0.9, 0.9, 0.95, 0.95, 0.95, 0.95, 0.95, 1.15],
        right_align_cols={1, 2, 3, 4, 5, 6, 7, 8, 9},
        font_size_pt=9.0,
        bold_last_row=True,
    )

    doc.add_heading(
        "Valuation Sensitivity Matrix — Implied Enterprise Value ($M) by WACC & Terminal Multiple",
        level=2,
        keep_with_next=True,
    )
    add_styled_table(
        doc,
        headers=(
            "WACC \\ Exit EBITDA Multiple",
            "11.0x",
            "12.0x",
            "13.0x (Base)",
            "14.0x",
            "15.0x",
            "Implied FY27 ARR Multiple",
        ),
        rows=[
            (
                "9.5% Discount Rate",
                "$328.4M",
                "$352.1M",
                "$375.8M",
                "$399.5M",
                "$423.2M",
                "7.0x (at 13.0x)",
            ),
            (
                "10.5% Discount Rate (Base)",
                "$306.2M",
                "$328.5M",
                "$350.8M",
                "$373.1M",
                "$395.4M",
                "6.5x (at 13.0x)",
            ),
            (
                "11.5% Discount Rate",
                "$285.9M",
                "$306.8M",
                "$327.7M",
                "$348.6M",
                "$369.5M",
                "6.1x (at 13.0x)",
            ),
            (
                "12.5% Discount Rate",
                "$267.1M",
                "$286.6M",
                "$306.1M",
                "$325.6M",
                "$345.1M",
                "5.7x (at 13.0x)",
            ),
        ],
        tokens=LEGAL_EMERALD,
        width=s1.content_width,
        col_ratios=[2.4, 1.1, 1.1, 1.25, 1.1, 1.1, 1.75],
        right_align_cols={1, 2, 3, 4, 5, 6},
        font_size_pt=9.0,
    )

    # Section 2: Return to Letter Portrait — Diligence Workstreams, Comments & IC Sign-Off
    s2 = doc.add_portrait_section(link_headers_and_footers=False)
    s2.set_page_size(PageSize.LETTER).set_margins(all=Inches(0.85))
    s2.different_first_page_header_footer = False
    s2.header.paragraphs[0].text = "PROJECT CASCADE — DILIGENCE FINDINGS & CLOSING CONDITIONS"
    s2.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_footer_with_page_numbers(
        s2, "STRICTLY CONFIDENTIAL — Legal, Tech & Financial Diligence", tokens=LEGAL_EMERALD
    )

    doc.add_heading("3. Cross-Functional Diligence Findings Register", level=1, keep_with_next=True)
    add_styled_table(
        doc,
        headers=("Workstream", "Lead Advisor", "Key Finding Summary", "Risk", "Closing Remedy"),
        rows=[
            (
                "Quality of Earnings",
                "KPMG Zurich",
                "ARR verified; $1.1M non-recurring services normalized",
                "Low",
                "Reflected in peg",
            ),
            (
                "IP & Open Source",
                "Black Duck / Linklaters",
                "2 AGPL PDF dependencies in legacy print microservice",
                "High",
                "Replace pre-close + $18M escrow",
            ),
            (
                "Privacy / GDPR",
                "Linklaters EMEA",
                "Full EU SCCs & Swiss FADP records current",
                "Low",
                "Standard R&W",
            ),
            (
                "Cloud Architecture",
                "Internal Staff Eng",
                "Multi-tenant Postgres clean; zero critical CVEs",
                "Low",
                "100-day SSO unify",
            ),
            (
                "Key Personnel",
                "Mercer Advisory",
                "3 founders hold 42% equity; strong cultural fit",
                "Medium",
                "3-yr retention + earnout",
            ),
        ],
        tokens=LEGAL_EMERALD,
        col_ratios=[1.2, 1.15, 2.0, 0.7, 1.45],
        status_col=3,
        font_size_pt=8.5,
    )

    doc.add_heading("4. Key Legal & Technical Negotiation Points", level=1, keep_with_next=True)
    p_ip = doc.add_paragraph(
        "4.1 Open-Source Remediation. Target has committed to replace both ", style="Body"
    )
    r_agpl = p_ip.add_run("AGPL-3.0 rendering wrappers with clean Apache/MIT libraries")
    r_agpl.bold = True
    p_ip.add_run(" prior to closing, verified by a fresh Black Duck scan.")
    doc.add_comment(
        r_agpl,
        text=(
            "Engineering verified replacement takes ~3 sprint weeks using our LibreOffice pool."
        ),
        author="CTO Diligence",
        initials="CT",
    )

    p_tax = doc.add_paragraph(
        "4.2 Tax Structuring. Share purchase election in Switzerland preserves ", style="Body"
    )
    r_nol = p_tax.add_run("CHF 14.2M of cantonal net operating loss carryforwards")
    r_nol.bold = True
    p_tax.add_run(" through FY2030, adding $2.9M NPV to the base DCF.")
    doc.add_comment(
        r_nol,
        text="Confirm binding Zurich cantonal tax ruling prior to signing SPA.",
        author="VP Tax",
        initials="TX",
    )

    p_ant = doc.add_paragraph(
        "4.3 Regulatory Clearances. Combined market share remains below ", style="Body"
    )
    r_hsr = p_ant.add_run("German Bundeskartellamt and UK CMA phase-1 thresholds")
    r_hsr.bold = True
    p_ant.add_run("; target closing is Q1 2027 (60 days post-signing).")
    doc.add_comment(
        r_hsr,
        text="Antitrust counsel confirmed no HSR filing required due to target US revenue < $10M.",
        author="Antitrust Counsel",
        initials="AC",
    )

    doc.add_heading("5. Investment Committee Authorization", level=1, keep_with_next=True)
    add_signature_block(
        doc,
        [
            ("Chief Executive Officer", "Investment Committee Chair"),
            ("Chief Financial Officer", "Valuation & Financing Approval"),
            ("General Counsel", "SPA & Escrow Clearance"),
        ],
        tokens=LEGAL_EMERALD,
    )

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
