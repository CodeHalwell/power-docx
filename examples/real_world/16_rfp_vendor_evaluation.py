"""16 — RFP Vendor Evaluation (Portrait narrative + Landscape scoring matrix + pros/cons)."""

from __future__ import annotations

import io

from _brands import SAAS_VIOLET
from _common import (
    add_callout_box,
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
from power_docx.enum.section import WD_ORIENT  # noqa: E402
from power_docx.enum.table import WD_TABLE_ALIGNMENT  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from power_docx.shared import Inches, Pt, RGBColor  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "RFP-2026-089 — Enterprise Document Automation Vendor Evaluation"
    doc.core_properties.author = "Enterprise Architecture & Procurement Committee"

    s0 = doc.sections[0]
    s0.set_page_size(PageSize.LETTER).set_margins(all=Inches(0.85))
    SAAS_VIOLET.apply_to(doc)
    s0.different_first_page_header_footer = True
    s0.header.paragraphs[0].text = "RFP-2026-089 — Vendor Evaluation & Award Recommendation"
    s0.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_footer_with_page_numbers(
        s0, "Procurement Committee — Confidential RFP Evaluation", tokens=SAAS_VIOLET
    )

    doc.add_heading("RFP-2026-089: Vendor Evaluation Report", level=0)
    doc.add_paragraph(
        "Enterprise Regulated Document Compilation & Visual QA Platform — Final Selection",
        style="Subtitle",
    )

    add_kpi_strip(
        doc,
        [
            ("Vendors Evaluated", "4 Finalists", "From 11 RFIs"),
            ("Top Weighted Score", "92.4 / 100", "Vendor A (Atlas)"),
            ("3-Year TCO Savings", "$680K", "vs. Legacy SaaS"),
            ("Security Clearance", "SOC 2 + ISO", "Air-Gap Ready"),
        ],
        tokens=SAAS_VIOLET,
    )

    add_callout_box(
        doc,
        "Committee Recommendation",
        "Award the 3-year Enterprise Master Agreement to Vendor A (Atlas DocEngine). Atlas "
        "scored highest across OOXML schema fidelity (98%), air-gapped deployment readiness "
        "(96%), and 3-year total cost of ownership ($410K vs. $1.09M for Vendor B).",
        tokens=SAAS_VIOLET,
        tone="success",
    )

    doc.add_heading("1. Evaluation Scope & Weighted Score Summary", level=1, keep_with_next=True)
    doc.add_paragraph(
        "Between September and November 2026, a cross-functional panel across Engineering, "
        "InfoSec, Legal, and Finance evaluated four shortlisted vendors using a 20-document "
        "blind benchmark covering multi-section legal contracts, 60-row financial ledgers, "
        "and multilingual CJK compliance packs.",
        style="Body",
    )

    score_chart = make_horizontal_bar_chart_png(
        [
            ("Vendor A: Atlas DocEngine", 92.4),
            ("Vendor B: CloudDoc Pro", 78.6),
            ("Vendor C: LegacyXML Suite", 66.2),
            ("Vendor D: OpenOffice API", 58.9),
        ],
        tokens=SAAS_VIOLET,
        title="Composite Weighted RFP Score (Max 100 Points)",
        value_fmt="{:.1f}",
        max_val=100.0,
        width=1040,
        height=310,
    )
    doc.add_picture(io.BytesIO(score_chart), fit_to_width=True, max_height=Inches(2.3))
    cap = doc.add_paragraph(
        "Figure 1: Weighted evaluation scores across 9 technical, security, and commercial axes.",
        style="Caption",
    )
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Section 1: Landscape Detailed Weighted Scoring Matrix + 3-Year TCO
    s1 = doc.add_landscape_section(link_headers_and_footers=False)
    s1.set_page_size(PageSize.LETTER, orientation=WD_ORIENT.LANDSCAPE).set_margins(all=Inches(0.7))
    s1.different_first_page_header_footer = False
    s1.header.paragraphs[0].text = "RFP-2026-089 — Detailed Weighted Scoring Matrix (Landscape)"
    s1.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_footer_with_page_numbers(
        s1, "Procurement Committee — Scoring Matrix & 3-Year TCO", tokens=SAAS_VIOLET
    )

    doc.add_heading(
        "2. Detailed Weighted Criteria Matrix (100-Point Scale)", level=1, keep_with_next=True
    )
    add_styled_table(
        doc,
        headers=(
            "Evaluation Criterion",
            "Weight",
            "Vendor A (Atlas)",
            "Vendor B (CloudDoc)",
            "Vendor C (LegacyXML)",
            "Vendor D (OO API)",
            "Leader",
        ),
        rows=[
            ("ISO/IEC 29500 XSD Fidelity", "20%", "98", "76", "68", "54", "Recommended"),
            ("Page Geometry & Table Pagination", "15%", "95", "82", "64", "60", "Recommended"),
            ("Air-Gapped & InfoSec Posture", "15%", "96", "70", "80", "62", "Recommended"),
            ("Declarative Spec & Agent Ergonomics", "12%", "94", "84", "42", "55", "Recommended"),
            ("Visual Review / Render Pipeline", "10%", "90", "88", "58", "72", "Recommended"),
            ("CJK & Unicode Typography", "8%", "92", "85", "74", "70", "Recommended"),
            ("3-Year Total Cost of Ownership", "10%", "91", "62", "72", "85", "Recommended"),
            ("Vendor Support SLA & Roadmap", "5%", "86", "90", "65", "40", "On Track"),
            ("Migration Tooling & Effort", "5%", "82", "80", "70", "45", "On Track"),
            ("Weighted Composite Score", "100%", "92.4", "78.6", "66.2", "58.9", "Recommended"),
        ],
        tokens=SAAS_VIOLET,
        width=s1.content_width,
        col_ratios=[2.4, 0.7, 1.15, 1.25, 1.25, 1.15, 1.1],
        right_align_cols={1, 2, 3, 4, 5},
        status_col=6,
        font_size_pt=8.5,
        bold_last_row=True,
        compact=True,
    )

    doc.add_heading("3. Three-Year Total Cost of Ownership (USD)", level=2, keep_with_next=True)
    add_styled_table(
        doc,
        headers=(
            "Cost Category",
            "Vendor A (Atlas)",
            "Vendor B (CloudDoc)",
            "Vendor C (LegacyXML)",
            "Vendor D (OO API)",
        ),
        rows=[
            (
                "Annual License / Enterprise Support (3 yrs)",
                "$240,000",
                "$720,000",
                "$390,000",
                "$120,000",
            ),
            (
                "Cloud Compute & Worker Infrastructure",
                "$65,000",
                "$140,000",
                "$110,000",
                "$185,000",
            ),
            (
                "Implementation, Template Migration & QA",
                "$105,000",
                "$230,000",
                "$310,000",
                "$340,000",
            ),
            ("3-Year All-In TCO", "$410,000", "$1,090,000", "$810,000", "$645,000"),
        ],
        tokens=SAAS_VIOLET,
        width=s1.content_width,
        col_ratios=[2.5, 1.3, 1.3, 1.3, 1.3],
        right_align_cols={1, 2, 3, 4},
        font_size_pt=8.5,
        bold_last_row=True,
        compact=True,
    )

    # Section 2: Return to Portrait — Pros/Cons Cards & Contracting Next Steps
    s2 = doc.add_portrait_section(link_headers_and_footers=False)
    s2.set_page_size(PageSize.LETTER).set_margins(all=Inches(0.85))
    s2.different_first_page_header_footer = False
    s2.header.paragraphs[0].text = "RFP-2026-089 — Qualitative Assessment & Next Steps"
    s2.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_footer_with_page_numbers(
        s2, "Procurement Committee — Qualitative Findings", tokens=SAAS_VIOLET
    )

    doc.add_heading("4. Top Two Finalists — Pros & Cons Comparison", level=1, keep_with_next=True)
    primary = pick_rgb(SAAS_VIOLET, "primary", fallback=RGBColor(0x4C, 0x1D, 0x95))
    surface = pick_rgb(SAAS_VIOLET, "surface", fallback=RGBColor(0xF5, 0xF3, 0xFF))
    border = pick_rgb(SAAS_VIOLET, "border", fallback=RGBColor(0xDD, 0xD6, 0xFE))

    pc = doc.add_table(rows=2, cols=2, width=s2.content_width, col_ratios=[1.0, 1.0])
    pc.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(
        pc, color=border, outer_val="single", inner_h_val="single", inner_v_val="single"
    )
    pc.set_cell_margins(top=Pt(5), bottom=Pt(5), left=Pt(7), right=Pt(7))
    pc.rows[0].is_header = True
    for r in pc.rows:
        r.cant_split = True

    for i, hdr in enumerate(
        ("Vendor A — Atlas DocEngine (Recommended)", "Vendor B — CloudDoc Pro (Runner-Up)")
    ):
        c = pc.cell(0, i)
        set_cell_shading(c, primary)
        p = c.paragraphs[0]
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        r = p.add_run(hdr)
        r.bold = True
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    cards = [
        (
            "Strengths:\n"
            "• 0/20 schema or round-trip failures on blind benchmark.\n"
            "• Pure-Python air-gapped deployment with 30 bundled XSDs.\n"
            "• Lowest 3-year TCO ($410K) with transparent seat-free pricing.\n\n"
            "Watch Items:\n"
            "• Requires LibreOffice container pool for visual PNG rendering.\n"
            "• Smaller SI ecosystem (mitigated by 4-week onboarding SOW)."
        ),
        (
            "Strengths:\n"
            "• Polished browser-based WYSIWYG template designer.\n"
            "• Strong 24/7 enterprise TAM coverage across NA and EMEA.\n\n"
            "Weaknesses:\n"
            "• Cloud-only SaaS architecture failed InfoSec data-residency gate.\n"
            "• 2.6x higher 3-year TCO ($1.09M) with per-document overage fees.\n"
            "• 4 of 20 blind benchmark tables clipped on landscape transitions."
        ),
    ]
    for i, body_txt in enumerate(cards):
        c = pc.cell(1, i)
        if i == 0:
            set_cell_shading(c, surface)
        p = c.paragraphs[0]
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(body_txt)
        r.font.size = Pt(9.0)

    doc.add_heading("5. Contracting & Award Schedule", level=1, keep_with_next=True)
    doc.add_numbered_list(
        [
            "Issue Conditional Award Notice and redlined MSA to Atlas DocEngine by Dec 4, 2026.",
            "Complete InfoSec DPA addendum and air-gapped container image signing by Dec 14, 2026.",
            "Execute final 3-year MSA and begin Wave 1 production migration on Jan 5, 2027.",
        ]
    )

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
