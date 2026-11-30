"""07 — Clinical Trial Protocol (A4 + gutter, header table, merged SoA matrix, lint_on_save)."""

from __future__ import annotations

import io

from _brands import CLINICAL_TEAL
from _common import (
    add_callout_box,
    ensure_repo_on_path,
    finalize_and_validate,
    make_architecture_diagram_png,
    pick_rgb,
    save_standalone,
)

ensure_repo_on_path()

from power_docx import Document, PageSize  # noqa: E402
from power_docx.design.style import set_cell_shading, set_table_borders  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from power_docx.shared import Inches, Pt, RGBColor  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "Protocol CT-2026-091 — Phase II Multicenter Study"
    doc.core_properties.author = "Clinical Operations & Regulatory Affairs"
    doc.settings.odd_and_even_pages_header_footer = True

    # A4 Portrait with 0.25in binding gutter for printed regulatory binders
    section = doc.sections[0]
    section.set_page_size(PageSize.A4).set_margins(
        top=Inches(0.9), right=Inches(0.8), bottom=Inches(0.9), left=Inches(0.8)
    )
    section.gutter = Inches(0.25)
    CLINICAL_TEAL.apply_to(doc)

    primary = pick_rgb(CLINICAL_TEAL, "primary", fallback=RGBColor(0x0F, 0x5C, 0x6E))
    surface = pick_rgb(CLINICAL_TEAL, "surface", fallback=RGBColor(0xF0, 0xFD, 0xFA))
    border = pick_rgb(CLINICAL_TEAL, "border", fallback=RGBColor(0x99, 0xF6, 0xE4))

    section.different_first_page_header_footer = True
    # Running header table (width required by _Header.add_table)
    for hdr_slot in (section.header, section.even_page_header):
        hdr_slot.paragraphs[0].text = ""
        htbl = hdr_slot.add_table(rows=1, cols=3, width=section.content_width)
        htbl.fit_to_width(section.content_width, ratios=[1.4, 2.0, 1.0])
        set_table_borders(htbl, color=border, outer_val="none", bottom_val="single", sz=4)
        htbl.cell(0, 0).text = "Protocol: CT-2026-091"
        htbl.cell(0, 1).text = "Phase II Cardiopulmonary Study"
        htbl.cell(0, 2).text = "Version 2.1 (Final)"
        htbl.cell(0, 2).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
        for c in htbl.rows[0].cells:
            for r in c.paragraphs[0].runs:
                r.font.size = Pt(8.5)

    section.footer.paragraphs[
        0
    ].text = "CONFIDENTIAL — Regulated Clinical Study Protocol (ICH E6 R3)"
    section.even_page_footer.paragraphs[
        0
    ].text = "CONFIDENTIAL — Regulated Clinical Study Protocol (ICH E6 R3)"

    doc.add_heading("CLINICAL STUDY PROTOCOL CT-2026-091", level=0)
    doc.add_paragraph(
        "A Randomized, Double-Blind, Placebo-Controlled Phase II Study Evaluating "
        "Safety and Biomarker Response in Adult Participants",
        style="Subtitle",
    )

    add_callout_box(
        doc,
        "Regulatory Compliance Notice",
        "Formatted on ISO A4 with 0.25in binding gutter per eCTD submission standards. "
        "Saved with lint_on_save='raise' and offline ECMA-376 XSD verification.",
        tokens=CLINICAL_TEAL,
    )

    doc.add_heading("1. Study Synopsis", level=1, keep_with_next=True)
    doc.add_paragraph(
        "This multicenter study enrolls 180 participants across 18 sites in Europe and "
        "North America over a 24-week blinded treatment period followed by a 4-week safety "
        "follow-up.",
        style="Body",
    )

    # Complex Schedule of Assessments (SoA) with merged multi-level headers
    doc.add_heading("2. Schedule of Assessments (SoA)", level=1, keep_with_next=True)
    soa = doc.add_table(
        rows=7,
        cols=7,
        width=section.content_width,
        col_ratios=[2.2, 0.75, 0.75, 0.75, 0.75, 0.75, 0.85],
    )
    soa.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(
        soa, color=border, outer_val="single", inner_h_val="single", inner_v_val="single", sz=4
    )
    soa.rows[0].is_header = True
    soa.rows[1].is_header = True
    for row in soa.rows:
        row.cant_split = True

    soa.cell(0, 0).merge(soa.cell(1, 0))
    soa.cell(0, 0).text = "Procedure / Assessment"
    soa.cell(0, 1).text = "Screen"
    soa.cell(0, 2).merge(soa.cell(0, 5)).text = "Blinded Treatment Period"
    soa.cell(0, 6).text = "Follow-Up"

    sub_cols = ("D-14", "Day 1", "Wk 4", "Wk 12", "Wk 24", "Wk 28")
    for idx, lbl in enumerate(sub_cols, start=1):
        soa.cell(1, idx).text = lbl

    for r_i in (0, 1):
        for c_i in range(7):
            c = soa.rows[r_i].cells[c_i]
            set_cell_shading(c, primary)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            for p_c in c.paragraphs:
                p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_i > 0 else WD_ALIGN_PARAGRAPH.LEFT
                for run in p_c.runs:
                    run.bold = True
                    run.font.size = Pt(8.5)
                    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    assessments = [
        ("Informed Consent & Eligibility", "X", "", "", "", "", ""),
        ("Vital Signs & Physical Exam", "X", "X", "X", "X", "X", "X"),
        ("12-Lead ECG (Triplicate)", "X", "X", "", "X", "X", ""),
        ("Central Lab Biomarker Panel", "X", "X", "X", "X", "X", "X"),
        ("Adverse Event & ConMed Review", "", "X", "X", "X", "X", "X"),
    ]
    for r_idx, row_vals in enumerate(assessments, start=2):
        for c_idx, val in enumerate(row_vals):
            c = soa.rows[r_idx].cells[c_idx]
            if r_idx % 2 == 1:
                set_cell_shading(c, surface)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p_c = c.paragraphs[0]
            p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_idx > 0 else WD_ALIGN_PARAGRAPH.LEFT
            r_c = p_c.add_run(val)
            r_c.font.size = Pt(8.5)
            if val == "X":
                r_c.bold = True
                r_c.font.color.rgb = primary

    doc.add_heading(
        "3. Serious Adverse Event (SAE) Escalation Workflow", level=1, keep_with_next=True
    )
    flow_png = make_architecture_diagram_png(
        ["Site Detection", "24h EDC Entry", "Medical Monitor", "DSMB Review", "Reg Reporting"],
        tokens=CLINICAL_TEAL,
        width=1040,
        height=260,
    )
    doc.add_picture(io.BytesIO(flow_png), fit_to_width=True, max_height=Inches(2.0))
    cap = doc.add_paragraph(
        "Figure 1: Mandatory 24-hour pharmacovigilance escalation pathway.", style="Caption"
    )
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.lint_on_save = "raise"
    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
