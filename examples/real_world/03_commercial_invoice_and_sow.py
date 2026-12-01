"""03 — Commercial Statement of Work & Invoice (odd/even headers, nested table, merged totals)."""

from __future__ import annotations

from _brands import LEGAL_SLATE
from _common import (
    add_callout_box,
    add_footer_with_page_numbers,
    add_signature_block,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    pick_rgb,
    save_standalone,
)

ensure_repo_on_path()

from power_docx import Document, PageSize  # noqa: E402
from power_docx.design.style import (  # noqa: E402
    set_cell_shading,
    set_table_borders,
    style_table,
)
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT  # noqa: E402
from power_docx.shared import Inches, Pt, RGBColor  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "SOW-2026-118 & Commercial Invoice — Meridian Advisory"
    doc.core_properties.author = "Commercial Operations"
    doc.settings.odd_and_even_pages_header_footer = True

    section = doc.sections[0]
    section.set_page_size(PageSize.LETTER).set_margins(all=Inches(0.85))
    LEGAL_SLATE.apply_to(doc)

    section.different_first_page_header_footer = True
    section.header.paragraphs[0].text = "SOW-2026-118 — Meridian Advisory Partners"
    section.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    section.even_page_header.paragraphs[0].text = "Statement of Work & Commercial Schedule"
    add_footer_with_page_numbers(
        section,
        "Confidential Commercial Agreement — Net 30 Terms",
        tokens=LEGAL_SLATE,
        even_page=True,
    )

    primary = pick_rgb(LEGAL_SLATE, "primary", fallback=RGBColor(0x1E, 0x29, 0x3B))
    surface = pick_rgb(LEGAL_SLATE, "surface", fallback=RGBColor(0xF8, 0xFA, 0xFC))
    border = pick_rgb(LEGAL_SLATE, "border", fallback=RGBColor(0xCB, 0xD5, 0xE1))

    # Letterhead banner with right-aligned invoice reference tab stop
    p_hdr = doc.add_paragraph()
    p_hdr.paragraph_format.space_after = Pt(2)
    r_brand = p_hdr.add_run("MERIDIAN ADVISORY PARTNERS LLP")
    r_brand.bold = True
    r_brand.font.size = Pt(16)
    r_brand.font.color.rgb = primary
    r_inv = p_hdr.add_run("\tINVOICE #INV-2026-8841")
    r_inv.bold = True
    r_inv.font.size = Pt(11)
    r_inv.font.color.rgb = pick_rgb(LEGAL_SLATE, "accent", fallback=RGBColor(0x92, 0x40, 0x0E))
    p_hdr.paragraph_format.tab_stops.add_tab_stop(  # type: ignore[reportUnknownMemberType]
        section.content_width, WD_TAB_ALIGNMENT.RIGHT
    )

    p_sub = doc.add_paragraph(
        "500 Bishopsgate, London EC2N 4AG | Issued: November 30, 2026 | Due: December 30, 2026",
        style="Caption",
    )
    p_sub.paragraph_format.space_after = Pt(8)

    doc.add_heading("Statement of Work & Fee Schedule", level=1, keep_with_next=True)

    # Bill-to / Engagement metadata two-column table
    add_styled_table(
        doc,
        headers=("Client / Bill To", "Engagement Metadata"),
        rows=[
            (
                "Vanguard Logistics Corp.\nAttn: Accounts Payable\nChicago, IL 60606",
                (
                    "SOW Reference: SOW-2026-118\n"
                    "MSA Effective: Jan 15, 2025\n"
                    "Currency: USD (Wire / ACH)"
                ),
            ),
        ],
        tokens=LEGAL_SLATE,
        col_ratios=[1.0, 1.0],
    )

    doc.add_heading(
        "1. Scope of Deliverables (with Nested Milestone Schedule)", level=1, keep_with_next=True
    )
    scope_tbl = doc.add_table(
        rows=2,
        cols=2,
        width=section.content_width,
        col_ratios=[1.35, 3.65],
    )
    scope_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(
        scope_tbl, color=border, outer_val="single", inner_h_val="single", inner_v_val="single"
    )
    scope_tbl.set_cell_margins(top=Pt(4), bottom=Pt(4), left=Pt(6), right=Pt(6))
    scope_tbl.rows[0].is_header = True
    for row in scope_tbl.rows:
        row.cant_split = True

    for idx, heading in enumerate(("Workstream", "Deliverable Breakdown")):
        c = scope_tbl.rows[0].cells[idx]
        set_cell_shading(c, primary)
        c.paragraphs[0].paragraph_format.space_before = Pt(1)
        c.paragraphs[0].paragraph_format.space_after = Pt(1)
        c.paragraphs[0].text = heading
        for run in c.paragraphs[0].runs:
            run.bold = True
            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            run.font.size = Pt(9.5)

    p_ws = scope_tbl.cell(1, 0).paragraphs[0]
    p_ws.paragraph_format.space_before = Pt(2)
    r_ws = p_ws.add_run("WS-1: Automated Reporting Modernization")
    r_ws.bold = True
    r_ws.font.size = Pt(9.5)

    host = scope_tbl.cell(1, 1)
    host.paragraphs[0].paragraph_format.space_before = Pt(2)
    host.paragraphs[0].paragraph_format.space_after = Pt(4)
    r_intro = host.paragraphs[0].add_run(
        "Three milestone artifacts verified against client XSD schemas:"
    )
    r_intro.font.size = Pt(9)

    nested = host.add_table(rows=4, cols=2)
    nested.fit_to_width(Inches(4.6), ratios=[1.45, 3.15])
    nested.cell(0, 0).text = "Milestone"
    nested.cell(0, 1).text = "Acceptance Criteria"
    nested.cell(1, 0).text = "M1: Template Audit"
    nested.cell(1, 1).text = "Tokenize 12 legacy Word templates into DesignTokens"
    nested.cell(2, 0).text = "M2: Declarative Specs"
    nested.cell(2, 1).text = "Migrate quarterly reports to safe YAML specs"
    nested.cell(3, 0).text = "M3: CI Validation"
    nested.cell(3, 1).text = "Zero XSD / round-trip / lint regressions in CI"
    style_table(
        nested,
        tokens=LEGAL_SLATE,
        header_fill=pick_rgb(LEGAL_SLATE, "secondary", fallback=primary),
        cell_padding_v=Pt(3),
        cell_padding_h=Pt(5),
    )
    for r in nested.rows:
        for c in r.cells:
            for p_n in c.paragraphs:
                for run in p_n.runs:
                    run.font.size = Pt(8.5)

    # Line-item fee schedule with merged Subtotal, Tax, and Total Due rows
    doc.add_heading("2. Commercial Fee Schedule", level=1, keep_with_next=True)
    fee_tbl = doc.add_table(
        rows=7,
        cols=5,
        width=section.content_width,
        col_ratios=[0.7, 2.8, 0.8, 1.0, 1.1],
    )
    fee_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(
        fee_tbl,
        color=border,
        outer_val="none",
        inner_h_val="single",
        top_val="single",
        bottom_val="single",
        sz=4,
    )
    fee_tbl.set_cell_margins(top=Pt(4), bottom=Pt(4), left=Pt(6), right=Pt(6))
    fee_tbl.rows[0].is_header = True
    for row in fee_tbl.rows:
        row.cant_split = True

    for c_i, heading in enumerate(("Line", "Description", "Hours", "Rate", "Amount")):
        c = fee_tbl.rows[0].cells[c_i]
        set_cell_shading(c, primary)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = c.paragraphs[0]
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if c_i >= 2 else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(heading)
        r.bold = True
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    line_items = [
        ("01", "M1 — Design Token & Style Architecture", "60", "$240.00", "$14,400.00"),
        ("02", "M2 — Declarative YAML Spec Migration", "85", "$220.00", "$18,700.00"),
        ("03", "M3 — Automated OOXML XSD & Review Pipeline", "45", "$240.00", "$10,800.00"),
    ]
    for r_idx, vals in enumerate(line_items, start=1):
        for c_i, val in enumerate(vals):
            c = fee_tbl.rows[r_idx].cells[c_i]
            if r_idx % 2 == 0:
                set_cell_shading(c, surface)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = c.paragraphs[0]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if c_i >= 2 else WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(val)
            r.font.size = Pt(9.5)

    totals = [
        (4, "Subtotal", "$43,900.00", False),
        (5, "Estimated Tax (0% — B2B Exempt)", "$0.00", False),
        (6, "Total Amount Due (USD)", "$43,900.00", True),
    ]
    for row_idx, label, amount, is_grand in totals:
        lbl_cell = fee_tbl.cell(row_idx, 0).merge(fee_tbl.cell(row_idx, 3))
        amt_cell = fee_tbl.cell(row_idx, 4)
        if is_grand:
            set_cell_shading(lbl_cell, surface)
            set_cell_shading(amt_cell, surface)
        p_lbl = lbl_cell.paragraphs[0]
        p_lbl.paragraph_format.space_before = Pt(1)
        p_lbl.paragraph_format.space_after = Pt(1)
        p_lbl.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r_lbl = p_lbl.add_run(label)
        r_lbl.bold = True
        r_lbl.font.size = Pt(10 if is_grand else 9.5)

        p_amt = amt_cell.paragraphs[0]
        p_amt.paragraph_format.space_before = Pt(1)
        p_amt.paragraph_format.space_after = Pt(1)
        p_amt.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r_amt = p_amt.add_run(amount)
        r_amt.bold = True
        r_amt.font.size = Pt(10.5 if is_grand else 9.5)
        if is_grand:
            r_amt.font.color.rgb = primary

    doc.add_heading("3. Commercial Terms & Acceptance Procedure", level=1, keep_with_next=True)
    doc.add_numbered_list(
        [
            "Invoicing & Payment: Invoices are issued upon written milestone acceptance and "
            "payable within thirty (30) calendar days (Net 30) via ACH or SWIFT wire.",
            "Acceptance Window: Client has ten (10) business days following milestone delivery "
            "to inspect artifacts and execute automated XSD/lint verification checks.",
            "Change Control: Material scope adjustments exceeding 10% of estimated hours require "
            "a signed Change Order prior to commencement.",
            "Intellectual Property: Upon full payment, all custom DesignTokens, YAML templates, "
            "and CI scripts transfer exclusively to Vanguard Logistics Corp.",
        ]
    )

    add_callout_box(
        doc,
        "Remittance Instructions",
        "Reference INV-2026-8841 on all ACH/wire remittances. Beneficiary: Meridian Advisory "
        "Partners LLP | SWIFT: BARCGB22 | Billing Desk: billing@meridian-advisory.example.",
        tokens=LEGAL_SLATE,
        accent_key="accent",
    )

    doc.add_heading("4. Authorization & Acceptance", level=1, keep_with_next=True)
    add_signature_block(
        doc,
        [
            ("Meridian Advisory Partners LLP", "Managing Partner"),
            ("Vanguard Logistics Corp.", "VP of Finance & Procurement"),
        ],
        tokens=LEGAL_SLATE,
    )

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
