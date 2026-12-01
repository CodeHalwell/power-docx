"""14 — Industrial Purchase Order (1-page 10-SKU BOM table, merged totals, approval signatures)."""

from __future__ import annotations

from _brands import PROCUREMENT_STEEL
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
from power_docx.design.style import set_cell_shading, set_table_borders  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT  # noqa: E402
from power_docx.shared import Inches, Pt, RGBColor  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "Purchase Order PO-2026-44902 — Apex Robotics Manufacturing"
    doc.core_properties.author = "Global Supply Chain Procurement"

    sec = doc.sections[0]
    sec.set_page_size(PageSize.LETTER).set_margins(
        top=Inches(0.46), bottom=Inches(0.46), left=Inches(0.65), right=Inches(0.65)
    )
    PROCUREMENT_STEEL.apply_to(doc)
    for name, before, after in (
        ("Heading 1", 6, 2),
        ("Body", 0, 2.5),
        ("List Number", 0, 1.5),
    ):
        st = doc.styles[name]
        st.paragraph_format.space_before = Pt(before)  # type: ignore[union-attr]
        st.paragraph_format.space_after = Pt(after)  # type: ignore[union-attr]
    doc.styles["List Number"].font.size = Pt(8.5)  # type: ignore[union-attr]
    add_footer_with_page_numbers(
        sec,
        "PO-2026-44902 — Apex Robotics Manufacturing Inc. | Net 45 / FOB Destination",
        tokens=PROCUREMENT_STEEL,
    )

    primary = pick_rgb(PROCUREMENT_STEEL, "primary", fallback=RGBColor(0x1E, 0x3A, 0x5F))
    accent = pick_rgb(PROCUREMENT_STEEL, "accent", fallback=RGBColor(0xB4, 0x53, 0x09))
    surface = pick_rgb(PROCUREMENT_STEEL, "surface", fallback=RGBColor(0xF8, 0xFA, 0xFC))
    border = pick_rgb(PROCUREMENT_STEEL, "border", fallback=RGBColor(0xCB, 0xD5, 0xE1))

    # PO Header banner
    p_hdr = doc.add_paragraph()
    p_hdr.paragraph_format.space_after = Pt(2)
    p_hdr.paragraph_format.tab_stops.add_tab_stop(  # type: ignore[reportUnknownMemberType]
        sec.content_width, WD_TAB_ALIGNMENT.RIGHT
    )
    r_co = p_hdr.add_run("APEX ROBOTICS MANUFACTURING INC.")
    r_co.bold = True
    r_co.font.size = Pt(15)
    r_co.font.color.rgb = primary
    r_po = p_hdr.add_run("\tPURCHASE ORDER #PO-2026-44902")
    r_po.bold = True
    r_po.font.size = Pt(11)
    r_po.font.color.rgb = accent

    p_meta = doc.add_paragraph(
        "Issued: Nov 30, 2026  |  Requested Delivery: Dec 18, 2026  |  "
        "Cost Center: CC-4410 (Austin Gigafactory Line 3)  |  Currency: USD",
        style="Caption",
    )
    p_meta.paragraph_format.space_after = Pt(6)

    # Vendor / Ship-To / Billing 3-column metadata table
    add_styled_table(
        doc,
        headers=("Vendor (Supplier)", "Ship To (Receiving Dock)", "Bill To / Terms"),
        rows=[
            (
                "Kestrel Precision Motion GmbH\nIndustriestrasse 48\n70565 Stuttgart, Germany\n"
                "Vendor ID: VND-00841",
                "Apex Robotics — Plant 03\nDock B, 8800 Tesla Pkwy\nAustin, TX 78725, USA\n"
                "Attn: Receiving Supervisor",
                "Apex Accounts Payable\nap@apex-robotics.example\nTerms: Net 45 | DDP Austin\n"
                "Requisition: REQ-99184",
            )
        ],
        tokens=PROCUREMENT_STEEL,
        col_ratios=[1.1, 1.1, 1.0],
        font_size_pt=8.5,
        compact=True,
    )

    doc.add_heading("1. Ordered Line Items (10 SKUs)", level=1, keep_with_next=True)

    skus = [
        (
            "01",
            "KM-SRV-480",
            "48V Brushless Servo Actuator (12 Nm)",
            "EA",
            "24",
            "$420.00",
            "$10,080.00",
        ),
        (
            "02",
            "KM-ENC-20B",
            "20-Bit Absolute Magnetic Rotary Encoder",
            "EA",
            "24",
            "$145.00",
            "$3,480.00",
        ),
        (
            "03",
            "KM-HDG-100",
            "Harmonic Strain-Wave Gearhead 100:1",
            "EA",
            "16",
            "$610.00",
            "$9,760.00",
        ),
        (
            "04",
            "KM-DRV-CAN",
            "Dual-Axis EtherCAT Servo Drive Module",
            "EA",
            "12",
            "$530.00",
            "$6,360.00",
        ),
        (
            "05",
            "KM-CBL-SH5",
            "Shielded High-Flex Feedback Harness 5m",
            "EA",
            "48",
            "$38.50",
            "$1,848.00",
        ),
        (
            "06",
            "KM-BRK-24V",
            "24V Electromagnetic Fail-Safe Holding Brake",
            "EA",
            "16",
            "$112.00",
            "$1,792.00",
        ),
        (
            "07",
            "KM-LNR-600",
            "Precision Profile Linear Rail Guide 600mm",
            "EA",
            "10",
            "$285.00",
            "$2,850.00",
        ),
        (
            "08",
            "KM-CAR-020",
            "Preloaded Flange Ball Runner Block",
            "EA",
            "20",
            "$94.00",
            "$1,880.00",
        ),
        (
            "09",
            "KM-TRQ-50N",
            "6-Axis Strain-Gauge Wrist Torque Sensor",
            "EA",
            "4",
            "$1,450.00",
            "$5,800.00",
        ),
        (
            "10",
            "KM-CAL-ISO",
            "ISO 17025 Factory Calibration Certificate Pack",
            "LOT",
            "1",
            "$950.00",
            "$950.00",
        ),
    ]

    tbl = doc.add_table(
        rows=1 + len(skus) + 4,
        cols=7,
        width=sec.content_width,
        col_ratios=[0.42, 1.0, 2.45, 0.45, 0.48, 0.85, 0.98],
    )
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(
        tbl,
        color=border,
        outer_val="none",
        inner_h_val="single",
        top_val="single",
        bottom_val="single",
        sz=4,
    )
    tbl.set_cell_margins(top=Pt(2), bottom=Pt(2), left=Pt(4), right=Pt(4))
    tbl.rows[0].is_header = True
    for row in tbl.rows:
        row.cant_split = True

    hdrs = ("Ln", "SKU", "Item Description", "UOM", "Qty", "Unit Price", "Extended")
    for c_i, h in enumerate(hdrs):
        c = tbl.rows[0].cells[c_i]
        set_cell_shading(c, primary)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = c.paragraphs[0]
        p.paragraph_format.space_before = Pt(0.5)
        p.paragraph_format.space_after = Pt(0.5)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if c_i >= 4 else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(h)
        r.bold = True
        r.font.size = Pt(8.5)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for r_idx, row_vals in enumerate(skus, start=1):
        for c_i, val in enumerate(row_vals):
            c = tbl.rows[r_idx].cells[c_i]
            if r_idx % 2 == 0:
                set_cell_shading(c, surface)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = c.paragraphs[0]
            p.paragraph_format.space_before = Pt(0.5)
            p.paragraph_format.space_after = Pt(0.5)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if c_i >= 4 else WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(val)
            r.font.size = Pt(8.25)

    summary_rows = [
        ("Merchandise Subtotal", "$44,800.00", False),
        ("Expedited Air Freight & Customs Brokerage (DDP)", "$1,640.00", False),
        ("Sales / Use Tax (Manufacturing Resale Exempt — TX-4490)", "$0.00", False),
        ("TOTAL PURCHASE ORDER VALUE (USD)", "$46,440.00", True),
    ]
    base_row = 1 + len(skus)
    for offset, (lbl, amt, is_total) in enumerate(summary_rows):
        ri = base_row + offset
        lc = tbl.cell(ri, 0).merge(tbl.cell(ri, 5))
        ac = tbl.cell(ri, 6)
        if is_total:
            set_cell_shading(lc, surface)
            set_cell_shading(ac, surface)
        for cell_obj, txt in ((lc, lbl), (ac, amt)):
            cell_obj.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell_obj.paragraphs[0]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            r = p.add_run(txt)
            r.bold = True
            r.font.size = Pt(9.0 if is_total else 8.25)
            if is_total:
                r.font.color.rgb = primary

    doc.add_heading("2. Receiving, Quality & Compliance Terms", level=1, keep_with_next=True)
    doc.add_numbered_list(
        [
            "Packing Slip & Traceability: Reference PO-2026-44902, SKU lot numbers, and origin.",
            "Incoming Inspection: Apex reserves 10 business days per IPC-A-610 Class 2 / ISO 9001.",
            "RoHS / REACH Compliance: Assemblies must conform to EU RoHS 3 (2015/863).",
        ]
    )

    add_callout_box(
        doc,
        "EDI / Portal Invoice Submission",
        "Submit electronic invoices matching PO line numbers via the Apex Supplier Portal "
        "(suppliers.apex-robotics.example) to ensure on-time Net 45 settlement.",
        tokens=PROCUREMENT_STEEL,
        tone="info",
    )

    add_signature_block(
        doc,
        [
            ("Buyer — Supply Chain Operations", "Elena Novak, Senior Commodity Manager"),
            ("Financial Approval (> $25K)", "Marcus Bell, Plant Controller"),
        ],
        tokens=PROCUREMENT_STEEL,
    )

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
