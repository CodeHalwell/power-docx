"""25 — Visual Product Catalog Sheet (embedded images inside table cells + pricing comparison)."""

from __future__ import annotations

import io

from _brands import STRATEGY_CHARCOAL
from _common import (
    add_callout_box,
    add_footer_with_page_numbers,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    make_product_card_png,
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
    doc.core_properties.title = "Helios Industrial Sensors — 2027 Hardware Product Catalog"
    doc.core_properties.author = "Hardware Product Marketing"

    sec = doc.sections[0]
    sec.set_page_size(PageSize.LETTER).set_margins(all=Inches(0.75))
    STRATEGY_CHARCOAL.apply_to(doc)
    sec.different_first_page_header_footer = True
    sec.header.paragraphs[0].text = "Helios Industrial Sensors — 2027 Product Catalog & Spec Sheet"
    sec.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_footer_with_page_numbers(
        sec,
        "Helios Industrial Technologies — 2027 Catalog | Prices in USD (Ex-Works)",
        tokens=STRATEGY_CHARCOAL,
    )

    primary = pick_rgb(STRATEGY_CHARCOAL, "primary", fallback=RGBColor(0x0F, 0x17, 0x2A))
    surface = pick_rgb(STRATEGY_CHARCOAL, "surface", fallback=RGBColor(0xF8, 0xFA, 0xFC))
    border = pick_rgb(STRATEGY_CHARCOAL, "border", fallback=RGBColor(0xCB, 0xD5, 0xE1))

    doc.add_heading("Helios Industrial Telemetry — 2027 Product Catalog", level=0)
    doc.add_paragraph(
        "Ruggedized Edge Sensors, Gateways & Calibration Kits for Factory Automation",
        style="Subtitle",
    )

    products = [
        (
            "HL-VIB-400",
            "VibraSense Pro 400",
            "Tri-Axis MEMS • IP68 • 25 kHz",
            RGBColor(0x0F, 0x76, 0x6E),
            "$640",
            "Tri-axis industrial vibration & acoustic bearing monitor with 5-year battery life.",
            "Sampling: 25.6 kHz  |  Ingress: IP68 / NEMA 6P  |  Radio: LoRaWAN + BLE 5.3",
        ),
        (
            "HL-THM-210",
            "ThermoGrid IR-210",
            "Thermal Array • -40°C to 400°C",
            RGBColor(0xB4, 0x53, 0x09),
            "$890",
            "Non-contact 32×24 radiometric thermal array for switchgear & transformer hotspots.",
            "Accuracy: ±0.8°C  |  Interface: PoE / Modbus TCP  |  Certs: UL, CE, ATEX Zone 2",
        ),
        (
            "HL-GWY-900",
            "EdgeLink Gateway 900",
            "Dual-5G • 256 Nodes • TPM 2.0",
            RGBColor(0x1D, 0x4E, 0xD8),
            "$1,850",
            "DIN-rail edge compute gateway aggregating up to 256 field sensors with mTLS.",
            "CPU: Quad ARM Cortex-A72  |  Storage: 64 GB eMMC  |  Power: 12–48V DC Redundant",
        ),
        (
            "HL-PWR-320",
            "VoltPulse Meter 320",
            "3-Phase Harmonics • Class 0.2S",
            RGBColor(0x5B, 0x1A, 0x2B),
            "$520",
            "Revenue-grade 3-phase power quality and harmonic distortion analyzer.",
            "Accuracy: IEC 62053-22 0.2S  |  CT Input: Rogowski  |  Protocol: MQTT / OPC-UA",
        ),
        (
            "HL-FLW-510",
            "SonicFlow Clamp 510",
            "Ultrasonic • Zero Pipe Cut",
            RGBColor(0x14, 0x53, 0x2D),
            "$1,190",
            "Clamp-on transit-time ultrasonic flowmeter for chilled water and process liquids.",
            "Pipe Range: DN15–DN600  |  Repeatability: 0.2%  |  Output: 4–20mA + HART",
        ),
        (
            "HL-CAL-999",
            "FieldCal Kit ISO-17025",
            "Portable Shaker + Certs",
            RGBColor(0x31, 0x2E, 0x81),
            "$2,450",
            "NIST-traceable portable shaker & thermal blackbody calibration suite for QA teams.",
            "Case: IP67 Hard Shell  |  Battery: 14 hrs  |  Includes: 2-Year Accredited Cert",
        ),
    ]

    doc.add_heading("1. Featured Hardware Lineup", level=1, keep_with_next=True)

    # Render products in a clean 2-column catalog table with embedded PNG tiles inside cells!
    cat_tbl = doc.add_table(
        rows=len(products),
        cols=2,
        width=sec.content_width,
        col_ratios=[2.1, 4.9],
    )
    cat_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(
        cat_tbl,
        color=border,
        outer_val="single",
        inner_h_val="single",
        inner_v_val="none",
        sz=4,
    )
    cat_tbl.set_cell_margins(top=Pt(6), bottom=Pt(6), left=Pt(6), right=Pt(8))

    for idx, (sku, name, tagline, accent_rgb, price, desc, specs) in enumerate(products):
        row = cat_tbl.rows[idx]
        row.cant_split = True
        c_img, c_txt = row.cells[0], row.cells[1]
        if idx % 2 == 1:
            set_cell_shading(c_img, surface)
            set_cell_shading(c_txt, surface)
        c_img.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        c_txt.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

        tile_png = make_product_card_png(sku, name, tagline, accent_rgb, width=420, height=250)
        p_im = c_img.paragraphs[0]
        p_im.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_im.paragraph_format.space_before = Pt(1)
        p_im.paragraph_format.space_after = Pt(1)
        p_im.add_run().add_picture(io.BytesIO(tile_png), width=Inches(1.85))

        p_name = c_txt.paragraphs[0]
        p_name.paragraph_format.space_before = Pt(1)
        p_name.paragraph_format.space_after = Pt(2)
        rn = p_name.add_run(f"{name}   ")
        rn.bold = True
        rn.font.size = Pt(11.5)
        rn.font.color.rgb = primary
        rp = p_name.add_run(f"[{sku}]   •   List: {price}")
        rp.bold = True
        rp.font.size = Pt(9.5)
        rp.font.color.rgb = accent_rgb

        p_desc = c_txt.add_paragraph(desc)
        p_desc.paragraph_format.space_before = Pt(0)
        p_desc.paragraph_format.space_after = Pt(3)
        for r in p_desc.runs:
            r.font.size = Pt(9.5)

        p_sp = c_txt.add_paragraph(specs)
        p_sp.paragraph_format.space_before = Pt(0)
        p_sp.paragraph_format.space_after = Pt(1)
        for r in p_sp.runs:
            r.italic = True
            r.font.size = Pt(8.5)
            r.font.color.rgb = RGBColor(0x47, 0x55, 0x69)

    doc.add_heading(
        "2. Volume Pricing & Ordering Matrix", level=1, keep_with_next=True, page_break_before=True
    )
    add_styled_table(
        doc,
        headers=(
            "SKU",
            "Product",
            "List (1–9)",
            "Tier 2 (10–49)",
            "Tier 3 (50+)",
            "Lead Time",
            "Warranty",
        ),
        rows=[
            ("HL-VIB-400", "VibraSense Pro 400", "$640", "$575", "$510", "In Stock", "5 Years"),
            ("HL-THM-210", "ThermoGrid IR-210", "$890", "$810", "$725", "5 Bus. Days", "3 Years"),
            (
                "HL-GWY-900",
                "EdgeLink Gateway 900",
                "$1,850",
                "$1,680",
                "$1,490",
                "In Stock",
                "5 Years",
            ),
            ("HL-PWR-320", "VoltPulse Meter 320", "$520", "$470", "$420", "In Stock", "3 Years"),
            (
                "HL-FLW-510",
                "SonicFlow Clamp 510",
                "$1,190",
                "$1,080",
                "$960",
                "10 Bus. Days",
                "3 Years",
            ),
            (
                "HL-CAL-999",
                "FieldCal Kit ISO-17025",
                "$2,450",
                "$2,250",
                "$2,050",
                "10 Bus. Days",
                "2 Years",
            ),
        ],
        tokens=STRATEGY_CHARCOAL,
        col_ratios=[1.0, 1.7, 0.8, 0.9, 0.85, 0.95, 0.8],
        right_align_cols={2, 3, 4},
        font_size_pt=8.5,
    )

    add_callout_box(
        doc,
        "Turnkey Starter Bundle — Save 18%",
        "Order 1× EdgeLink Gateway 900 + 12× VibraSense Pro 400 + 2× ThermoGrid IR-210 under "
        "Bundle SKU HL-BND-START ($9,250 complete) with pre-provisioned cloud dashboards.",
        tokens=STRATEGY_CHARCOAL,
        tone="success",
    )

    p_ord = doc.add_paragraph(
        "Download 3D STEP CAD files, CE/UL declarations, and place online quotes at ", style="Body"
    )
    p_ord.add_hyperlink(
        "https://catalog.helios-tech.example/2027", "catalog.helios-tech.example/2027", bold=True
    )
    p_ord.add_run(" or contact orders@helios-tech.example.")

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
