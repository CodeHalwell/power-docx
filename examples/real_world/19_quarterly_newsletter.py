"""19 — Quarterly Company Newsletter (magazine masthead, 2-col feature, spotlight graphics)."""

from __future__ import annotations

import io

from _brands import EDITORIAL_PLUM
from _common import (
    add_callout_box,
    add_divider,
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
    doc.core_properties.title = "The Meridian Dispatch — Q4 2026 Company Newsletter"
    doc.core_properties.author = "Internal Communications"

    sec = doc.sections[0]
    sec.set_page_size(PageSize.LETTER).set_margins(all=Inches(0.75))
    EDITORIAL_PLUM.apply_to(doc)
    add_footer_with_page_numbers(
        sec, "The Meridian Dispatch — Vol. 8, Issue 4 (Winter 2026)", tokens=EDITORIAL_PLUM
    )

    primary = pick_rgb(EDITORIAL_PLUM, "primary", fallback=RGBColor(0x70, 0x1A, 0x75))
    accent = pick_rgb(EDITORIAL_PLUM, "accent", fallback=RGBColor(0xB4, 0x53, 0x09))
    surface = pick_rgb(EDITORIAL_PLUM, "surface", fallback=RGBColor(0xFD, 0xF4, 0xFF))
    border = pick_rgb(EDITORIAL_PLUM, "border", fallback=RGBColor(0xE9, 0xD5, 0xFF))

    # Full-width shaded masthead banner
    mast = doc.add_table(rows=1, cols=1, width=sec.content_width)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(mast, color=primary, outer_val="none", inner_h_val="none", inner_v_val="none")
    mast.set_cell_margins(top=Pt(10), bottom=Pt(10), left=Pt(14), right=Pt(14))
    mc = mast.cell(0, 0)
    set_cell_shading(mc, primary)
    mp1 = mc.paragraphs[0]
    mp1.paragraph_format.space_after = Pt(2)
    mr1 = mp1.add_run("THE MERIDIAN DISPATCH")
    mr1.bold = True
    mr1.font.size = Pt(22)
    mr1.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    mp2 = mc.add_paragraph()
    mp2.paragraph_format.space_after = Pt(0)
    mr2 = mp2.add_run(
        "QUARTERLY ENGINEERING, PRODUCT & CULTURE EDITION  •  VOL 8, ISSUE 4  •  NOVEMBER 2026"
    )
    mr2.font.size = Pt(9)
    mr2.font.color.rgb = RGBColor(0xF5, 0xD0, 0xFE)

    doc.add_heading(
        "Cover Story: Crossing 500 Enterprise Customers Worldwide", level=1, keep_with_next=True
    )

    # Borderless 2-col magazine feature (article text left, visual card + fast facts right)
    feat = doc.add_table(rows=1, cols=2, width=sec.content_width, col_ratios=[1.55, 1.0])
    feat.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(feat, color=border, outer_val="none", inner_h_val="none", inner_v_val="none")
    feat.set_cell_margins(top=Pt(4), bottom=Pt(4), left=Pt(2), right=Pt(8))
    feat.rows[0].cant_split = True

    c_left = feat.cell(0, 0)
    p1 = c_left.paragraphs[0]
    p1.paragraph_format.space_after = Pt(5)
    r_drop = p1.add_run("This quarter marked a watershed moment ")
    r_drop.bold = True
    r_drop.font.color.rgb = primary
    p1.add_run(
        "for every team across London, Austin, Munich, and Tokyo. In November we welcomed "
        "our 500th enterprise customer onto the Verified Document Cloud while maintaining "
        "a record 99.98% uptime across peak year-end financial reporting."
    )
    p2 = c_left.add_paragraph(
        "Our Core Platform team shipped 30 offline OOXML validation schemas, our Design "
        "Systems squad released six accessible document presets, and Customer Success "
        "delivered 14 live workshops spanning three continents."
    )
    p2.paragraph_format.space_after = Pt(5)
    p3 = c_left.add_paragraph("Read the CEO's full year-end letter on ")
    p3.add_hyperlink(
        "https://intranet.meridian.example/townhall-q4", "Meridian Intranet", bold=True
    )
    p3.add_run(" and submit Q1 AMA questions by December 8.")

    c_right = feat.cell(0, 1)
    set_cell_shading(c_right, surface)
    c_right.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    card_png = make_product_card_png(
        "MILESTONE",
        "500+ Enterprise Orgs",
        "99.98% SLA • 14 Countries",
        primary,
        width=440,
        height=240,
    )
    p_img = c_right.paragraphs[0]
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_after = Pt(4)
    p_img.add_run().add_picture(io.BytesIO(card_png), width=Inches(2.35))

    p_ff = c_right.add_paragraph()
    p_ff.paragraph_format.space_after = Pt(2)
    r_ff = p_ff.add_run("Q4 BY THE NUMBERS")
    r_ff.bold = True
    r_ff.font.size = Pt(9.5)
    r_ff.font.color.rgb = accent
    for stat in (
        "• 2.4M verified .docx builds",
        "• 28 new team members hired",
        "• 4.9 / 5.0 customer CSAT",
        "• 100% hackathon participation",
    ):
        ps = c_right.add_paragraph(stat)
        ps.paragraph_format.space_before = Pt(0)
        ps.paragraph_format.space_after = Pt(1.5)
        for r in ps.runs:
            r.font.size = Pt(8.5)

    add_divider(doc, tokens=EDITORIAL_PLUM, space_before=Pt(6), space_after=Pt(4))

    # Second 2-column magazine section: Product Spotlights
    doc.add_heading("Product & Engineering Spotlights", level=1, keep_with_next=True)
    spot = doc.add_table(rows=1, cols=2, width=sec.content_width, col_ratios=[1.0, 1.0])
    spot.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(
        spot, color=border, outer_val="single", inner_h_val="none", inner_v_val="single"
    )
    spot.set_cell_margins(top=Pt(6), bottom=Pt(6), left=Pt(8), right=Pt(8))
    spot.rows[0].cant_split = True

    spotlights = [
        (
            "SPOTLIGHT 01 — VISUAL QA STUDIO",
            "Automated Contact Sheets in Every PR",
            "Engineering shipped our headless LibreOffice + Poppler contact-sheet pipeline. "
            "Every template PR now posts side-by-side PNG previews and SARIF lint diagnostics "
            "directly inside GitHub Actions—cutting visual regressions by 94%.",
            accent,
        ),
        (
            "SPOTLIGHT 02 — GLOBAL CJK SUPPORT",
            "Zero-Tofu Multilingual Typography",
            "Our Tokyo and Singapore squads rolled out metric-calibrated Noto Sans CJK and "
            "UAX #14 line-breaking telemetry, enabling bilingual Japanese, Chinese, and Korean "
            "handbooks with clean page budgets out of the box.",
            primary,
        ),
    ]
    for idx, (kicker, headline, copy, col) in enumerate(spotlights):
        cell = spot.cell(0, idx)
        if idx == 1:
            set_cell_shading(cell, surface)
        pk = cell.paragraphs[0]
        pk.paragraph_format.space_after = Pt(2)
        rk = pk.add_run(kicker)
        rk.bold = True
        rk.font.size = Pt(8.5)
        rk.font.color.rgb = col

        ph = cell.add_paragraph()
        ph.paragraph_format.space_after = Pt(3)
        rh = ph.add_run(headline)
        rh.bold = True
        rh.font.size = Pt(11.5)
        rh.font.color.rgb = primary

        pb = cell.add_paragraph(copy)
        pb.paragraph_format.space_after = Pt(2)
        for r in pb.runs:
            r.font.size = Pt(9.5)

    # Page 2: Team Kudos, Events Calendar & Community
    doc.add_page_break()
    doc.add_heading("People & Culture: Q4 Peer Kudos", level=1, keep_with_next=True)
    add_callout_box(
        doc,
        "Hackathon Grand Prize — 'Diff-My-Doc'",
        "Congrats to Priya Nair, Lukas Weber, and Kenji Sato for building an instant OOXML "
        "semantic visual diff tool in 48 hours! The prototype ships in our Q1 2027 developer SDK.",
        tokens=EDITORIAL_PLUM,
        tone="success",
    )
    add_callout_box(
        doc,
        "Customer Hero Award — Frankfurt Migration Squad",
        "Shout-out to the EMEA Solutions team for migrating 19 legacy banking templates with "
        "zero downtime ahead of European regulatory freeze.",
        tokens=EDITORIAL_PLUM,
        accent_key="primary",
    )

    doc.add_heading("Upcoming Q1 2027 Events & Deadlines", level=1, keep_with_next=True)
    add_styled_table(
        doc,
        headers=("Date", "Event", "Location / Channel", "Host", "RSVP Status"),
        rows=[
            (
                "Dec 12, 2026",
                "Winter Global All-Hands & Awards",
                "Zoom + Regional Hubs",
                "Executive Team",
                "On Track",
            ),
            (
                "Jan 14, 2027",
                "FY2027 Sales & SE Kickoff (SKO)",
                "Austin, TX + Stream",
                "Revenue Ops",
                "Approved",
            ),
            (
                "Jan 28, 2027",
                "OOXML Deep-Dive Tech Talk",
                "#eng-tech-talks",
                "Core Platform",
                "Planned",
            ),
            (
                "Feb 11, 2027",
                "Q1 Design Systems Office Hours",
                "Figma + Zoom",
                "Brand Studio",
                "Planned",
            ),
            (
                "Mar 04, 2027",
                "Spring Community Hackathon",
                "All Offices & Remote",
                "DevEx Team",
                "Planned",
            ),
        ],
        tokens=EDITORIAL_PLUM,
        col_ratios=[1.1, 2.1, 1.45, 1.15, 0.95],
        status_col=4,
    )

    doc.add_heading("New Joiners — Welcome Aboard!", level=1, keep_with_next=True)
    doc.add_paragraph(
        "Please stop by #welcome-new-hires to say hello to our newest colleagues joining "
        "Engineering, Product Design, Legal, and Field Enablement across four hubs:",
        style="Body",
    )
    add_styled_table(
        doc,
        headers=("Name", "Role", "Office Hub", "Fun Fact"),
        rows=[
            (
                "Mei-Ling Zhou",
                "Staff Compiler Engineer",
                "Seattle",
                "Bakes sourdough & restores vintage lenses",
            ),
            (
                "Tomás Herrera",
                "Senior Product Designer",
                "Madrid",
                "Completed 3 Alpine gravel bikepacking loops",
            ),
            (
                "Amara Mensah",
                "Enterprise Solutions Architect",
                "London",
                "Plays cello in a community chamber orchestra",
            ),
            (
                "Hannah Lindqvist",
                "Commercial Legal Counsel",
                "Munich",
                "Speaks four languages & loves cold plunges",
            ),
        ],
        tokens=EDITORIAL_PLUM,
        col_ratios=[1.35, 1.75, 0.9, 2.5],
        font_size_pt=9.0,
    )

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
