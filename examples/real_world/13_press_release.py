"""13 — Corporate Press Release (1-page classic PR newswire layout, quotes, boilerplate)."""

from __future__ import annotations

from _brands import NEWSWIRE_INK
from _common import (
    add_divider,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    pick_rgb,
    save_standalone,
)

ensure_repo_on_path()

from power_docx import Document, PageSize  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT  # noqa: E402
from power_docx.shared import Inches, Pt, RGBColor  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "Press Release — Solstice Cloud Launches Verified OOXML Engine 3.0"
    doc.core_properties.author = "Global Corporate Communications"

    sec = doc.sections[0]
    sec.set_page_size(PageSize.LETTER).set_margins(
        top=Inches(0.5), bottom=Inches(0.48), left=Inches(0.75), right=Inches(0.75)
    )
    NEWSWIRE_INK.apply_to(doc)
    doc.styles["Title"].font.size = Pt(17.5)  # type: ignore[union-attr]
    doc.styles["Subtitle"].font.size = Pt(11)  # type: ignore[union-attr]
    doc.styles["Body"].font.size = Pt(9.8)  # type: ignore[union-attr]
    doc.styles["Quote"].font.size = Pt(9.5)  # type: ignore[union-attr]
    for name, before, after in (
        ("Title", 1, 2),
        ("Subtitle", 0, 4),
        ("Body", 0, 4),
        ("Quote", 3, 4),
    ):
        st = doc.styles[name]
        st.paragraph_format.space_before = Pt(before)  # type: ignore[union-attr]
        st.paragraph_format.space_after = Pt(after)  # type: ignore[union-attr]

    accent = pick_rgb(NEWSWIRE_INK, "accent", fallback=RGBColor(0xC2, 0x41, 0x0C))
    primary = pick_rgb(NEWSWIRE_INK, "primary", fallback=RGBColor(0x11, 0x18, 0x27))
    muted = pick_rgb(NEWSWIRE_INK, "muted", fallback=RGBColor(0x47, 0x55, 0x69))

    # Top wire kicker + release date
    p_kick = doc.add_paragraph()
    p_kick.paragraph_format.space_after = Pt(4)
    p_kick.paragraph_format.tab_stops.add_tab_stop(  # type: ignore[reportUnknownMemberType]
        sec.content_width, WD_TAB_ALIGNMENT.RIGHT
    )
    rk1 = p_kick.add_run("FOR IMMEDIATE RELEASE")
    rk1.bold = True
    rk1.font.size = Pt(9.5)
    rk1.font.color.rgb = accent
    rk2 = p_kick.add_run("\tSOLSTICE CLOUD NEWSROOM | PR-2026-1130")
    rk2.font.size = Pt(8.5)
    rk2.font.color.rgb = muted

    add_divider(
        doc,
        tokens=NEWSWIRE_INK,
        color=primary,
        thickness_pt=1.5,
        space_before=Pt(0),
        space_after=Pt(6),
    )

    doc.add_heading(
        "Solstice Cloud Launches Verified Document Engine 3.0 to Eliminate "
        "Formatting Defects in Regulated Enterprise Reporting",
        level=0,
    )
    doc.add_paragraph(
        "New page-aware layout intelligence, offline ECMA-376 XSD validation, and automated "
        "visual sign-off bundles cut financial and clinical document review cycles by 78%",
        style="Subtitle",
    )

    # Dateline lead paragraph
    p_lead = doc.add_paragraph(style="Body")
    r_dl = p_lead.add_run("SAN FRANCISCO, CA — November 30, 2026 — ")
    r_dl.bold = True
    p_lead.add_run(
        "Solstice Cloud, Inc. today announced the general availability of Verified Document "
        "Engine 3.0, an enterprise document automation platform built on page-aware OOXML "
        "authoring. Engineered for banks, biopharma sponsors, and global advisory firms, "
        "Version 3.0 combines pre-save typography metrics, declarative YAML specifications, "
        "and 30 offline ISO/IEC 29500 XSD schemas so every generated Microsoft Word file "
        "opens cleanly with zero repair prompts or overflow."
    )

    doc.add_paragraph(
        "Historically, engineering teams generating complex Word contracts and board packets "
        "faced brittle XML manipulation and hours of manual post-export formatting fixes. "
        "Verified Document Engine 3.0 resolves these bottlenecks by exposing exact section "
        "content geometry, enforcing repeating multi-page table headers, and producing "
        "automated visual contact sheets directly inside continuous integration pipelines.",
        style="Body",
    )

    doc.add_paragraph(
        '"Regulated enterprises cannot afford a broken table or corrupted XML part twenty '
        "minutes before a board meeting or FDA submission. Version 3.0 brings compiler-grade "
        "verification to Microsoft Word deliverables so teams ship crisp documents on the "
        'first build." — Nadia Kapoor, Chief Executive Officer, Solstice Cloud',
        style="Quote",
    )

    p_hl = doc.add_paragraph()
    p_hl.paragraph_format.space_before = Pt(3)
    p_hl.paragraph_format.space_after = Pt(3)
    p_hl.paragraph_format.keep_with_next = True
    r_hl = p_hl.add_run("Key Capabilities in Version 3.0:")
    r_hl.bold = True
    r_hl.font.color.rgb = primary

    for label, detail in (
        (
            "Page-Aware Layout & Design Tokens: ",
            "Synchronizes corporate palettes, typography, and theme1.xml across mixed portrait, "
            "landscape, A4, Legal, and Tabloid sections.",
        ),
        (
            "Offline ECMA-376 XSD & Round-Trip Gate: ",
            "Validates WordprocessingML, DrawingML, and OPC packaging in air-gapped environments.",
        ),
        (
            "Visual Review Bundles: ",
            "Generates headless PDF renders, labeled contact sheets, and SARIF lint reports.",
        ),
    ):
        pb = doc.add_paragraph(style="List Bullet")
        pb.paragraph_format.space_after = Pt(2)
        rb1 = pb.add_run(label)
        rb1.bold = True
        pb.add_run(detail)

    doc.add_paragraph(
        '"Moving our 40 quarterly compliance packs onto Verified Document Engine 3.0 eliminated '
        "every formatting escalation and reduced our legal QA turnaround from four days to "
        'three hours." — Henrik Lindholm, SVP of Operations, Nordic Capital Partners',
        style="Quote",
    )

    p_avail = doc.add_paragraph(style="Body")
    p_avail.add_run(
        "Availability: Verified Document Engine 3.0 is available immediately. "
        "Explore live architecture benchmarks and download the press kit at "
    )
    p_avail.add_hyperlink(
        "https://solstice-cloud.example/press/v3", "solstice-cloud.example/press/v3", bold=True
    )
    p_avail.add_run(".")

    add_divider(doc, tokens=NEWSWIRE_INK, thickness_pt=0.75, space_before=Pt(4), space_after=Pt(4))

    p_about = doc.add_paragraph(style="Body")
    r_ab = p_about.add_run("About Solstice Cloud: ")
    r_ab.bold = True
    p_about.add_run(
        "Solstice Cloud builds verifiable document automation infrastructure trusted by over "
        "350 financial, healthcare, and legal organizations across North America, Europe, and APAC."
    )

    p_end = doc.add_paragraph("###")
    p_end.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_end.paragraph_format.space_before = Pt(2)
    p_end.paragraph_format.space_after = Pt(4)
    p_end.runs[0].bold = True

    add_styled_table(
        doc,
        headers=("Media Contact", "Investor Relations", "Press Assets"),
        rows=[
            (
                "Hannah Brooks, VP Comms\npress@solstice-cloud.example\n+1 (415) 555-0142",
                "David Park, Head of IR\nir@solstice-cloud.example\n+1 (415) 555-0177",
                "High-Res Logos & Product Shots\nsolstice-cloud.example/media",
            )
        ],
        tokens=NEWSWIRE_INK,
        col_ratios=[1.1, 1.1, 1.1],
        font_size_pt=8.5,
        compact=True,
    )

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
