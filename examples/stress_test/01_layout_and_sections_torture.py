"""Stress test 01 (Phase 2): PageSize presets, margins, gutter, orientations, headers/footers."""

from __future__ import annotations

from _util import ensure_repo_on_path, save_standalone

ensure_repo_on_path()

from power_docx import Document, PageSize  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.section import WD_ORIENT  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from power_docx.shared import Inches  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "Stress 01 — Layout and Sections"
    doc.settings.odd_and_even_pages_header_footer = True

    # Section 0: Letter portrait with gutter and primary/first/even headers & footers
    s0 = doc.sections[0]
    s0.set_page_size(PageSize.LETTER).set_margins(
        top=Inches(0.9), right=Inches(0.85), bottom=Inches(0.9), left=Inches(0.85)
    )
    s0.gutter = Inches(0.25)
    assert s0.content_box.width > Inches(6.0)
    s0.different_first_page_header_footer = True
    s0.first_page_header.paragraphs[0].text = "Cover Page Header"
    s0.header.paragraphs[0].text = "Odd Running Header — Letter Portrait"
    s0.even_page_header.paragraphs[0].text = "Even Running Header — Letter Portrait"
    hdr_tbl = s0.footer.add_table(rows=1, cols=2, width=s0.content_width)
    hdr_tbl.cell(0, 0).text = "Section 1"
    hdr_tbl.cell(0, 1).text = "Gutter 0.25in"

    doc.add_heading("Section 1: Letter Portrait with Gutter", level=1, keep_with_next=True)
    doc.add_paragraph(
        f"Content box: {s0.content_box.width.inches:.2f}in x {s0.content_box.height.inches:.2f}in."
    )

    # Section 1: Continuous section on same page
    s1 = doc.add_continuous_section(link_headers_and_footers=True)
    assert s1.header.is_linked_to_previous is True
    doc.add_heading("Section 2: Continuous Section", level=2, keep_with_next=True)
    doc.add_paragraph("Continuous section shares header/footer with Section 1.")

    # Section 2: Landscape A4 with unlinked headers & footers
    s2 = doc.add_landscape_section(link_headers_and_footers=False)
    s2.set_page_size(PageSize.A4, orientation=WD_ORIENT.LANDSCAPE).set_margins(all=Inches(0.75))
    s2.different_first_page_header_footer = False
    s2.header.paragraphs[0].text = "A4 Landscape — Unlinked Header"
    s2.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    s2.footer.paragraphs[0].text = "A4 Landscape Footer"
    assert s2.orientation == WD_ORIENT.LANDSCAPE
    assert s2.content_width > Inches(9.5)

    doc.add_heading("Section 3: A4 Landscape", level=1, keep_with_next=True)
    doc.add_paragraph(
        f"Landscape content width: {s2.content_width.inches:.2f}in."
    )

    # Section 3: Legal portrait + Executive + Tabloid orientation checks
    for label, preset in (
        ("Legal", PageSize.LEGAL),
        ("Executive", PageSize.EXECUTIVE),
        ("A3", PageSize.A3),
        ("Tabloid", PageSize.TABLOID),
    ):
        sec = doc.add_portrait_section(link_headers_and_footers=False)
        sec.set_page_size(preset).set_margins(all=Inches(1.0))
        sec.header.paragraphs[0].text = f"{label} Portrait Header"
        doc.add_heading(f"Section: {label} Portrait", level=1, keep_with_next=True)
        doc.add_paragraph(
            f"{label} usable column: {sec.content_width.inches:.2f}in x "
            f"{sec.content_height.inches:.2f}in."
        )

    doc.apply_pagination_defaults()
    return doc


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
