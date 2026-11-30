"""Stress test 99: end-to-end kitchen sink combining every Phase 2–8 surface in one document."""

from __future__ import annotations

import io

from _util import ensure_repo_on_path, make_jpeg_bytes, make_png_bytes, save_standalone

ensure_repo_on_path()

from power_docx import Document, PageSize, validate_document  # noqa: E402
from power_docx.design import DesignTokens  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT  # noqa: E402
from power_docx.shared import Inches, RGBColor  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "Stress 99 — Kitchen Sink"
    doc.core_properties.author = "power-docx Stress Suite"
    doc.core_properties.subject = "All Phase 2-8 surfaces combined"
    doc.settings.odd_and_even_pages_header_footer = True

    # Apply corporate design tokens (styles + word/theme/theme1.xml)
    tokens = DesignTokens.from_preset("corporate_navy")
    tokens.apply_to(doc)

    # Section 0: Portrait Letter with cover + odd/even headers and footer table
    s0 = doc.sections[0]
    s0.set_page_size(PageSize.LETTER).set_margins(all=Inches(1.0))
    s0.different_first_page_header_footer = True
    s0.first_page_header.paragraphs[0].text = "power-docx Kitchen Sink"
    s0.header.paragraphs[0].text = "Kitchen Sink — Odd Header"
    s0.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    s0.even_page_header.paragraphs[0].text = "Kitchen Sink — Even Header"
    ftr_tbl = s0.footer.add_table(rows=1, cols=2, width=s0.content_width)
    ftr_tbl.cell(0, 0).text = "Phases 2–8 Combined"
    ftr_tbl.cell(0, 1).text = "Schema & Round-Trip Verified"

    doc.add_heading("power-docx Kitchen Sink Showcase", level=0)
    doc.add_paragraph(
        "Exercises page geometry, styles, themes, tables, images, tabs, comments, "
        "measurement, linting, and OOXML schema validation together.",
        style="Subtitle",
    )

    doc.add_heading("1. Rich Text, Tabs & Review Comments", level=1, keep_with_next=True)
    p = doc.add_paragraph("Lead-in text with ", style="Body")
    r_emph = p.add_run("accent highlight")
    r_emph.bold = True
    r_emph.font.color.rgb = RGBColor(0x0F, 0x76, 0x6E)
    p.add_run("\tAligned Right Tab")
    p.paragraph_format.tab_stops.add_tab_stop(  # type: ignore[reportUnknownMemberType]
        s0.content_width, WD_TAB_ALIGNMENT.RIGHT
    )
    doc.add_comment(
        r_emph, text="Anchor comment in kitchen sink.", author="Reviewer", initials="RV"
    )

    doc.add_paragraph("Key pull quote styled via DesignTokens.", style="Quote")
    doc.add_paragraph("doc.validate()  # XSD + round-trip + lint", style="Code")
    doc.add_paragraph("Bulleted item one", style="List Bullet")
    doc.add_paragraph("Numbered item one", style="List Number")

    doc.add_heading("2. Merged Repeating-Header Table & Media", level=1, keep_with_next=True)
    tbl = doc.add_table(rows=3, cols=3, style="Table Grid", col_ratios=[1.2, 2.4, 1.4])
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.rows[0].is_header = True
    for row in tbl.rows:
        row.cant_split = True
    for idx, heading in enumerate(("Phase", "Feature Surface", "Status")):
        cell = tbl.rows[0].cells[idx]
        cell.text = heading
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    tbl.cell(1, 0).text = "Phases 2–4"
    tbl.cell(1, 1).text = "ContentBox, lint/tidy, Pillow metrics & pagination"
    tbl.cell(1, 2).text = "Pass"
    merged = tbl.cell(2, 0).merge(tbl.cell(2, 1))
    merged.text = "Phases 5–8: Compose, Design/Theme, Render/Review, XSD Validation"
    tbl.cell(2, 2).text = "Pass"

    doc.add_picture(
        io.BytesIO(make_png_bytes(1100, 340)), fit_to_width=True, max_height=Inches(2.4)
    )
    doc.add_paragraph("Figure 1: Column-safe PNG figure.", style="Caption")

    # Section 1: Unlinked A4 landscape section with wide JPEG and wide table
    s1 = doc.add_landscape_section(link_headers_and_footers=False)
    s1.set_page_size(PageSize.A4, orientation=s1.orientation).set_margins(all=Inches(0.85))
    s1.different_first_page_header_footer = False
    s1.header.paragraphs[0].text = "Landscape Appendix"
    s1.footer.paragraphs[0].text = "A4 Landscape Footer"

    doc.add_heading("3. Landscape Appendix", level=1, keep_with_next=True)
    doc.add_picture(
        io.BytesIO(make_jpeg_bytes(1200, 300)),
        max_width=s1.content_width,
        max_height=Inches(2.2),
    )
    wide_tbl = doc.add_table(
        rows=2,
        cols=5,
        style="Table Grid",
        width=s1.content_width,
        col_ratios=[1, 2, 1, 1, 1],
    )
    wide_tbl.rows[0].is_header = True
    for row in wide_tbl.rows:
        row.cant_split = True
    for col_idx, name in enumerate(("Col 1", "Col 2", "Col 3", "Col 4", "Col 5")):
        wide_tbl.cell(0, col_idx).text = name
        wide_tbl.cell(1, col_idx).text = f"Data {col_idx + 1}"

    doc.apply_pagination_defaults(keep_table_rows_together=True)

    # Confirm measurement + validation pass cleanly before returning
    est = doc.estimate_pages(warn=False)
    assert est.page_count >= 2
    assert validate_document(doc).is_valid
    return doc


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
