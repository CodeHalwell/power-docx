"""05 — Technical Research Whitepaper (article recipe, continuous section, labeled chart)."""

from __future__ import annotations

import io

from _brands import RESEARCH_BURGUNDY
from _common import (
    add_callout_box,
    add_footer_with_page_numbers,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    make_dual_line_chart_png,
    save_standalone,
)

ensure_repo_on_path()

from power_docx.design import article  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from power_docx.layout import PageSize  # noqa: E402
from power_docx.shared import Inches  # noqa: E402
from power_docx.text.measurement import measure_text  # noqa: E402


def build() -> DocumentObject:
    doc = article(
        title="Page-Aware Programmatic Authoring for Flow-Layout Word Documents",
        subtitle="Combining Pre-Save Font Metrics, Structural Linting, and Offline OOXML XSD Gates",
        authors=("Dr. Elena Rostova", "Marcus Chen"),
        date="November 2026",
        abstract=(
            "Programmatic generation of Microsoft Word (.docx) documents by software "
            "pipelines and coding agents frequently suffers from column overflow, orphan "
            "headings, and subtle ISO/IEC 29500 schema violations that trigger Word's "
            "recovery prompt. We evaluate a layered architecture combining section-aware "
            "ContentBox geometry, Pillow font-metric estimation, static linting, and "
            "offline ECMA-376 XSD validation across 250 synthetic and real-world documents."
        ),
        keywords=("OOXML", "WordprocessingML", "Page-Aware Layout", "XSD Validation", "Agents"),
        sections=[
            (
                "1. Introduction",
                [
                    "Unlike slide decks—which expose a fixed two-dimensional canvas—word "
                    "processing documents flow dynamically across pages whose printable "
                    "column width depends on per-section page size, margins, and gutter.",
                    "By exposing read-only ContentBox geometry and column-fitted table and "
                    "media helpers directly on the document model, authors eliminate raw "
                    "EMU arithmetic and maintain consistent visual alignment across mixed "
                    "portrait and landscape sections.",
                ],
            ),
        ],
        tokens=RESEARCH_BURGUNDY,
        page_size=PageSize.LETTER,
    )

    add_footer_with_page_numbers(
        doc.sections[0],
        "Rostova & Chen (2026) — Page-Aware Programmatic OOXML Authoring",
        tokens=RESEARCH_BURGUNDY,
    )

    # Insert a continuous section break before the empirical evaluation
    cont = doc.add_continuous_section(link_headers_and_footers=True)
    assert cont.content_width == doc.sections[0].content_width

    doc.add_heading("2. Empirical Evaluation & Defect Reduction", level=1, keep_with_next=True)
    add_callout_box(
        doc,
        "Key Finding",
        "Enabling offline WML/DML/OPC XSD validation alongside Document.tidy() reduced "
        "Word repair prompts from 11.4% to 0.0% and layout overflow defects by 97.6%.",
        tokens=RESEARCH_BURGUNDY,
    )

    chart = make_dual_line_chart_png(
        series_a=[18.2, 14.5, 11.4, 6.2, 1.8, 0.4, 0.0],
        series_b=[42.0, 58.0, 74.5, 88.0, 95.2, 99.1, 100.0],
        tokens=RESEARCH_BURGUNDY,
        x_labels=["Baseline", "Ph 2", "Ph 3", "Ph 4", "Ph 6", "Ph 7", "Ph 8"],
        label_a="Defect Rate (%)",
        label_b="Gate Pass Rate (%)",
        title="Automated Quality Gate Pass Rate vs. Layout Defect Rate",
        y_unit="Percentage (%)",
    )
    doc.add_picture(io.BytesIO(chart), fit_to_width=True, max_height=Inches(2.55))
    cap = doc.add_paragraph(
        "Figure 1: Defect rate decline (burgundy) vs. automated gate pass rate (blue) "
        "across architecture phases.",
        style="Caption",
    )
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_heading("3. Benchmark Summary", level=1, keep_with_next=True)
    add_styled_table(
        doc,
        headers=("Pipeline Configuration", "Overflow Rate", "Orphan Headings", "Repair Prompts"),
        rows=[
            ("Baseline raw XML builder", "28.4%", "34.0%", "11.4%"),
            ("+ Phase 2 ContentBox & fitted tables", "4.1%", "31.2%", "6.8%"),
            ("+ Phase 3–4 Lint, Tidy & Pagination", "0.2%", "0.4%", "2.1%"),
            ("+ Phase 8 Bundled ECMA-376 XSD Gate", "0.0%", "0.0%", "0.0%"),
        ],
        tokens=RESEARCH_BURGUNDY,
        col_ratios=[2.8, 1.2, 1.3, 1.2],
        right_align_cols={1, 2, 3},
        bold_last_row=True,
    )

    # Demonstrate pre-save measurement & page budget verification
    sample_p = doc.add_paragraph(
        "Pre-save line and page estimation uses local TrueType/OpenType metrics when "
        "available and flags all results with estimated=True so downstream callers treat "
        "flow projections as layout budgets rather than pixel-exact Word telemetry.",
        style="Body",
    )
    measured = measure_text(
        sample_p.text, doc.content_width, size_pt=11.0, font_family="Cambria", warn=False
    )
    assert measured.estimated is True
    assert sample_p.estimate_lines(warn=False).line_count >= 1

    doc.add_heading("References", level=1, keep_with_next=True)
    refs = [
        (
            "[1] ISO/IEC 29500-1:2016 — Information technology — Office Open XML File Formats — "
            "Part 1: Fundamentals. ",
            "https://www.iso.org/standard/71691.html",
            "iso.org/standard/71691",
        ),
        (
            "[2] ISO/IEC 29500-3:2015 — Markup Compatibility and Extensibility (MCE). ",
            "https://www.iso.org/standard/65466.html",
            "iso.org/standard/65466",
        ),
        (
            "[3] Unicode Consortium — UAX #14: Unicode Line Breaking Algorithm. ",
            "https://www.unicode.org/reports/tr14/",
            "unicode.org/reports/tr14",
        ),
    ]
    for citation, url, link_lbl in refs:
        p_ref = doc.add_paragraph(citation, style="Body")
        p_ref.add_hyperlink(url, link_lbl)
        p_ref.paragraph_format.left_indent = Inches(0.35)
        p_ref.paragraph_format.first_line_indent = Inches(-0.35)

    doc = finalize_and_validate(doc)
    assert doc.estimate_pages(warn=False).page_count >= 2
    return doc


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
