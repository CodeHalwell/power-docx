"""Stress test 04 (Phase 4): text measurement, multilingual wrapping, and pagination controls."""

from __future__ import annotations

from _util import ensure_repo_on_path, save_standalone

ensure_repo_on_path()

from power_docx import Document, PageSize  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.shared import Inches  # noqa: E402
from power_docx.text.measurement import TextFitter, measure_text, truncate_text  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "Stress 04 — Measurement and Pagination"
    doc.sections[0].set_page_size(PageSize.LETTER).set_margins(all=Inches(1.0))
    col_w = doc.content_width

    samples = [
        (
            "English prose",
            "Page-aware authoring measures paragraph wrapping before saving so agents can "
            "balance sections, avoid awkward orphan headings, and estimate page budgets.",
        ),
        (
            "Multilingual & CJK",
            "日本語の文章と中文排版テスト以及한국어 텍스트 — mixed with English words "
            "and accents (café, naïve, résumé, Zürich) inside one paragraph.",
        ),
        (
            "Long URL & tokens",
            "Reference: https://codehalwell.github.io/power-docx/user/measurement.html?"
            "section=text-fitter&token=averylongunbrokenidentifierwithoutspaces1234567890",
        ),
    ]

    doc.add_heading("1. Line-Wrap & Measurement Verification", level=1, keep_with_next=True)

    fitter = TextFitter(col_w)
    for label, text in samples:
        doc.add_heading(label, level=2, keep_with_next=True)
        measured = measure_text(text, col_w, size_pt=11, font_family="Calibri", warn=False)
        assert measured.estimated is True
        assert measured.line_count >= 1

        wrapped = fitter.wrap_lines(text, 11.0)
        assert wrapped is not None
        assert len(wrapped) >= 1

        preview = truncate_text(text, Inches(3.5), max_lines=1, size_pt=10, warn=False)
        assert len(preview) > 0

        p = doc.add_paragraph(text)
        p.set_pagination(widow_control=True, keep_together=True)
        line_est = p.estimate_lines(warn=False)
        assert line_est.estimated is True
        assert line_est.line_count >= 1

    # Explicit page break and page_break_before heading
    doc.add_page_break()
    h_p2 = doc.add_heading("2. Page-Break & Table Row Pagination", level=1, keep_with_next=True)
    assert h_p2.paragraph_format.keep_with_next is True

    tbl = doc.add_table(rows=6, cols=3, style="Table Grid", col_ratios=[1, 3, 1])
    tbl.rows[0].is_header = True
    tbl.cell(0, 0).text = "Item"
    tbl.cell(0, 1).text = "Measured Description"
    tbl.cell(0, 2).text = "Lines"
    for row_idx in range(1, 6):
        row = tbl.rows[row_idx]
        row.cant_split = True
        row.cells[0].text = f"Row {row_idx}"
        desc_p = row.cells[1].paragraphs[0]
        desc_p.text = (
            f"Sample cell copy #{row_idx} designed to wrap naturally inside a 3.9in table column."
        )
        est = desc_p.estimate_lines(warn=False)
        row.cells[2].text = str(est.line_count)

    doc.add_heading(
        "3. Forced New Page Heading", level=1, keep_with_next=True, page_break_before=True
    )
    doc.add_paragraph("Placed cleanly at the top of a new page via page_break_before=True.")

    doc.apply_pagination_defaults(keep_table_rows_together=True)

    page_est = doc.estimate_pages(warn=False)
    assert page_est.estimated is True
    assert page_est.page_count >= 3
    return doc


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
