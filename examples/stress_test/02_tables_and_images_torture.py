"""Stress test 02 (Phases 2 & 4): complex tables (merges/nested/headers) and column-safe images."""

from __future__ import annotations

import io

from _util import ensure_repo_on_path, make_jpeg_bytes, make_png_bytes, save_standalone

ensure_repo_on_path()

from power_docx import Document, PageSize  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT  # noqa: E402
from power_docx.shared import Inches  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "Stress 02 — Tables and Images"
    doc.sections[0].set_page_size(PageSize.LETTER).set_margins(all=Inches(1.0))

    doc.add_heading("1. Column-Fitted Table with Horizontal & Vertical Merges", level=1)
    tbl = doc.add_table(rows=5, cols=4, style="Table Grid", col_ratios=[1.2, 2.0, 1.4, 1.4])
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.rows[0].is_header = True
    for row in tbl.rows:
        row.cant_split = True

    for idx, heading in enumerate(("Group", "Detail", "Q3", "Q4")):
        cell = tbl.rows[0].cells[idx]
        cell.text = heading
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        for run in cell.paragraphs[0].runs:
            run.bold = True

    # Vertical merge in col 0 across rows 1..2
    tbl.cell(1, 0).merge(tbl.cell(2, 0))
    tbl.cell(1, 0).text = "Core Platform"
    tbl.cell(1, 1).text = "API Gateway"
    tbl.cell(1, 2).text = "42 ms"
    tbl.cell(1, 3).text = "38 ms"
    tbl.cell(2, 1).text = "Worker Queue"
    tbl.cell(2, 2).text = "18 ms"
    tbl.cell(2, 3).text = "15 ms"

    # Horizontal merge across cols 1..3 on row 3
    tbl.cell(3, 0).text = "Note"
    merged = tbl.cell(3, 1).merge(tbl.cell(3, 3))
    merged.text = "Merged summary banner spanning columns 2 through 4."

    # Nested table inside row 4 col 1
    tbl.cell(4, 0).text = "Nested"
    nested_host = tbl.cell(4, 1)
    nested_host.text = "Inner breakdown:"
    nested = nested_host.add_table(rows=2, cols=2)
    nested.style = "Table Grid"
    nested.fit_to_width(Inches(1.9))
    nested.cell(0, 0).text = "Key"
    nested.cell(0, 1).text = "Val"
    nested.cell(1, 0).text = "A"
    nested.cell(1, 1).text = "100%"
    tbl.cell(4, 2).text = "OK"
    tbl.cell(4, 3).text = "OK"

    doc.add_heading("2. Explicit col_widths & set_column_widths", level=1)
    tbl2 = doc.add_table(
        rows=2,
        cols=3,
        style="Table Grid",
        col_widths=[Inches(1.5), Inches(3.0), Inches(2.0)],
    )
    tbl2.cell(0, 0).text = "Code"
    tbl2.cell(0, 1).text = "Description"
    tbl2.cell(0, 2).text = "Owner"
    tbl2.cell(1, 0).text = "DOCX-01"
    tbl2.cell(1, 1).text = "Exact twips cell widths matching tblGrid"
    tbl2.cell(1, 2).text = "Core"
    tbl2.fit_to_width(doc.content_width)

    doc.add_heading("3. Column-Safe PNG, JPEG, and Run-Level Images", level=1)
    wide_png = make_png_bytes(1600, 500)
    shape1 = doc.add_picture(io.BytesIO(wide_png), fit_to_width=True)
    assert shape1.width <= doc.content_width

    jpeg = make_jpeg_bytes(1200, 480)
    shape2 = doc.add_picture(
        io.BytesIO(jpeg), max_width=Inches(4.5), max_height=Inches(2.0)
    )
    assert shape2.width <= Inches(4.5)
    assert shape2.height <= Inches(2.0)

    p_inline = doc.add_paragraph("Inline icon inside run: ")
    shape3 = p_inline.add_run().add_picture(
        io.BytesIO(make_png_bytes(300, 300)), max_width=Inches(0.75)
    )
    shape3.fit_to(max_width=Inches(0.6), max_height=Inches(0.6))
    p_inline.add_run(" followed by trailing text.")

    doc.apply_pagination_defaults(keep_table_rows_together=True)
    return doc


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
