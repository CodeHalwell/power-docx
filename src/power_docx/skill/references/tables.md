# Tables

## Creating a table that fits the text column

`doc.add_table(rows, cols, style=None)` defaults to `Normal Table` (no visible
borders). Pass `style="Table Grid"` and `col_ratios=[...]` (or `col_widths=[...]`)
so `power-docx` sets fixed layout (`table.autofit = False`), updates
`<w:tblGrid>`, updates every cell's `<w:tcW>` (including merged spans), and
updates `<w:tblW>` in exact integer twips:

```python
from power_docx import Document
from power_docx.enum.table import WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from power_docx.shared import Inches, Pt

doc = Document()
doc.sections[0].set_margins(all=Inches(1.0))  # 6.5" text column

table = doc.add_table(rows=1, cols=3, style="Table Grid", col_ratios=[1, 1, 2])
table.alignment = WD_TABLE_ALIGNMENT.CENTER

headers = ("Component", "Owner", "Status")
hdr_row = table.rows[0]
hdr_row.height = Pt(24)
hdr_row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST

for idx, title in enumerate(headers):
    cell = hdr_row.cells[idx]
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    run = cell.paragraphs[0].add_run(title)
    run.bold = True

records = [
    ("Parser", "Core", "Shipped"),
    ("Layout", "Agents", "Shipped"),
]
for record in records:
    row = table.add_row()  # automatically inherits grid column widths
    for idx, value in enumerate(record):
        cell = row.cells[idx]
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        cell.text = value

# Inspect or re-fit any existing table:
print(table.total_width, table.column_widths)
table.fit_to_width(doc.content_width)
```

## Accessing cells and building formatted cell content

- `table.cell(row_idx, col_idx)` returns a `_Cell`.
- Every `_Cell` is a `BlockItemContainer` (just like `Document`): it always
  starts with one empty paragraph at `cell.paragraphs[0]`.
- Assigning `cell.text = "..."` sets the text of `cell.paragraphs[0]` and
  removes any extra paragraphs/runs. To apply formatting, write into
  `cell.paragraphs[0].add_run(...)` instead of assigning `cell.text` after
  formatting.

```python
from power_docx import Document
from power_docx.enum.text import WD_ALIGN_PARAGRAPH
from power_docx.shared import Pt

doc = Document()
table = doc.add_table(rows=1, cols=2, style="Table Grid")

cell = table.cell(0, 1)
p = cell.paragraphs[0]
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
run = p.add_run("$1,250.00")
run.bold = True
run.font.size = Pt(10)
```

## Merging cells

`cell_a.merge(cell_b)` merges the rectangular span bounded by `cell_a` and
`cell_b` (either horizontally, vertically, or both). Text from merged cells is
concatenated with newlines unless cleared first.

```python
from power_docx import Document

doc = Document()
table = doc.add_table(rows=3, cols=3, style="Table Grid")

# Horizontal banner across row 0
banner = table.cell(0, 0).merge(table.cell(0, 2))
banner.text = "Regional Breakdown"

# Vertical merge down column 0 across rows 1 and 2
group = table.cell(1, 0).merge(table.cell(2, 0))
group.text = "EMEA"
```

## Cell padding and one-call publication styling

Use `table.set_cell_margins(...)` to write schema-ordered `<w:tblCellMar>`
(`top`, `left`, `bottom`, `right` before `<w:tblLook>`) so cell text never crowds
table borders, or use `power_docx.design.style_table()` for full borders,
header shading, zebra striping, repeating headers, and row split protection:

```python
from power_docx import Document
from power_docx.design import DesignTokens, style_table
from power_docx.shared import Pt

doc = Document()
table = doc.add_table(rows=3, cols=3, col_ratios=[1, 2, 1])
table.set_cell_margins(top=Pt(4), bottom=Pt(4), left=Pt(6), right=Pt(6))
style_table(table, tokens=DesignTokens.from_preset("corporate_navy"))
```

## Reading tables safely (merged cells & irregular rows)

When reading or styling tables with merged spans or omitted leading/trailing
grid columns:

- `cell.grid_span` tells you how many grid columns a cell spans.
- `row.grid_cols_before` and `row.grid_cols_after` report omitted grid columns
  at the start or end of a row.
- **`row.unique_cells`** returns each distinct physical `<w:tc>` cell in a row
  exactly once in document order, holding strong references so merged spans are
  never skipped due to ephemeral `lxml` proxy `id()` reuse:

```python
from power_docx import Document

doc = Document()
table = doc.add_table(rows=2, cols=4, style="Table Grid")
table.cell(0, 1).merge(table.cell(0, 3))
for cell in table.rows[0].unique_cells:
    print(cell.grid_span, cell.text)
```

> **Pitfall:** Avoid deduplicating cells with `id(cell._tc)` across repeated
> `row.cells[i]` lookups — Python may garbage-collect temporary proxies and
> reuse the same `id()` for a later cell. Always iterate `row.unique_cells` (or
> keep the `cell._tc` objects themselves in a `set`).

## Adding columns and nested tables

```python
from power_docx import Document
from power_docx.shared import Inches

doc = Document()
table = doc.add_table(rows=2, cols=2, style="Table Grid")

# Adding a column requires an explicit width
new_col = table.add_column(Inches(1.5))
for cell in new_col.cells:
    cell.width = Inches(1.5)

# Nested table inside a cell
inner = table.cell(1, 1).add_table(rows=2, cols=2)
inner.style = "Table Grid"
inner.cell(0, 0).text = "Nested"
```

## Tables inside headers, footers, and comments

Unlike `Document.add_table(rows, cols)` and `_Cell.add_table(rows, cols)`,
`_Header.add_table`, `_Footer.add_table`, and `Comment.add_table` require an
explicit `width` parameter:

```python
from power_docx import Document
from power_docx.shared import Inches

doc = Document()
hdr_table = doc.sections[0].header.add_table(rows=1, cols=2, width=Inches(6.0))
hdr_table.cell(0, 0).text = "Left Title"
hdr_table.cell(0, 1).text = "Right Date"
```
