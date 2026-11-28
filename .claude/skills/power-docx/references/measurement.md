# Text Measurement, Font Registry, and Pagination

Use the Phase 4 measurement engine to measure text wrapping, estimate paragraph
line counts, and estimate whole-document pagination before saving. All
measurement and estimation helpers are **strictly read-only** (never mutate XML
or create missing parts), and all line/page estimates carry `estimated=True`.

## 1. Font registry (`power_docx.text.fonts`)

Check whether fonts are installed, register bundled font directories or
explicit family aliases, or set `POWER_DOCX_FONT_DIRS`:

```python
from power_docx import (
    font_is_installed,
    register_font_dir,
    register_font_family,
)
from power_docx.text.fonts import (
    clear_registered_fonts,
    find_font_file,
    installed_font_families,
)

# Inspect installed families on this machine
families = installed_font_families()
has_dejavu = font_is_installed("DejaVu Sans")
font_path = find_font_file("DejaVu Sans", bold=True)

# Register bundled project fonts (or set POWER_DOCX_FONT_DIRS env var)
register_font_dir("assets/fonts")
register_font_family(
    "Brand Sans",
    regular="assets/fonts/Inter-Regular.ttf",
    bold="assets/fonts/Inter-Bold.ttf",
    weights={"medium": "assets/fonts/Inter-Medium.ttf"},
)
clear_registered_fonts()
```

## 2. Measure wrapped text directly (`measure_text`, `truncate_text`, `TextFitter`)

```python
from power_docx import FontMetricsWarning, FontNotFoundError, measure_text
from power_docx.enum.text import WD_LINE_SPACING
from power_docx.shared import Inches, Pt
from power_docx.text import TextFitter, truncate_text

m = measure_text(
    "Quarterly revenue grew 24% across all operating regions.",
    Inches(6.0),
    size_pt=Pt(11),
    font_family="DejaVu Sans",
    line_spacing_rule=WD_LINE_SPACING.SINGLE,
)
print(m.line_count, m.lines, m.height.pt, m.used_fallback)

# Strict mode: raise FontNotFoundError instead of falling back to Pillow defaults
strict_m = measure_text("Exact metrics", Inches(4.0), font_family="DejaVu Sans", strict=True)

# Truncate to max lines or find best-fit point size for a fixed box/cell
label = truncate_text("Very long table header label", Inches(1.5), max_lines=1, size_pt=10)
best_pt = TextFitter.best_fit_font_size(
    "Header Title", Inches(3.0), Inches(0.5), max_size=24, min_size=8, max_lines=1
)
```

When an explicitly requested font family is missing and `strict=False`,
`measure_text` emits `FontMetricsWarning` and sets `used_fallback=True`
(`estimated=True`).

## 3. Estimate paragraph lines and document pages

```python
from power_docx import Document

doc = Document()
doc.add_heading("Executive Summary", level=1)
p = doc.add_paragraph("Long prose paragraph " * 20)

# Auto-detects section content width (or enclosing table cell width)
line_est = p.estimate_lines()
print(line_est.line_count, line_est.height.pt, line_est.estimated, line_est.used_fallback)

# Whole-document read-only pagination flow estimate (always estimated=True)
page_est = doc.estimate_pages()
print(page_est.page_count, page_est.total_lines, page_est.summary())
json_payload = page_est.to_json()
page1_blocks = page_est.blocks_on_page(1)
```

Pass `strict=True` to `estimate_lines()` / `estimate_pages()` to fail with
`FontNotFoundError` whenever a referenced font is not installed, or `warn=False`
to silence `FontMetricsWarning` while inspecting `.used_fallback` and
`.fallback_fonts`.

## 4. Pagination-aware knobs

Act on what the estimator reports using native OOXML pagination controls:

```python
from power_docx import Document

doc = Document()

# Keep headings attached to following body copy, or start on a fresh page
h1 = doc.add_heading("Chapter 1", level=1, keep_with_next=True)
h2 = doc.add_heading("Chapter 2", level=1, keep_with_next=True, page_break_before=True)

# Fluent pagination setter on any paragraph
p = doc.add_paragraph("Important callout paragraph.").set_pagination(
    widow_control=True,
    keep_together=True,
    keep_with_next=False,
)

# Deliberate page break without adding a blank paragraph
doc.add_page_break(before=p)

# Table row pagination controls (<w:cantSplit/> and repeating <w:tblHeader/>)
tbl = doc.add_table(rows=3, cols=2, style="Table Grid", col_ratios=[1, 2])
tbl.rows[0].is_header = True
for row in tbl.rows:
    row.cant_split = True

# One-call pagination defaults across the whole document
doc.apply_pagination_defaults(
    widow_control=True,
    keep_headings_with_next=True,
    keep_table_rows_together=True,
)
```
