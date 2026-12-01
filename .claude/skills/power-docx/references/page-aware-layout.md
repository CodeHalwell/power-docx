# Page-Aware Layout

Word documents use **flow layout**: unlike PowerPoint's fixed canvas, content
reflows across pages based on each section's **text column** (`ContentBox` —
page dimensions minus margins and binding gutter) and pagination rules.

## 1. Inspect the active text column (`ContentBox`)

Every `Document` and `Section` exposes read-only geometry properties that never
mutate XML:

```python
from power_docx import ContentBox, Document, PageSize
from power_docx.shared import Inches

doc = Document()
# default.docx starts with US Letter and 1.25" L/R margins (6.0" column).
# Normalize explicitly with PageSize + set_margins:
sec = doc.sections[0]
sec.set_page_size(PageSize.LETTER).set_margins(all=Inches(1.0))

box = doc.content_box          # active (last) section's ContentBox
col_w = doc.content_width      # 6.5" (Emu)
col_h = doc.content_height     # 9.0" (Emu)

# Derived layout helpers on ContentBox
half_w = box.fraction(0.5)
inner = box.inset(x=Inches(0.25))
fits = box.fits_width(Inches(6.0))
clamped_w, clamped_h = box.clamp_size(Inches(10.0), Inches(5.0))

# Standalone calculation without a Document
a4_box = ContentBox.from_page(PageSize.A4.width, PageSize.A4.height, margins=Inches(1.0))
```

### Standard `PageSize` presets

| Preset | Portrait size | With `1.0"` margins | With `0.75"` margins |
|---|---|---|---|
| `PageSize.LETTER` | `8.5" x 11.0"` | `6.5" x 9.0"` | `7.0" x 9.5"` |
| `PageSize.LETTER.landscape` | `11.0" x 8.5"` | `9.0" x 6.5"` | `9.5" x 7.0"` |
| `PageSize.A4` | `210 mm x 297 mm` | `159.2 mm x 246.2 mm` | `171.9 mm x 258.9 mm` |
| `PageSize.A4.landscape` | `297 mm x 210 mm` | `246.2 mm x 159.2 mm` | `258.9 mm x 171.9 mm` |
| `PageSize.LEGAL` | `8.5" x 14.0"` | `6.5" x 12.0"` | `7.0" x 12.5"` |
| `PageSize.TABLOID` | `11.0" x 17.0"` | `9.0" x 15.0"` | `9.5" x 15.5"` |
| `PageSize.EXECUTIVE` | `7.25" x 10.5"` | `5.25" x 8.5"` | `5.75" x 9.0"` |
| `PageSize.A3` / `PageSize.A5` | `297x420` / `148x210 mm` | — | — |

You can also resolve presets by name via `PageSize.from_name("A4")` or pass a
string directly to `section.set_page_size("A4")`.

## 2. Size tables strictly to the text column

Pass `col_ratios` (or `col_widths` / `width`) directly to `doc.add_table(...)`,
or call `table.fit_to_width(doc.content_width)` on an existing table. These
helpers set `table.autofit = False`, update `<w:tblGrid>`, update every cell's
`<w:tcW>` (including merged spans), and update `<w:tblW>` using exact integer
twip apportionment so widths round-trip with zero drift:

```python
from power_docx import Document
from power_docx.shared import Inches

doc = Document()
doc.sections[0].set_margins(all=Inches(1.0))

# Proportional columns summing exactly to doc.content_width (6.5")
table = doc.add_table(rows=2, cols=3, style="Table Grid", col_ratios=[1, 2, 1])

# Or compute widths explicitly via ContentBox / distribute_widths
widths = doc.content_box.column_widths([1, 3, 2], align_twips=True)
table2 = doc.add_table(rows=2, cols=3, style="Table Grid", col_widths=widths)

# Shrink an overflowing table back into the column while preserving proportions
table2.fit_to_width(doc.content_width)
```

For wide tables with 6+ columns, switch to a **landscape section** in one call:

```python
from power_docx import Document

doc = Document()
wide = doc.add_landscape_section(link_headers_and_footers=False)
wide_table = doc.add_table(rows=2, cols=6, style="Table Grid", col_ratios=[1, 1, 1, 2, 2, 2])
```

## 3. Clamp images to the text column

Pass `fit_to_width=True` to clamp oversized images proportionally to
`doc.content_width` without upscaling small images, or pass explicit
`max_width` / `max_height` bounds:

```python
from power_docx import Document
from power_docx.shared import Inches

doc = Document()
doc.add_picture("chart.png", fit_to_width=True)
doc.add_picture("tall-diagram.png", fit_to_width=True, max_height=Inches(5.0))
```

## 4. Pagination hygiene

Apply these rules globally on your styles so Word lays out pages cleanly:

- **No orphan headings:** Set `keep_with_next = True` on `Heading 1`–`Heading 3`
  and on figure/table lead-in paragraphs.
- **No single-line widows/orphans:** Set `widow_control = True` on `Normal` and
  body text styles.
- **Keep short callouts/blocks intact:** Set `keep_together = True` on callout
  boxes, quotes, and code blocks so they don't split awkwardly across a page
  boundary.
- **Deliberate chapter starts (avoid blank pages):** Always prefer
  `doc.add_heading("Chapter 2", level=1, page_break_before=True)` or
  `doc.add_page_break(before=paragraph)` over a standalone `doc.add_page_break()`.
  When preceding content ends right near the bottom margin, a standalone break
  paragraph wraps onto a fresh page and immediately breaks again, emitting an
  empty blank page.
- **Prevent mid-row table splits and repeat headers:** Set `row.cant_split = True`
  and `table.rows[0].is_header = True`, or apply defaults across the whole
  document with `doc.apply_pagination_defaults(keep_table_rows_together=True)`.
- **Estimate before saving:** Call `paragraph.estimate_lines()` and
  `doc.estimate_pages()` (see `references/measurement.md`) to inspect wrapped
  line counts and page flow (always flagged `estimated=True`).

```python
from power_docx import Document

doc = Document()
doc.styles["Normal"].paragraph_format.widow_control = True
for level in (1, 2, 3):
    doc.styles[f"Heading {level}"].paragraph_format.keep_with_next = True
doc.apply_pagination_defaults(keep_table_rows_together=True)
page_est = doc.estimate_pages()
```

## 5. Lint, tidy, validate, and visually inspect

Before declaring a generated `.docx` done, run `doc.lint()` / `doc.tidy()`,
verify offline ECMA-376 XSD + round-trip via `doc.validate()`, and render PNG
previews (`power-docx review`) when LibreOffice/Poppler are available:

```python
from io import BytesIO
from power_docx import Document

def verify_round_trip(doc) -> Document:
    doc.tidy()
    assert doc.lint().is_clean
    assert doc.validate().is_valid
    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    return Document(buf)
```
