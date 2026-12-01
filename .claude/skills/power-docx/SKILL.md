---
name: power-docx
description: Create, read, and update Microsoft Word (.docx) files from Python using power-docx — the actively-maintained fork of python-docx. Use this skill whenever the user wants to generate, inspect, mutate, or format Word documents programmatically with page-aware layout: ContentBox/PageSize geometry, column-safe pictures, column-fitted tables, managing styles and sections, adding headers/footers, and working with comments.
---

# power-docx

`power-docx` is the actively-maintained fork of `python-docx`, distributed on
PyPI as **`power-docx`** and imported as **`import power_docx`** (side-by-side
installable with upstream `python-docx`). When migrating older snippets, replace
`docx` with `power_docx` in imports.

## The headline: page-aware authoring

Unlike slides (fixed canvas), Word documents are **flow layout**. The "canvas"
for every section is its **text column** (`ContentBox`), computed directly from
the section's real page size, margins, and gutter without mutating XML:

```python
from power_docx import Document, PageSize
from power_docx.shared import Inches

doc = Document()
doc.sections[0].set_page_size(PageSize.LETTER).set_margins(all=Inches(1.0))

box = doc.content_box          # ContentBox(left=1.0", top=1.0", width=6.5", height=9.0")
col_w = doc.content_width      # 6.5" (Emu)
```

Use `doc.content_box`, `doc.content_width`, `doc.add_picture(..., fit_to_width=True)`,
`doc.add_table(..., col_ratios=[...])`, and section helpers (`add_landscape_section`,
`add_continuous_section`, `unlink_headers_and_footers`) instead of hand-rolling
EMU math. Read **`references/page-aware-layout.md`** before building
multi-section reports or data-driven documents.

## Cheat sheet (most common operations)

```python
from power_docx import Document, PageSize
from power_docx.enum.section import WD_ORIENT
from power_docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from power_docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from power_docx.shared import Inches, Pt, RGBColor

# --- open / create / save ---
doc = Document()                           # blank doc from bundled default.docx
doc = Document("existing.docx")            # open from path or binary file-like object
doc.save("output.docx")                    # save to path or binary file-like object

# --- core properties ---
doc.core_properties.title = "Quarterly Report"
doc.core_properties.author = "Analytics Team"

# --- page geometry (default.docx is 8.5" x 11" with 1.25" L/R margins -> 6.0" column) ---
section = doc.sections[0]
section.set_page_size(PageSize.LETTER).set_margins(all=Inches(1.0))
col_w = doc.content_width                  # 6.5"

# --- headings & paragraphs ---
doc.add_heading("Executive Summary", level=0)        # Title style
h1 = doc.add_heading("1. Overview", level=1)         # Heading 1
h1.paragraph_format.keep_with_next = True            # prevent orphan headings

p = doc.add_paragraph("Key findings include ")
r = p.add_run("24% YoY growth")
r.bold = True
r.font.color.rgb = RGBColor(0x1B, 0x4F, 0x72)
p.add_run(" across all regions.")

# --- lists (bullet style + independently restarted numbered lists) ---
doc.add_paragraph("First bullet", style="List Bullet")
doc.add_numbered_list(["Step one", "Step two"])      # restarts cleanly at 1.

# --- hyperlinks, page numbers & flush-right footer tab stops ---
p.add_hyperlink("https://example.com", "Docs", bold=True)
ftr_p = section.footer.paragraphs[0]
ftr_p.add_right_tab_stop(section.content_width)      # clears inherited Footer tabs
ftr_p.add_run("Confidential\t")
ftr_p.add_page_number()                              # "Page X of Y"

# --- page break (prefer page_break_before=True on headings to avoid blank pages) ---
doc.add_heading("2. Next Chapter", level=1, page_break_before=True)
# Or inline inside an existing paragraph:
p.add_run().add_break(WD_BREAK.PAGE)

# --- tables sized cleanly to the text column (fixed layout, exact twips) ---
table = doc.add_table(rows=1, cols=3, style="Table Grid", col_ratios=[1, 2, 2])
table.alignment = WD_TABLE_ALIGNMENT.CENTER
table.set_cell_margins(top=Pt(4), bottom=Pt(4), left=Pt(6), right=Pt(6))
for i, heading in enumerate(("Metric", "Actual", "Notes")):
    cell = table.rows[0].cells[i]
    cell.text = heading
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

row = table.add_row()                                # inherits grid column widths
for i, value in enumerate(("Revenue", "$4.2M", "Above forecast")):
    row.cells[i].text = value

# --- images clamped proportionally to the text column (never upscaled) ---
doc.add_picture("chart.png", fit_to_width=True)
doc.add_picture("diagram.png", max_width=Inches(5.0), max_height=Inches(4.0))

# --- headers & footers ---
header = section.header
header.paragraphs[0].text = "Quarterly Report — Confidential"
header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

# --- comments attached to a run ---
target_run = p.runs[1]
doc.add_comment(target_run, text="Verify against Q4 ledger.", author="Reviewer", initials="RV")

# --- traverse paragraphs and tables in document order ---
for block in doc.iter_inner_content():
    print(type(block).__name__)

# --- new landscape section (auto-swaps dimensions and unlinks header/footer) ---
landscape = doc.add_landscape_section(link_headers_and_footers=False)
landscape.header.paragraphs[0].text = "Wide Appendix"
landscape.set_orientation(WD_ORIENT.LANDSCAPE)       # idempotent

# --- measure & estimate lines/pages before save (read-only, estimated=True) ---
line_est = p.estimate_lines()                        # auto-uses section or table-cell width
page_est = doc.estimate_pages()                      # flow estimate across sections & tables
doc.apply_pagination_defaults(keep_table_rows_together=True)

# --- lint, auto-fix, and audit before save ---
report = doc.lint()                                  # TableTooWide, ImageTooWide, ...
if not report.is_clean:
    doc.tidy()                                       # safe auto-fixes
doc.lint_on_save = "raise"                           # optional save-time error gate
audit_report = doc.audit()                           # whole-document markdown/JSON health check

# --- or build declaratively from a JSON/YAML spec ---
from power_docx.compose import from_spec
spec_doc = from_spec({"design": "corporate_navy", "blocks": [{"type": "heading", "level": 1, "text": "Brief"}]})

# --- or start from design tokens, themes, visual components & recipes ---
from power_docx.design import DesignTokens, add_callout, add_divider, report as report_recipe, style_table
tokens = DesignTokens.from_seed("#1E40AF", harmony="analogous")
tokens.apply_to(doc)                                 # styles + word/theme/theme1.xml
add_divider(doc, tokens=tokens)
add_callout(doc, "Key takeaway.", title="Summary", tone="info", tokens=tokens)
style_table(table, tokens=tokens)
skeleton = report_recipe(title="Q4 Review", tokens=tokens)

# --- render to PDF/PNG and generate visual review bundles (optional LibreOffice/Poppler) ---
from power_docx.render import renderer_available
if renderer_available():
    page_pngs = doc.render_pages(out_dir="out/pages", dpi=150)
review_bundle = doc.review("out/review", render=False)  # or CLI: power-docx review file.docx

# --- offline OOXML XSD schema validation & round-trip check ---
val_report = doc.validate()                             # WML/DML/OPC XSD + round-trip + lint
assert val_report.is_valid
```

## House rules

1. **Always use unit helpers from `power_docx.shared`** — `Inches(...)`,
   `Cm(...)`, `Mm(...)`, `Pt(...)`, `Twips(...)`, `Emu(...)`. Never pass raw
   EMU integers directly.
2. **Always import `power_docx`, never `docx`.** The two packages can be
   installed side-by-side; importing `docx` hits upstream `python-docx` if it is
   present.
3. **Compute sizes from `doc.content_box` / `doc.content_width`.** Never
   hard-code a `6.5"` table or image without checking margins — the bundled
   `default.docx` template has **`1.25"` left and right margins**, leaving only
   **`6.0"`** of text column until you call `set_margins(...)`.
4. **Use column-safe helpers for tables and images.** Use
   `doc.add_table(..., col_ratios=[...])` / `table.fit_to_width(doc.content_width)`
   and `doc.add_picture(..., fit_to_width=True)` so content never spills into
   the margins.
5. **Run `doc.lint()` / `doc.tidy()` (or `audit(doc)`) before delivery.**
   Catch overflowing tables/images, broken style references, empty/orphan
   headings, and disabled widow control automatically (`power-docx lint` in CI).
6. **Use styles for document hierarchy, runs for inline emphasis.** Configure
   `Heading 1`–`Heading 3`, `Normal`, and custom paragraph styles once rather
   than repeating font/size/spacing on every paragraph.
7. **Keep headings attached to their body copy.** Set
   `paragraph_format.keep_with_next = True` on headings (and caption/intro
   lines) and `widow_control = True` on body paragraphs, or call
   `doc.apply_pagination_defaults()`.
8. **Never mutate XML on read.** Getter properties (`content_box`, `total_width`,
   `estimate_lines()`, `estimate_pages()`, `lint()`, `audit()`, formatting props)
   are pure reads; assigning `None` clears explicit overrides.
9. **Always verify schema validity and round-trip.** Run `doc.validate()` (or
   `validate_document(path)`) to verify the generated `.docx` passes bundled
   ECMA-376 WML/DML/OPC XSD validation, Word repair-trigger checks, and
   save → reopen → save round-trip fidelity cleanly.

## Common pitfalls and anti-patterns

| Pitfall | Why it bites | What to do instead |
|---|---|---|
| Assuming `6.5"` usable width on a fresh `Document()` | Default template is `8.5" x 11"` with **`1.25"`** left/right margins (`6.0"` text column) | Read `doc.content_width` / `section.content_box`, or call `section.set_margins(all=Inches(1.0))` |
| Setting only `table.columns[i].width` | Word ignores `<w:tblGrid>` column widths unless each cell's `<w:tcW>` is also set (and `table.autofit = False`) | Use `doc.add_table(..., col_ratios=[...])`, `table.set_column_widths([...])`, or `table.fit_to_width(doc.content_width)` |
| Assigning `paragraph.text = "..."` on a formatted paragraph | Replaces all existing runs and wipes character-level formatting | Mutate individual `run.text`, or call `paragraph.clear()` and rebuild with `add_run(...)` |
| Setting `section.orientation = WD_ORIENT.LANDSCAPE` alone | Word requires explicit swapped dimensions; setting `orientation` alone does not rotate the page | Use `section.set_orientation(WD_ORIENT.LANDSCAPE)` or `doc.add_landscape_section()` |
| Editing `section.header` on section 2+ without unlinking | `is_linked_to_previous` defaults to `True`, so edits overwrite the previous section's header | Pass `link_headers_and_footers=False` to `add_section()` / `add_landscape_section()`, or call `section.unlink_headers_and_footers()` |
| Calling `header.add_table(rows, cols)` without `width` | Unlike `Document.add_table`, `_Header.add_table`, `_Footer.add_table`, and `Comment.add_table` require a third `width` argument | Pass `width=section.content_width` |
| Using `doc.paragraphs` and `doc.tables` separately to reconstruct order | `doc.paragraphs` and `doc.tables` are separate flat lists and lose interleaving | Use `doc.iter_inner_content()` (or `section.iter_inner_content()` / `cell.iter_inner_content()`) |
| Checking `font.bold` expecting `True`/`False` | Tri-state OOXML property: `True`, `False`, or `None` (inherited from style) | Test explicitly (`is True`, `is False`, `is None`) |
| Passing `width` and `height` together to `add_picture` | Distorts image aspect ratio unless the ratio matches the source image | Pass only `width=...` OR `height=...`, or use `fit_to_width=True` / `max_width=...` / `max_height=...` |
| Calling `doc.add_table(...)` without a style | Default `Normal Table` has no visible borders | Pass `style="Table Grid"` or call `style_table(table, tokens=tokens)` |
| Inserting bare `doc.add_page_break()` after dense content | If content already reaches the bottom margin, the break paragraph wraps onto a new page and breaks again, creating an **empty blank page** | Use `doc.add_heading("...", page_break_before=True)` or `doc.add_page_break(before=p)` |
| Adding a right tab stop in a `Footer`/`Header` paragraph directly | `default.docx`'s `Footer`/`Header` style hardcodes `3.25"` center and `6.5"` right tabs, causing text collisions on wide/narrow margins | Call `p.add_right_tab_stop(section.content_width)` (clears inherited style tabs automatically) |
| Deduplicating merged cells with `id(cell._tc)` inside a loop | Ephemeral `lxml` proxies are freed between iterations and Python reuses their `id()`, silently skipping cells | Iterate `for cell in row.unique_cells:` (or store `cell._tc` elements directly in a `set`) |

## Topic references

Read the focused reference file for the subsystem you are working on:

- **`references/documents-and-sections.md`** — opening/saving, streams, core
  properties, settings, sections, `PageSize` presets, orientation flips,
  iterating body content in order.
- **`references/styles.md`** — built-in styles, paragraph/character/table/list
  styles, inheritance (`base_style`, `next_paragraph_style`), creating and
  deleting custom styles, latent styles.
- **`references/tables.md`** — creating column-fitted tables (`col_ratios`,
  `col_widths`, `fit_to_width`, `set_column_widths`), row heights, vertical
  alignment, cell merging, nested tables, irregular rows.
- **`references/text.md`** — paragraphs, runs, fonts, colors, paragraph
  formatting, spacing/indents, tab stops, hyperlinks, breaks, rendered page
  breaks.
- **`references/headers-and-footers.md`** — primary, first-page, and even-page
  headers/footers, `unlink_headers_and_footers()` / `link_headers_and_footers()`,
  distances, tables inside headers.
- **`references/comments.md`** — reading and adding Word review comments,
  attaching comments to single or multiple runs, multi-paragraph comment bodies.
- **`references/compose.md`** — declarative authoring with `from_spec()`,
  `from_json()`, `from_yaml()`, `SpecError.path` + did-you-mean hints, and
  `safe=True` path confinement.
- **`references/design.md`** — `DesignTokens` (dict/JSON/YAML/presets/seed
  harmony, color-blindness & WCAG contrast checks), token-to-style mapping
  (`Heading 1–3`, `Body`, `Caption`, `Quote`, `Code`), `doc.theme`
  (`theme1.xml`), and document recipes (`report`, `memo`, `letter`, `article`).
- **`references/images.md`** — column-safe `add_picture(..., fit_to_width=True)`,
  `max_width`/`max_height`, `InlineShape.fit_to()`, run-level images, supported
  formats.
- **`references/lint.md`** — `doc.lint()`, `doc.tidy()`, `audit(doc)`,
  `doc.lint_on_save`, JSON/SARIF output, and the `power-docx lint` CLI.
- **`references/measurement.md`** — font registry (`register_font_dir`,
  `register_font_family`, `POWER_DOCX_FONT_DIRS`), `measure_text`, `TextFitter`,
  `estimate_lines()`, `estimate_pages()`, and pagination controls.
- **`references/page-aware-layout.md`** — `ContentBox`, `PageSize`,
  `distribute_widths`, column-safe media and tables, pagination hygiene, and
  multi-section orientation management.
- **`references/render.md`** — headless rendering (`render_to_pdf`,
  `render_pages`, `make_contact_sheets`, `POWER_DOCX_SOFFICE`,
  `RendererUnavailable`) and `power-docx review` visual/audit review bundles.
- **`references/validation.md`** — offline OOXML XSD validation against bundled
  ECMA-376 schemas (`validate_document`, `doc.validate()`, `assert_schema_valid`,
  `iter_schema_violations`), Word repair-trigger checks, and `roundtrip_changes`.
