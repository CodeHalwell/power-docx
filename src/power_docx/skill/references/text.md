# Text, Paragraphs, Runs, and Formatting

Word separates **block-level** formatting (`Paragraph` / `ParagraphFormat`) from
**character-level** formatting (`Run` / `Font`). A paragraph contains one or
more runs (and optionally hyperlinks).

## Paragraphs and runs

```python
from power_docx import Document
from power_docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX, WD_UNDERLINE
from power_docx.shared import Pt, RGBColor

doc = Document()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT

r1 = p.add_run("Important: ")
r1.bold = True
r1.font.color.rgb = RGBColor(0xC0, 0x39, 0x2B)

r2 = p.add_run("review the updated SLA ")
r2.font.name = "Calibri"
r2.font.size = Pt(11)

r3 = p.add_run("before Friday")
r3.italic = True
r3.underline = WD_UNDERLINE.SINGLE
r3.font.highlight_color = WD_COLOR_INDEX.YELLOW
```

> **Pitfall:** Assigning `p.text = "new text"` replaces *all* runs in `p` with a
> single unformatted run, destroying any bold/italic/color runs. Edit `run.text`
> or call `p.clear()` and add runs explicitly instead.

### Inserting before an existing paragraph

```python
from power_docx import Document

doc = Document()
second = doc.add_paragraph("Second paragraph")
first = second.insert_paragraph_before("First paragraph", style="Normal")
```

## Tri-state properties

Most boolean formatting attributes (`bold`, `italic`, `all_caps`, `strike`,
`subscript`, `superscript`, `keep_with_next`, `keep_together`,
`widow_control`, `page_break_before`) are **tri-state**:

- `True` — explicitly turned on.
- `False` — explicitly turned off (overrides an inherited `True` from the style).
- `None` — inherited from the style hierarchy. Assign `None` to clear an
  explicit override.

## Paragraph spacing, indents, and pagination controls

```python
from power_docx import Document
from power_docx.enum.text import WD_LINE_SPACING
from power_docx.shared import Inches, Pt

doc = Document()
p = doc.add_paragraph("Well-spaced body paragraph.")
pf = p.paragraph_format

pf.space_before = Pt(0)
pf.space_after = Pt(6)
pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
pf.line_spacing = 1.15                # float -> multiple; Length (Pt(14)) -> exact/at-least
pf.left_indent = Inches(0.0)
pf.right_indent = Inches(0.0)
pf.first_line_indent = Inches(0.25)   # negative value creates a hanging indent

# Pagination controls
pf.widow_control = True               # avoid single orphan/widow lines across pages
pf.keep_together = True               # keep all lines of this paragraph on one page
pf.keep_with_next = False             # set True on headings & captions
pf.page_break_before = False          # set True to always start on a new page
```

## Tab stops (and clearing inherited Footer/Header tabs)

Use `p.add_right_tab_stop(section.content_width)` whenever you want clean
left/right split text (especially in `Footer` and `Header` paragraphs, where
`default.docx` inherits hardcoded `3.25"` center and `6.5"` right tab stops):

```python
from power_docx import Document
from power_docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
from power_docx.shared import Inches

doc = Document()
sec = doc.sections[0]
sec.set_margins(all=Inches(0.75))  # 7.0" content width

# Footer with clean flush-right "Page X of Y" (auto-clears inherited style tabs)
ftr_p = sec.footer.paragraphs[0]
ftr_p.add_right_tab_stop(sec.content_width)
ftr_p.add_run("Quarterly Report — Confidential\t")
ftr_p.add_page_number()

# Leader-dot right tab stop in body text
p = doc.add_paragraph()
p.paragraph_format.tab_stops.add_tab_stop(
    sec.content_width,
    alignment=WD_TAB_ALIGNMENT.RIGHT,
    leader=WD_TAB_LEADER.DOTS,
)
r = p.add_run("Section 1: Overview")
r.add_tab()
p.add_run("Page 3")
```

## Dynamic Word fields & page numbers

Insert ECMA-376 `<w:fldSimple>` fields directly with `Paragraph.add_field()` or
the high-level `Paragraph.add_page_number()` helper:

```python
from power_docx import Document

doc = Document()
ftr_p = doc.sections[0].footer.paragraphs[0]
ftr_p.add_page_number(format="Page {page} of {numpages}")
ftr_p.add_field("DATE", text="2026-11-30")
```

## Restarted numbered lists (`add_numbered_list`)

Applying `style="List Number"` to a second list continues numbering from the
previous list (`4, 5, 6...`). Use `doc.add_numbered_list(...)` (or
`doc.new_list_numbering()` + `p.set_list_numbering(...)`) to emit a fresh
`<w:num>` with `<w:startOverride>` so each list starts cleanly at `1.`:

```python
from power_docx import Document

doc = Document()
doc.add_numbered_list(["Configure API key", "Run smoke test"])
doc.add_paragraph("Next procedure:")
doc.add_numbered_list(["Verify signature", "Deploy to production"])  # restarts at 1.
```

## Breaks and rendered page breaks

```python
from power_docx import Document
from power_docx.enum.text import WD_BREAK

doc = Document()
p = doc.add_paragraph("Line one")
p.add_run().add_break(WD_BREAK.LINE)      # soft line break (<w:br/>)
p.add_run("Line two")
p.add_run().add_break(WD_BREAK.PAGE)      # hard page break inside this paragraph
```

When reading documents previously saved by Word, Word records where it broke
pages as `<w:lastRenderedPageBreak/>`. Inspect them with:

```python
from power_docx import Document

doc = Document()
for p in doc.paragraphs:
    if p.contains_page_break:
        for brk in p.rendered_page_breaks:
            print(brk.preceding_paragraph_fragment, brk.following_paragraph_fragment)
```

## Adding and reading hyperlinks

Create clickable external URLs or internal `#bookmark` anchors with
`Paragraph.add_hyperlink()`, and iterate existing `Run` and `Hyperlink` items
with `paragraph.iter_inner_content()`:

```python
from power_docx import Document
from power_docx.text.hyperlink import Hyperlink

doc = Document()
p = doc.add_paragraph("Read the ")
p.add_hyperlink("https://codehalwell.github.io/power-docx/", "documentation", bold=True)
p.add_run(" or jump to ")
p.add_hyperlink("#appendix", "Appendix A")
p.add_run(".")

for para in doc.paragraphs:
    for item in para.iter_inner_content():
        if isinstance(item, Hyperlink):
            print(item.text, "->", item.url)
```
