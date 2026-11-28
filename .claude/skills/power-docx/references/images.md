# Images and Inline Shapes

`power-docx` inserts images as **inline shapes** (`InlineShape`), meaning they
flow inline with text inside a paragraph run. Supported image formats: **PNG,
JPEG, GIF, BMP, and TIFF**.

## Adding pictures at document level vs. run level

- `doc.add_picture(image_path_or_stream, width=None, height=None, *, max_width=None, max_height=None, fit_to_width=False)`
  creates a new paragraph containing a single run with the image. Pass
  `fit_to_width=True` to clamp oversized pictures proportionally to
  `doc.content_width` (never upscaling small images).
- `run.add_picture(image_path_or_stream, width=None, height=None, *, max_width=None, max_height=None)`
  embeds an image inside an existing paragraph (for captions, inline icons, or
  table cells) with optional proportional clamping.

Pass **either** `width` **or** `height` (never both unless you computed the
exact aspect ratio) so `power-docx` scales the other dimension proportionally:

```python
from io import BytesIO
from power_docx import Document
from power_docx.enum.text import WD_ALIGN_PARAGRAPH
from power_docx.shared import Inches

doc = Document()

# Document-level image clamped proportionally to the active text column
doc.add_picture("diagram.png", fit_to_width=True)

# Bounded both horizontally and vertically
doc.add_picture("tall-chart.png", fit_to_width=True, max_height=Inches(4.5))

# Centered image inside a paragraph with a caption kept attached
img_p = doc.add_paragraph()
img_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
img_p.paragraph_format.keep_with_next = True
img_p.add_run().add_picture("diagram.png", max_width=Inches(4.5))

cap = doc.add_paragraph("Figure 1: System architecture.", style="Caption")
cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

# From an in-memory byte stream
image_bytes = BytesIO(b"...")
doc.add_picture(image_bytes, fit_to_width=True)
```

## Placing images inside table cells

To put an image in a table cell, call `add_picture` on a run inside the cell
with `max_width` slightly narrower than the cell's width to leave padding room:

```python
from power_docx import Document
from power_docx.shared import Inches

doc = Document()
table = doc.add_table(rows=1, cols=2, style="Table Grid", col_widths=[Inches(3.0), Inches(3.0)])

run = table.cell(0, 0).paragraphs[0].add_run()
run.add_picture("thumbnail.png", max_width=Inches(2.6))
table.cell(0, 1).text = "Figure description"
```

## Inspecting and resizing existing inline shapes

`doc.inline_shapes` lists all inline shapes in the document body. Use
`shape.fit_to(max_width=..., max_height=...)` to scale oversized pictures down
proportionally in place:

```python
from power_docx import Document
from power_docx.enum.shape import WD_INLINE_SHAPE

doc = Document()
col_w = doc.content_width

for shape in doc.inline_shapes:
    if shape.type == WD_INLINE_SHAPE.PICTURE:
        shape.fit_to(max_width=col_w)
```

> **Note:** Floating / text-wrapped anchor shapes (`<wp:anchor>`) are not
> exposed in `doc.inline_shapes`. Use inline pictures (or a borderless 2-column
> table for side-by-side image + text) when generating documents
> programmatically.
