# Documents and Sections

## Creating, opening, and saving

`Document()` accepts a filesystem path, a binary file-like object (`BytesIO`,
open file handle), or `None` (loads the bundled `default.docx` template).

```python
from io import BytesIO
from power_docx import Document

# Blank document from bundled default.docx
doc = Document()

# Open from disk or in-memory stream
doc_from_file = Document("template.docx")
buf = BytesIO()
doc.save(buf)
buf.seek(0)
reloaded = Document(buf)
```

Using a branded `.docx` template as the starting point (`Document("brand.docx")`)
is the cleanest way to inherit corporate theme colors, fonts, styles, and
headers/footers — clear any placeholder paragraphs you don't need and append
your content.

## Core properties and document settings

```python
from datetime import datetime, timezone
from power_docx import Document

doc = Document()
props = doc.core_properties
props.title = "Architecture Decision Record"
props.subject = "Storage Migration"
props.author = "Platform Engineering"
props.keywords = "architecture, storage, adr"
props.comments = "Generated programmatically with power-docx"
props.created = datetime(2026, 1, 15, 9, 0, tzinfo=timezone.utc)

# Enable odd/even distinct headers and footers across the document
doc.settings.odd_and_even_pages_header_footer = True
```

## Traversing document content in order

`doc.paragraphs` and `doc.tables` return separate lists, losing their relative
order. Use `iter_inner_content()` on `Document`, `Section`, or `_Cell` to visit
paragraphs and tables in exact document order:

```python
from power_docx import Document
from power_docx.table import Table
from power_docx.text.paragraph import Paragraph

doc = Document()
doc.add_heading("Summary", level=1)
doc.add_table(rows=2, cols=2, style="Table Grid")
doc.add_paragraph("Closing remarks.")

for item in doc.iter_inner_content():
    if isinstance(item, Paragraph):
        print("P:", item.text)
    elif isinstance(item, Table):
        print("T:", len(item.rows), "x", len(item.columns))
```

## Sections and page setup

Every document has at least one `Section` (`doc.sections[0]`). Each section
owns its own page size, orientation, margins, gutter, and header/footer
definitions.

```python
from power_docx import Document, PageSize
from power_docx.shared import Inches

doc = Document()
sec = doc.sections[0]

# Configure standard US Letter (or PageSize.A4, "A4", etc.) and 1.0" margins -> 6.5" column
sec.set_page_size(PageSize.LETTER).set_margins(all=Inches(1.0), gutter=Inches(0.0))
sec.header_distance = Inches(0.5)
sec.footer_distance = Inches(0.5)
print(sec.content_width.inches, sec.content_height.inches)   # 6.5, 9.0
```

> **Default template trap:** A brand-new `Document()` starts with US Letter
> (`8.5" x 11.0"`), `1.0"` top/bottom margins, and **`1.25"`** left/right
> margins — giving `doc.content_width == Inches(6.0)` until you call
> `set_margins(...)`.

### Adding sections and switching orientation

Use `doc.add_landscape_section(...)`, `doc.add_portrait_section(...)`,
`doc.add_continuous_section(...)`, or `doc.add_section(..., orientation=...,
page_size=..., link_headers_and_footers=False)`. These helpers swap
`page_width`/`page_height` idempotently so you never rotate a page halfway:

```python
from power_docx import Document
from power_docx.enum.section import WD_ORIENT, WD_SECTION

doc = Document()
doc.add_paragraph("Portrait section content.")

# Start a landscape section on a new page with independent headers/footers
wide = doc.add_landscape_section(link_headers_and_footers=False)
doc.add_paragraph("Wide table goes here.")

# Start a continuous section (no page break)
cont = doc.add_continuous_section()

# Return to portrait on the next page
back = doc.add_portrait_section(link_headers_and_footers=False)

# Or flip an existing section idempotently
back.set_orientation(WD_ORIENT.PORTRAIT)
other = doc.add_section(WD_SECTION.ODD_PAGE, page_size="A4")
```

### Section-scoped content iteration

`section.iter_inner_content()` yields only the paragraphs and tables belonging
to that specific section, which is handy when auditing or summarizing a
multi-section document.
