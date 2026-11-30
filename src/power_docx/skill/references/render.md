# Render and visual review (`power_docx.render`, `power_docx.review`)

Close the verify loop by rendering generated `.docx` files to PDF and PNG page
images (via optional LibreOffice + Poppler/`pypdfium2`) and emitting complete
review bundles with contact sheets, audit Markdown, lint JSON/SARIF, and an
HTML gallery.

## Headless rendering (`power_docx.render`)

```python
from power_docx import Document, RendererUnavailable
from power_docx.render import (
    make_contact_sheets,
    render_page,
    render_pages,
    render_to_pdf,
    renderer_available,
)

doc = Document()
doc.add_heading("Quarterly Review", level=1)
doc.add_paragraph("Rendered via LibreOffice headless and Poppler.")

if renderer_available():
    pdf = render_to_pdf(doc, out_path="out/review.pdf")
    pages = render_pages(doc, out_dir="out/pages", dpi=150)
    sheets = make_contact_sheets(pages, "out/sheets", columns=2, rows=3)
    first_png_bytes = render_page(doc, page_index=0, return_bytes=True)
```

- Set **`POWER_DOCX_SOFFICE=/path/to/soffice`** (or pass `soffice_bin=...`) if
  LibreOffice is not on `PATH`.
- Missing external tools raise `RendererUnavailable` with actionable install
  hints (`libreoffice` + `poppler-utils` / `pypdfium2`).
- Registered font folders (`register_font_dir`, `POWER_DOCX_FONT_DIRS`, or
  `font_dirs=[...]`) are passed to LibreOffice via a temporary
  `FONTCONFIG_FILE`.
- Every LibreOffice run uses a private hardened profile (macros disabled,
  external file-link loading blocked) and kills its process group on timeout.

## Review bundles (`power_docx.review` & `power-docx review`)

```python
from power_docx import Document
from power_docx.review import review_document

doc = Document()
doc.add_heading("Executive Brief", level=1, keep_with_next=True)
doc.add_paragraph("Body copy.")

# Full visual + structural review bundle (requires LibreOffice + Poppler/PDFium):
# bundle = doc.review("review-out", dpi=150)

# Static audit + lint + SARIF + round-trip bundle (works without LibreOffice):
static_bundle = review_document(doc, out_dir="review-static", render=False)
assert static_bundle.passed
```

CLI usage:

```bash
power-docx review report.docx                          # writes ./report-review/
power-docx review report.docx --out-dir ./review-out --dpi 150 --pages 1-4
power-docx review spec.yaml --out-dir ./spec-review    # builds spec (safe=True) then reviews
power-docx review report.docx --no-render              # audit.md + lint.sarif + manifest.json
power-docx review a.docx b.docx --out-dir ./batch      # batch.json + top-level index.html
```

Output bundle contents:
- `document.docx` — copy of the reviewed Word document
- `document.pdf` — exported PDF (when rendered)
- `pages/page-01.png`, ... — rendered page PNGs
- `contact-01.png`, ... — labeled Pillow contact sheets (2×3 pages per sheet)
- `audit.md` — whole-document audit Markdown
- `lint.json` & `lint.sarif` — machine-readable lint results & SARIF 2.1.0
- `manifest.json` — structured validation & render summary
- `REVIEW.md` & `index.html` — visual review checklist and gallery
