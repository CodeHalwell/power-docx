from power_docx import Document
from power_docx.render import renderer_available

doc = Document("review.docx")

# Pagination from real font metrics, always flagged as an estimate.
pages = doc.estimate_pages()
print(pages.page_count, pages.estimated)  # 2 True

# Bundled ECMA-376 XSDs, Word repair triggers, save/reopen/save diff.
result = doc.validate()
assert result.is_valid, result.schema_violations

# Optional: LibreOffice renders pages so an agent can see its work.
if renderer_available():
    doc.render_pages(out_dir="pages", dpi=110)
