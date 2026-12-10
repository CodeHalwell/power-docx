from power_docx import Document, PageSize
from power_docx.shared import Inches

doc = Document()
doc.sections[0].set_page_size(PageSize.A4).set_margins(all=Inches(1.0))

# The real text column: page size minus margins and gutter.
print(f"{doc.content_width.inches:.2f} in")  # 6.27 in

# Widths come from the column, so the table always fits.
table = doc.add_table(
    rows=1, cols=3, style="Table Grid", col_ratios=[2, 1, 1]
)
labels = ("Region", "Revenue", "Growth")
for cell, label in zip(table.rows[0].cells, labels):
    cell.text = label

# A 3000px-wide chart is scaled down to the column, never past it.
doc.add_picture("chart.png", fit_to_width=True)

# Landscape appendix: dimensions swapped, header unlinked.
appendix = doc.add_landscape_section(link_headers_and_footers=False)
appendix.header.paragraphs[0].text = "Appendix: wide tables"
print(f"{appendix.content_width.inches:.2f} in")  # 9.69 in
