from power_docx import Document
from power_docx.shared import Inches

doc = Document()
heading = doc.add_heading("Quarterly Summary", level=1)
heading.paragraph_format.keep_with_next = False
doc.add_paragraph("Revenue grew 24% year on year.")
widths = [Inches(3.0)] * 3  # 9 in of table in a 6 in column
doc.add_table(rows=3, cols=3, style="Table Grid", col_widths=widths)

report = doc.lint()  # read-only: never touches the XML
print(report.summary())
# Found 2 issue(s) (1 error(s), 1 warning(s), 0 info).
#   - [WARNING] OrphanHeading (section 0, paragraph 0): ...
#   - [ERROR] TableTooWide (section 0, table 0): Table is 648.0pt ...

doc.tidy()  # safe auto-fixes: clamp the table, keep heading with text
assert doc.lint().is_clean

doc.lint_on_save = "raise"  # refuse to save if anything regresses
doc.save("summary.docx")
