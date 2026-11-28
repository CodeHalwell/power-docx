# Lint, Audit, and Tidy

Run `doc.lint()`, `doc.tidy()`, and `audit(doc)` at the end of every
programmatic document generator so overflow, broken styles, and pagination
issues are caught before delivery.

## Linting and safe auto-fixes (`doc.lint()` / `doc.tidy()`)

`doc.lint()` is strictly read-only (never mutates XML) and checks every section
against its own `ContentBox`:

```python
from power_docx import Document
from power_docx.shared import Inches

doc = Document()
h1 = doc.add_heading("Summary", level=1)
h1.paragraph_format.keep_with_next = False
doc.add_paragraph("Supporting details.")
doc.add_table(rows=2, cols=2, style="Table Grid", col_widths=[Inches(4.0), Inches(4.0)])

report = doc.lint()
if not report.is_clean:
    print(report.summary())             # human-readable
    json_str = report.to_json()         # JSON for automated loops
    sarif = report.to_sarif(artifact_uri="summary.docx")

# One-call safe auto-fixes (clamps wide tables/images, restores keep_with_next / widow_control)
fixes = doc.tidy()
assert doc.lint().is_clean
```

### Issue types

| Code | Severity | Meaning | Auto-fixed by `tidy()`? |
|---|---|---|---|
| `TableTooWide` | `error` | Table `total_width` exceeds section `content_width` | Yes (`table.fit_to_width(...)`) |
| `ImageTooWide` | `error` | Inline image exceeds section `content_width` (or enclosing `cell.width`) | Yes (`shape.fit_to(...)`) |
| `UndefinedStyle` | `error` | Paragraph, run, or table references a missing or wrong-type `styleId` | No (manual/template fix) |
| `InconsistentBaseStyle` | `error` / `warning` | Missing/mismatched/cyclic `basedOn`, or custom paragraph style with no `base_style` | No |
| `EmptyHeading` | `warning` | Heading paragraph has no text or drawings | No |
| `OrphanHeading` | `warning` | Heading lacks effective `keep_with_next=True` or trails a section | Yes for `missing_keep_with_next` |
| `WidowLine` | `warning` | Body paragraph has `widow_control` explicitly set `False` | Yes (`widow_control = True`) |

## Whole-document `audit()`

`audit(doc)` (or `doc.audit()`) combines `doc.lint()` with package-level checks
(empty sections, broken image relationships, non-standard fonts, and large
embedded images > 2 MB by default):

```python
from power_docx import Document, audit

doc = Document()
doc.add_heading("Report", level=1)
doc.add_paragraph("Body copy.")

report = audit(doc)
print(report.markdown())
payload = report.to_dict()
```

## Save-time gate (`doc.lint_on_save`)

Fail fast in scripts or tests before writing a broken `.docx`:

```python
from power_docx import Document, LintError

doc = Document()
doc.lint_on_save = "raise"   # "off" (default) | "warn" | "raise"
```

## Command-line linting (`power-docx lint`)

```bash
power-docx lint report.docx
power-docx lint docs/*.docx --format json --fail-on warning
power-docx lint report.docx --format sarif > lint.sarif
power-docx lint report.docx --fix                     # tidy in-place atomically
power-docx lint report.docx --fix --output clean.docx # write separate copy
```

Exit codes: `0` clean, `1` issues at or above `--fail-on`, `2` unreadable or
CLI usage error.
