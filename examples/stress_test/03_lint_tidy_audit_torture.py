"""Stress test 03 (Phase 3): deliberate lint issues -> tidy() auto-fix -> JSON/SARIF & audit()."""

from __future__ import annotations

import io
import json

from _util import ensure_repo_on_path, make_png_bytes, save_standalone

ensure_repo_on_path()

from power_docx import Document, PageSize, audit  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.shared import Inches  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "Stress 03 — Lint, Tidy, and Audit"
    doc.sections[0].set_page_size(PageSize.LETTER).set_margins(all=Inches(1.0))

    # Deliberately introduce multiple lint issues to prove detection + auto-fix:
    # 1. Orphan heading (explicitly disable keep_with_next)
    h1 = doc.add_heading("1. Deliberate Overflow & Pagination Defects", level=1)
    h1.paragraph_format.keep_with_next = False

    # 2. Empty heading (will be flagged and noted before removal or filled)
    empty_h = doc.add_heading("", level=2)

    # 3. Body paragraph with widow_control explicitly disabled
    body = doc.add_paragraph(
        "This paragraph starts with widow control disabled and precedes oversized media."
    )
    body.paragraph_format.widow_control = False

    # 4. Table wider than the 6.5in text column (8.5in total)
    tbl = doc.add_table(rows=2, cols=2, style="Table Grid")
    tbl.set_column_widths([Inches(4.5), Inches(4.0)])
    tbl.cell(0, 0).text = "Oversized Column A"
    tbl.cell(0, 1).text = "Oversized Column B"
    tbl.cell(1, 0).text = "Clamped by tidy()"
    tbl.cell(1, 1).text = "To 6.5in content column"

    # 5. Image wider than text column (8.0in)
    doc.add_picture(io.BytesIO(make_png_bytes(1200, 400)), width=Inches(8.0))

    # Verify lint catches issues and serializes cleanly to JSON and SARIF 2.1.0
    before = doc.lint()
    issue_types = {type(issue).__name__ for issue in before.issues}
    assert "TableTooWide" in issue_types
    assert "ImageTooWide" in issue_types
    assert "EmptyHeading" in issue_types
    assert "OrphanHeading" in issue_types
    assert "WidowLine" in issue_types

    parsed_json = json.loads(before.to_json())
    assert len(parsed_json["issues"]) >= 5
    sarif = before.to_sarif(artifact_uri="stress-03.docx")
    assert sarif["version"] == "2.1.0"

    # Fix empty heading text (cannot be guessed automatically), then auto-fix everything else
    empty_h.text = "1.1 Auto-Fixed Subheading"
    fixes = doc.tidy()
    assert len(fixes) >= 4

    after = doc.lint()
    assert not after.has_errors

    # Verify read-only audit() runs cleanly
    audit_report = audit(doc)
    assert audit_report.table_count == 1
    assert audit_report.image_count == 1
    assert len(audit_report.markdown()) > 20

    doc.lint_on_save = "raise"
    return doc


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
