"""Stress test 07 (Phases 7 & 8): review bundles, schema validation, and round-trip gates."""

from __future__ import annotations

import json
import tempfile
from pathlib import Path

from _util import ensure_repo_on_path, save_standalone

ensure_repo_on_path()

from power_docx import Document, PageSize, validate_document  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.shared import Inches  # noqa: E402
from power_docx.validation import assert_schema_valid, document_bytes  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "Stress 07 — Review and Validation"
    doc.core_properties.author = "QA Harness"
    doc.sections[0].set_page_size(PageSize.LETTER).set_margins(all=Inches(1.0))

    doc.add_heading("1. Static Review & Schema Validation", level=1, keep_with_next=True)
    p = doc.add_paragraph("Verified through ")
    r = p.add_run("validate_document() and doc.review(render=False)")
    r.bold = True
    p.add_run(".")
    doc.add_comment(r, text="All checks recorded in manifest.json.", author="QA", initials="QA")

    tbl = doc.add_table(rows=2, cols=2, style="Table Grid", col_ratios=[1, 2])
    tbl.rows[0].is_header = True
    tbl.rows[0].cant_split = True
    tbl.rows[1].cant_split = True
    tbl.cell(0, 0).text = "Gate"
    tbl.cell(0, 1).text = "Verification"
    tbl.cell(1, 0).text = "OOXML XSD"
    tbl.cell(1, 1).text = "Bundled ISO/IEC 29500 WML/DML/OPC schemas"

    doc.apply_pagination_defaults(keep_table_rows_together=True)

    # Verify validate_document() + assert_schema_valid()
    val = validate_document(doc)
    assert val.is_valid
    assert val.schema_violations == []
    assert val.roundtrip_changed_parts == []
    assert_schema_valid(document_bytes(doc))

    # Verify review_document() static bundle (works without LibreOffice installed)
    with tempfile.TemporaryDirectory(prefix="power_docx_stress07_review_") as td:
        out_dir = Path(td) / "review"
        bundle = doc.review(out_dir, render=False)
        assert bundle.passed is True
        assert (out_dir / "audit.md").is_file()
        assert (out_dir / "lint.json").is_file()
        assert (out_dir / "lint.sarif").is_file()
        assert (out_dir / "manifest.json").is_file()
        assert (out_dir / "REVIEW.md").is_file()
        assert (out_dir / "index.html").is_file()

        manifest = json.loads((out_dir / "manifest.json").read_text(encoding="utf-8"))
        assert manifest["schema_checked"] is True
        assert manifest["schema_violations"] == []
        assert manifest["roundtrip"]["changed_parts"] == []

    return doc


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
