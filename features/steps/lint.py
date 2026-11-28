"""Step implementations for Phase 3 lint, audit, tidy, and CLI features."""

from __future__ import annotations

import io
import json
import tempfile
from pathlib import Path

from behave import given, then, when
from behave.runner import Context

from power_docx import Document, LintError, audit
from power_docx.lint_cli import main as lint_cli_main
from power_docx.shared import Inches

# given ====================================================


@given("a clean document with a heading, body paragraph, and fitted table")
def given_a_clean_document(context: Context):
    doc = Document()
    doc.add_heading("Quarterly Review", level=1)
    doc.add_paragraph("All metrics are on target.")
    doc.add_table(rows=2, cols=3, style="Table Grid", col_ratios=[1, 2, 1])
    context.document = doc


@given("a document with an overflowing 8.0 inch table and a heading lacking keep_with_next")
def given_a_document_with_overflow_and_orphan_heading(context: Context):
    doc = Document()
    h1 = doc.add_heading("Section Heading", level=1)
    h1.paragraph_format.keep_with_next = False
    doc.add_paragraph("Supporting paragraph.")
    doc.add_table(rows=2, cols=2, style="Table Grid", col_widths=[Inches(4.0), Inches(4.0)])
    context.document = doc


@given('a document with an overflowing 8.0 inch table and lint_on_save set to "{mode}"')
def given_a_document_with_overflow_and_lint_on_save(context: Context, mode: str):
    doc = Document()
    doc.add_table(rows=1, cols=2, col_widths=[Inches(4.0), Inches(4.0)])
    doc.lint_on_save = mode
    context.document = doc


@given("a saved document on disk with an overflowing 8.0 inch table")
def given_a_saved_document_with_overflow(context: Context):
    tmpdir = tempfile.TemporaryDirectory()
    context.add_cleanup(tmpdir.cleanup)
    path = Path(tmpdir.name) / "overflow.docx"
    doc = Document()
    doc.add_heading("Report", level=1)
    doc.add_paragraph("Summary.")
    doc.add_table(rows=2, cols=2, col_widths=[Inches(4.0), Inches(4.0)])
    doc.save(str(path))
    context.docx_path = path


# when =====================================================


@when("I run document.lint()")
def when_I_run_document_lint(context: Context):
    context.lint_report = context.document.lint()


@when("I run document.tidy()")
def when_I_run_document_tidy(context: Context):
    context.tidy_fixes = context.document.tidy()


@when("I attempt to save the document to a temporary file")
def when_I_attempt_to_save_document(context: Context):
    tmpdir = tempfile.TemporaryDirectory()
    context.add_cleanup(tmpdir.cleanup)
    target = Path(tmpdir.name) / "blocked.docx"
    context.save_target = target
    context.save_error = None
    try:
        context.document.save(str(target))
    except LintError as exc:
        context.save_error = exc


@when("I run audit() on the document")
def when_I_run_audit_on_document(context: Context):
    context.audit_report = audit(context.document)


@when('I run the lint CLI on that file with "{flags}"')
def when_I_run_lint_cli_on_file(context: Context, flags: str):
    out = io.StringIO()
    err = io.StringIO()
    argv = [str(context.docx_path), *flags.split()]
    context.cli_code = lint_cli_main(argv, stdout=out, stderr=err)
    context.cli_stdout = out.getvalue()
    context.cli_stderr = err.getvalue()


# then =====================================================


@then("the lint report is clean")
def then_lint_report_is_clean(context: Context):
    assert context.lint_report.is_clean, context.lint_report.summary()


@then("the lint report serializes to valid JSON and SARIF 2.1.0")
def then_lint_report_serializes_to_json_and_sarif(context: Context):
    parsed = json.loads(context.lint_report.to_json())
    assert parsed["clean"] is True
    sarif = context.lint_report.to_sarif(artifact_uri="doc.docx")
    assert sarif["version"] == "2.1.0"


@then('the lint report contains issue code "{code}"')
def then_lint_report_contains_issue_code(context: Context, code: str):
    codes = {i.code for i in context.lint_report.issues}
    assert code in codes, f"expected {code} in {codes}"


@then("the document lints cleanly after tidy")
def then_document_lints_cleanly_after_tidy(context: Context):
    report = context.document.lint()
    assert report.is_clean, report.summary()


@then("saving raises LintError without creating the file")
def then_saving_raises_lint_error_without_creating_file(context: Context):
    assert isinstance(context.save_error, LintError)
    assert not context.save_target.exists()


@then("the audit report is clean")
def then_audit_report_is_clean(context: Context):
    assert context.audit_report.is_clean, context.audit_report.markdown()


@then("the lint CLI exits with code {code:d}")
def then_lint_cli_exits_with_code(context: Context, code: int):
    assert context.cli_code == code, f"expected {code}, got {context.cli_code}"


@then("the saved file lints cleanly on reload")
def then_saved_file_lints_cleanly_on_reload(context: Context):
    reloaded = Document(str(context.docx_path))
    assert reloaded.lint().is_clean, reloaded.lint().summary()
