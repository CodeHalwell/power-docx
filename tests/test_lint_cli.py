"""Unit tests for the ``power-docx lint`` and top-level ``power-docx`` CLIs."""

from __future__ import annotations

import io
import json
from pathlib import Path

import pytest

from power_docx import Document
from power_docx.__main__ import main as cli_main
from power_docx.lint_cli import EXIT_CLEAN, EXIT_ISSUES, EXIT_USAGE
from power_docx.lint_cli import main as lint_main
from power_docx.shared import Inches


def _make_clean_docx(path: Path) -> Path:
    doc = Document()
    doc.add_heading("Clean Report", level=1)
    doc.add_paragraph("Body copy.")
    doc.save(str(path))
    return path


def _make_wide_table_docx(path: Path) -> Path:
    doc = Document()
    doc.add_heading("Wide Report", level=1)
    doc.add_paragraph("Intro.")
    doc.add_table(rows=2, cols=2, col_widths=[Inches(4.0), Inches(4.0)])
    doc.save(str(path))
    return path


class DescribeLintCli:
    def it_exits_0_on_a_clean_document(self, tmp_path: Path):
        docx_path = _make_clean_docx(tmp_path / "clean.docx")
        out = io.StringIO()

        code = lint_main([str(docx_path)], stdout=out)

        assert code == EXIT_CLEAN
        assert "No issues found." in out.getvalue()

    def it_exits_1_on_errors_and_outputs_json_and_sarif(self, tmp_path: Path):
        docx_path = _make_wide_table_docx(tmp_path / "wide.docx")

        # Text format
        out_text = io.StringIO()
        assert lint_main([str(docx_path)], stdout=out_text) == EXIT_ISSUES
        assert "TableTooWide" in out_text.getvalue()

        # JSON format
        out_json = io.StringIO()
        assert lint_main([str(docx_path), "--format", "json"], stdout=out_json) == EXIT_ISSUES
        data = json.loads(out_json.getvalue())
        assert data["files"][0]["clean"] is False
        assert data["files"][0]["issues"][0]["code"] == "TableTooWide"

        # SARIF format
        out_sarif = io.StringIO()
        assert lint_main([str(docx_path), "--format", "sarif"], stdout=out_sarif) == EXIT_ISSUES
        sarif = json.loads(out_sarif.getvalue())
        assert sarif["version"] == "2.1.0"
        assert sarif["runs"][0]["results"][0]["ruleId"] == "TableTooWide"

        # --fail-on never returns 0 even when issues exist
        assert (
            lint_main([str(docx_path), "--fail-on", "never"], stdout=io.StringIO()) == EXIT_CLEAN
        )

    def it_fixes_issues_in_place_and_to_separate_output(self, tmp_path: Path):
        src = _make_wide_table_docx(tmp_path / "wide.docx")
        tidied = tmp_path / "tidied.docx"

        # --fix --output leaves original untouched and writes clean copy
        out = io.StringIO()
        code = lint_main([str(src), "--fix", "--output", str(tidied)], stdout=out)
        assert code == EXIT_CLEAN
        assert tidied.is_file()
        assert Document(str(tidied)).lint().is_clean
        assert Document(str(src)).lint().has_errors

        # --fix without --output fixes in-place atomically
        out2 = io.StringIO()
        code2 = lint_main([str(src), "--fix"], stdout=out2)
        assert code2 == EXIT_CLEAN
        assert Document(str(src)).lint().is_clean

    def it_exits_2_on_unreadable_file_or_bad_flags(self, tmp_path: Path):
        missing = tmp_path / "does-not-exist.docx"
        corrupt = tmp_path / "corrupt.docx"
        corrupt.write_text("not a zip archive", encoding="utf-8")

        assert lint_main([str(missing)], stdout=io.StringIO(), stderr=io.StringIO()) == EXIT_USAGE
        assert (
            lint_main(
                [str(corrupt), "--format", "json"], stdout=io.StringIO(), stderr=io.StringIO()
            )
            == EXIT_USAGE
        )
        assert (
            lint_main(
                [str(corrupt), "--output", str(tmp_path / "x.docx")],
                stdout=io.StringIO(),
                stderr=io.StringIO(),
            )
            == EXIT_USAGE
        )

    def it_dispatches_via_top_level_power_docx_entrypoint(
        self, tmp_path: Path, capsys: pytest.CaptureFixture[str]
    ):
        clean = _make_clean_docx(tmp_path / "clean.docx")

        assert cli_main(["--help"]) == 0
        assert "power-docx" in capsys.readouterr().out

        assert cli_main(["lint", str(clean)]) == EXIT_CLEAN
        assert cli_main(["skill", "path"]) == 0
        assert cli_main(["unknown-cmd"]) == EXIT_USAGE

    @pytest.mark.parametrize("flag", ["--version", "-V"])
    def it_prints_the_installed_version(self, flag: str, capsys: pytest.CaptureFixture[str]):
        from power_docx import __version__

        assert cli_main([flag]) == 0
        assert capsys.readouterr().out.strip() == f"power-docx {__version__}"
