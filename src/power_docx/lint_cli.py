"""``power-docx lint`` — lint (and optionally auto-fix) Word documents from the CLI.

Usage::

    power-docx lint report.docx
    power-docx lint docs/*.docx --format json --fail-on warning
    power-docx lint report.docx --format sarif > lint.sarif
    power-docx lint report.docx --fix                     # tidy in-place (atomic swap)
    power-docx lint report.docx --fix --output clean.docx # write tidied copy

Exit status:

* ``0`` — clean (no issues at or above ``--fail-on``).
* ``1`` — one or more issues at or above ``--fail-on``.
* ``2`` — CLI usage error, or a document could not be read or written.
"""

from __future__ import annotations

import argparse
import json
import os
import sys
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Sequence, TextIO

from power_docx.api import Document
from power_docx.lint import (
    DocumentLintReport,
    LintSeverity,
    lint_report_to_sarif,
)

__all__ = ["EXIT_CLEAN", "EXIT_ISSUES", "EXIT_USAGE", "main"]

EXIT_CLEAN = 0
EXIT_ISSUES = 1
EXIT_USAGE = 2

_SEVERITY_RANK: dict[str, int] = {"info": 0, "warning": 1, "error": 2}
_PROG = "power-docx lint"

_EPILOG = """\
exit status:
  0  no issue at or above --fail-on
  1  at least one issue at or above --fail-on
  2  usage error, or a file could not be read or written

With --fix, safe auto-fixes (Document.tidy()) are applied before producing the
final report and exit status. Without --output, --fix updates each file
in-place atomically; pass --output PATH to write a separate tidied copy.
"""


def _empty_fixes() -> list[str]:
    return []


@dataclass
class _FileResult:
    path: Path
    report: DocumentLintReport = field(default_factory=DocumentLintReport)
    fixes: list[str] = field(default_factory=_empty_fixes)
    error: str | None = None
    output: Path | None = None


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog=_PROG,
        description=(
            "Check .docx files for layout, style, and pagination problems using "
            "Document.lint(), with optional safe auto-fixing via Document.tidy()."
        ),
        epilog=_EPILOG,
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "files",
        nargs="+",
        type=Path,
        metavar="FILE",
        help=".docx file(s) to check",
    )
    parser.add_argument(
        "--format",
        choices=("text", "json", "sarif"),
        default="text",
        help="output format: human-readable text (default), json, or sarif 2.1.0",
    )
    parser.add_argument(
        "--min-severity",
        choices=("info", "warning", "error"),
        default="info",
        help="omit issues below this severity from the report (default: info)",
    )
    parser.add_argument(
        "--fail-on",
        choices=("error", "warning", "info", "never"),
        default="error",
        help="exit with code 1 on any issue at or above this severity (default: error)",
    )
    parser.add_argument(
        "--fix",
        action="store_true",
        help="apply safe auto-fixes (Document.tidy()) and report remaining issues",
    )
    parser.add_argument(
        "-o",
        "--output",
        metavar="PATH",
        help=(
            "with --fix, write the tidied document to PATH (a directory when "
            "multiple files are given)"
        ),
    )
    parser.add_argument(
        "--in-place",
        action="store_true",
        help="with --fix, explicitly overwrite each input file in-place",
    )
    return parser


def _plan_outputs(parser: argparse.ArgumentParser, args: argparse.Namespace) -> list[Path | None]:
    files: list[Path] = args.files
    if not args.fix:
        if args.output is not None or args.in_place:
            parser.error("--output and --in-place only apply with --fix")
        return [None] * len(files)
    if args.output is not None and args.in_place:
        parser.error("choose either --output or --in-place, not both")
    if args.output is None:
        return list(files)

    out_raw: str = args.output
    out_path = Path(out_raw)
    treat_as_dir = len(files) > 1 or out_raw.endswith((os.sep, "/")) or out_path.is_dir()
    if treat_as_dir:
        return [out_path / f.name for f in files]
    return [out_path]


def _save_atomic(doc: object, target: Path) -> None:
    target.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        prefix=f".{target.name}.", suffix=".tmp", dir=str(target.parent)
    )
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        doc.save(str(tmp_path))  # type: ignore[attr-defined]
        os.replace(tmp_path, target)
    except BaseException:
        tmp_path.unlink(missing_ok=True)
        raise


def _check_one(
    path: Path,
    *,
    fix: bool,
    output: Path | None,
    min_severity: LintSeverity,
) -> _FileResult:
    try:
        doc = Document(str(path))
    except Exception as exc:
        return _FileResult(path=path, error=f"could not open {path}: {exc}")

    fixes: list[str] = []
    if fix:
        fixes = doc.tidy()
        dest = output if output is not None else path
        try:
            _save_atomic(doc, dest)
        except Exception as exc:
            return _FileResult(
                path=path,
                report=doc.lint().filter(min_severity),
                fixes=fixes,
                error=f"could not write {dest}: {exc}",
            )

    report = doc.lint().filter(min_severity)
    return _FileResult(path=path, report=report, fixes=fixes, output=output if fix else None)


def _format_text(results: Sequence[_FileResult]) -> str:
    blocks: list[str] = []
    for res in results:
        lines = [f"{res.path}:"]
        if res.fixes:
            lines.append(f"  Applied {len(res.fixes)} fix(es):")
            for fix in res.fixes:
                lines.append(f"    * {fix}")
            if res.output is not None:
                lines.append(f"  Wrote tidied document to {res.output}")
        if res.error is not None:
            lines.append(f"  ERROR: {res.error}")
        elif res.report.is_clean:
            lines.append("  No issues found.")
        else:
            for line in res.report.summary().splitlines():
                lines.append(f"  {line}")
        blocks.append("\n".join(lines))
    return "\n\n".join(blocks)


def _format_json(results: Sequence[_FileResult]) -> str:
    payload = {
        "files": [
            {
                "path": str(res.path),
                "error": res.error,
                "output": str(res.output) if res.output is not None else None,
                "fixes": res.fixes,
                **res.report.to_dict(),
            }
            for res in results
        ]
    }
    return json.dumps(payload, indent=2)


def _format_sarif(results: Sequence[_FileResult]) -> str:
    grouped = [(res.path.as_posix(), res.report) for res in results if res.error is None]
    sarif = lint_report_to_sarif(grouped)
    return json.dumps(sarif, indent=2)


def main(
    argv: Sequence[str] | None = None,
    *,
    stdout: TextIO | None = None,
    stderr: TextIO | None = None,
) -> int:
    """CLI entry point for ``power-docx lint``."""
    out = sys.stdout if stdout is None else stdout
    err = sys.stderr if stderr is None else stderr

    parser = _build_parser()
    try:
        args = parser.parse_args(list(argv) if argv is not None else None)
        outputs = _plan_outputs(parser, args)
    except SystemExit as exc:
        code = exc.code
        return int(code) if isinstance(code, int) else EXIT_USAGE

    min_sev = LintSeverity(args.min_severity)
    results = [
        _check_one(path, fix=args.fix, output=target, min_severity=min_sev)
        for path, target in zip(args.files, outputs)
    ]

    if args.format == "json":
        print(_format_json(results), file=out)
    elif args.format == "sarif":
        print(_format_sarif(results), file=out)
    else:
        print(_format_text(results), file=out)

    # Surface unreadable/unwritable errors to stderr as well when outputting JSON/SARIF
    unreadable = [r for r in results if r.error is not None]
    if unreadable:
        if args.format != "text":
            for r in unreadable:
                print(f"error: {r.error}", file=err)
        return EXIT_USAGE

    if args.fail_on == "never":
        return EXIT_CLEAN

    threshold = _SEVERITY_RANK[args.fail_on]
    for r in results:
        for issue in r.report.issues:
            if _SEVERITY_RANK[issue.severity.value] >= threshold:
                return EXIT_ISSUES
    return EXIT_CLEAN


if __name__ == "__main__":
    raise SystemExit(main())
