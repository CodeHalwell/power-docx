"""Bug-surfacing harness for the power-docx stress-test suite.

Each stress script exposes ``build() -> Document``. This harness runs every
script through five independent checks, catching (never re-raising) failures
so a single run surfaces every bug:

1. **build**      — ``build()`` executes cleanly.
2. **lint**       — ``doc.lint()`` produces zero error-severity issues.
3. **round-trip** — save → reopen → save yields zero semantic diffs via
                    :func:`power_docx.validation.roundtrip_changes`.
4. **reopen**     — the saved ``.docx`` reopens cleanly via ``Document(...)``.
5. **schema**     — every XML part & relationship validates against the bundled
                    ISO/IEC 29500 XSDs via
                    :func:`power_docx.validation.iter_schema_violations`.

Optionally (``--render``), page 1 of each document is rendered to PNG via
LibreOffice when available.

Run::

    python examples/stress_test/_harness.py            # build + check all
    python examples/stress_test/_harness.py 01 05      # matching prefixes only
    python examples/stress_test/_harness.py --render   # also render page 1 PNG
"""

from __future__ import annotations

import argparse
import importlib.util
import io
import sys
import traceback
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

HERE = Path(__file__).parent
OUT = HERE / "_out"
REPO_ROOT = HERE.parents[1]
for _p in (str(HERE), str(REPO_ROOT), str(REPO_ROOT / "src")):
    if _p not in sys.path:
        sys.path.insert(0, _p)

from power_docx import Document  # noqa: E402
from power_docx.render import render_page, renderer_available  # noqa: E402
from power_docx.validation import (  # noqa: E402
    document_bytes,
    iter_schema_violations,
    roundtrip_changes,
    schema_validation_available,
)


@dataclass
class StressResult:
    """Collected pass/fail checks for a single stress-test script."""

    name: str
    build_ok: bool = False
    lint_ok: bool = False
    roundtrip_ok: bool = False
    reopen_ok: bool = False
    schema_ok: bool = False
    render_ok: bool | None = None
    lint_errors: int = 0
    lint_warnings: int = 0
    changed_parts: list[str] = field(default_factory=list)
    schema_violations: list[tuple[str, str]] = field(default_factory=list)
    error: str | None = None

    @property
    def passed(self) -> bool:
        core_ok = (
            self.build_ok
            and self.lint_ok
            and self.roundtrip_ok
            and self.reopen_ok
            and self.schema_ok
        )
        if self.render_ok is False:
            return False
        return core_ok


def discover_scripts(filters: list[str] | None = None) -> list[Path]:
    """Return sorted ``NN_*.py`` stress scripts in ``examples/stress_test/``."""
    scripts = sorted(
        p
        for p in HERE.glob("[0-9][0-9]_*.py")
        if p.is_file() and not p.name.startswith("_")
    )
    if not filters:
        return scripts
    return [p for p in scripts if any(f in p.stem for f in filters)]


def _load_build_fn(script: Path) -> Any:
    spec = importlib.util.spec_from_file_location(f"stress_{script.stem}", script)
    if spec is None or spec.loader is None:
        raise RuntimeError(f"Unable to load stress script: {script}")
    mod = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = mod
    spec.loader.exec_module(mod)
    build_fn = getattr(mod, "build", None)
    if not callable(build_fn):
        raise AttributeError(f"{script.name} must define a callable build() -> Document")
    return build_fn


def run_script(
    script: Path,
    *,
    out_dir: Path | None = None,
    render: bool = False,
) -> StressResult:
    """Execute *script* and run all five validation gates (plus optional render)."""
    res = StressResult(name=script.stem)
    try:
        build_fn = _load_build_fn(script)
        doc = build_fn()
        res.build_ok = True
    except Exception:
        res.error = traceback.format_exc()
        return res

    # 1. Lint gate
    try:
        lint_report = doc.lint()
        res.lint_errors = len(lint_report.errors)
        res.lint_warnings = len(lint_report.warnings)
        res.lint_ok = not lint_report.has_errors
    except Exception:
        res.error = traceback.format_exc()
        return res

    # 2. Save + write artifact + reopen + round-trip gate
    try:
        save1 = document_bytes(doc)
        if out_dir is not None:
            out_dir.mkdir(parents=True, exist_ok=True)
            (out_dir / f"{script.stem}.docx").write_bytes(save1)

        reopened = Document(io.BytesIO(save1))
        res.reopen_ok = True

        save2 = document_bytes(reopened)
        changed = roundtrip_changes(save1, save2)
        res.changed_parts = changed
        res.roundtrip_ok = len(changed) == 0

        # Confirm second save also reopens cleanly
        _ = Document(io.BytesIO(save2))
    except Exception:
        res.error = traceback.format_exc()
        return res

    # 3. ISO/IEC 29500 XSD + package integrity gate
    try:
        if not schema_validation_available():
            raise RuntimeError("Bundled OOXML XSD schemas are unavailable")
        violations = list(iter_schema_violations(save1))
        res.schema_violations = violations
        res.schema_ok = len(violations) == 0
    except Exception:
        res.error = traceback.format_exc()
        return res

    # 4. Optional headless render check
    if render:
        if renderer_available():
            try:
                png_bytes = render_page(save1, page_index=0, dpi=110, return_bytes=True)
                if out_dir is not None and isinstance(png_bytes, bytes):
                    (out_dir / f"{script.stem}_page1.png").write_bytes(png_bytes)
                res.render_ok = True
            except Exception:
                res.render_ok = False
                res.error = traceback.format_exc()
        else:
            res.render_ok = None

    return res


def run_suite(
    filters: list[str] | None = None,
    *,
    out_dir: Path | None = None,
    render: bool = False,
) -> list[StressResult]:
    """Run all matching stress scripts and return their :class:`StressResult` list."""
    scripts = discover_scripts(filters)
    return [run_script(script, out_dir=out_dir, render=render) for script in scripts]


def _fmt_flag(ok: bool | None) -> str:
    if ok is None:
        return "SKIP"
    return "PASS" if ok else "FAIL"


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Run the power-docx stress-test suite (build/lint/round-trip/reopen/schema)."
    )
    parser.add_argument("filters", nargs="*", help="Optional script prefix filters (e.g. 01 05)")
    parser.add_argument(
        "--out-dir",
        type=Path,
        default=OUT,
        help="Directory to save generated .docx artifacts (default: examples/stress_test/_out)",
    )
    parser.add_argument(
        "--render",
        action="store_true",
        help="Also render page 1 via LibreOffice when available",
    )
    args = parser.parse_args(argv)

    results = run_suite(args.filters or None, out_dir=args.out_dir, render=args.render)
    if not results:
        print("No matching stress scripts found.")
        return 2

    header = f"{'Script':<42} {'Build':<6} {'Lint':<6} {'RT':<6} {'Open':<6} {'XSD':<6}"
    if args.render:
        header += f" {'Render':<6}"
    print(header)
    print("-" * len(header))
    for r in results:
        row = (
            f"{r.name:<42} {_fmt_flag(r.build_ok):<6} {_fmt_flag(r.lint_ok):<6} "
            f"{_fmt_flag(r.roundtrip_ok):<6} {_fmt_flag(r.reopen_ok):<6} "
            f"{_fmt_flag(r.schema_ok):<6}"
        )
        if args.render:
            row += f" {_fmt_flag(r.render_ok):<6}"
        print(row)
        if not r.passed:
            if r.error:
                print(r.error)
            if r.changed_parts:
                print(f"  round-trip changed parts: {r.changed_parts}")
            if r.schema_violations:
                print(f"  schema violations ({len(r.schema_violations)}):")
                for part, msg in r.schema_violations[:5]:
                    print(f"    - {part}: {msg}")

    failed = [r for r in results if not r.passed]
    print(f"\n{len(results) - len(failed)}/{len(results)} stress scripts passed.")
    return 0 if not failed else 1


if __name__ == "__main__":
    raise SystemExit(main())
