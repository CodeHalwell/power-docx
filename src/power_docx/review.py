"""Document review bundle generator and ``power-docx review`` CLI.

Mirrors ``power-pptx review`` for Word documents: combines headless page
rendering (LibreOffice → PDF → PNG page images), labeled contact sheets,
whole-document audit Markdown, lint JSON + SARIF 2.1.0, save/reopen round-trip
verification, and an HTML gallery + JSON manifest into one reviewable folder.

Usage::

    power-docx review report.docx
    power-docx review report.docx --out-dir ./review-out --dpi 150
    power-docx review spec.yaml --out-dir ./review-out --no-render
    power-docx review a.docx b.docx --out-dir ./batch-review
"""

from __future__ import annotations

import argparse
import io
import json
import os
import re
import shutil
import sys
import tempfile
import warnings
from collections.abc import Sequence
from contextlib import suppress
from dataclasses import dataclass
from html import escape
from pathlib import Path
from typing import TYPE_CHECKING, Any, Literal

from power_docx.audit import audit
from power_docx.exceptions import FontMetricsWarning, RendererError, RendererUnavailable
from power_docx.render import (
    DEFAULT_DPI,
    DEFAULT_TIMEOUT_SECONDS,
    _pdf_to_pngs,  # pyright: ignore[reportPrivateUsage]
    _require_soffice,  # pyright: ignore[reportPrivateUsage]
    _run_soffice_pdf,  # pyright: ignore[reportPrivateUsage]
    _soffice_env,  # pyright: ignore[reportPrivateUsage]
    make_contact_sheets,
)

if TYPE_CHECKING:
    from power_docx.document import Document as DocumentObject

__all__ = [
    "ReviewReport",
    "main",
    "parse_page_spec",
    "review_document",
]

FontPolicy = Literal["warn", "error", "ignore"]
_VALID_FONT_POLICIES: frozenset[str] = frozenset({"warn", "error", "ignore"})
_PAGE_IMAGE_RE = re.compile(r"page-\d+\.png")
_CONTACT_SHEET_RE = re.compile(r"contact-\d+\.png")


@dataclass(frozen=True)
class ReviewReport:
    """Result returned by :func:`review_document`."""

    out_dir: Path
    manifest: dict[str, Any]

    @property
    def passed(self) -> bool:
        """``True`` when no blocking review errors occurred."""
        return bool(self.manifest.get("passed", False))

    @property
    def has_errors(self) -> bool:
        """``True`` when one or more blocking errors were recorded."""
        return not self.passed

    @property
    def errors(self) -> list[str]:
        """Blocking error messages recorded in ``manifest.json``."""
        return list(self.manifest.get("errors", []))

    @property
    def warnings(self) -> list[str]:
        """Non-blocking warning messages recorded in ``manifest.json``."""
        return list(self.manifest.get("warnings", []))

    @property
    def pages(self) -> list[Path]:
        """Paths to rendered PNG page images inside :attr:`out_dir`."""
        return [self.out_dir / rel for rel in self.manifest.get("pages", [])]

    @property
    def contact_sheets(self) -> list[Path]:
        """Paths to generated contact sheet PNGs inside :attr:`out_dir`."""
        return [self.out_dir / rel for rel in self.manifest.get("contact_sheets", [])]

    @property
    def pdf_path(self) -> Path | None:
        """Path to rendered ``document.pdf`` if present, else ``None``."""
        candidate = self.out_dir / "document.pdf"
        return candidate if candidate.is_file() else None

    @property
    def audit_path(self) -> Path:
        """Path to ``audit.md`` inside :attr:`out_dir`."""
        return self.out_dir / "audit.md"

    @property
    def manifest_path(self) -> Path:
        """Path to ``manifest.json`` inside :attr:`out_dir`."""
        return self.out_dir / "manifest.json"

    @property
    def index_path(self) -> Path:
        """Path to ``index.html`` inside :attr:`out_dir`."""
        return self.out_dir / "index.html"

    def to_dict(self) -> dict[str, Any]:
        """Return a shallow copy of the review manifest dictionary."""
        return dict(self.manifest)

    def to_json(self, *, indent: int = 2) -> str:
        """Serialize the review manifest as JSON."""
        return json.dumps(self.manifest, indent=indent)


def parse_page_spec(spec: str) -> list[int]:
    """Parse a 1-based page specification like ``'1-3,5'`` into sorted 0-based indices."""
    if not spec or not spec.strip():
        raise ValueError("page specification must not be empty")
    indices: list[int] = []
    for raw_part in spec.split(","):
        part = raw_part.strip()
        if not part:
            continue
        if "-" in part:
            pieces = part.split("-", 1)
            try:
                start = int(pieces[0].strip())
                end = int(pieces[1].strip())
            except ValueError as exc:
                raise ValueError(f"invalid page range {part!r}; expected e.g. '1-3'") from exc
            if start < 1 or end < start:
                raise ValueError(f"invalid page range {part!r}; pages are 1-based and ascending")
            indices.extend(range(start - 1, end))
        else:
            try:
                num = int(part)
            except ValueError as exc:
                raise ValueError(
                    f"invalid page number {part!r}; expected positive integer"
                ) from exc
            if num < 1:
                raise ValueError(f"page numbers are 1-based; got {num}")
            indices.append(num - 1)
    if not indices:
        raise ValueError(f"page specification {spec!r} matched no pages")
    return list(dict.fromkeys(indices))


def _document_bytes(
    source: DocumentObject | str | os.PathLike[str] | bytes,
    *,
    safe: bool,
    base_dir: str | os.PathLike[str] | None,
) -> tuple[bytes, str]:
    """Normalize *source* into ``(docx_bytes, display_name)``."""
    if isinstance(source, bytes):
        return source, "document.docx"

    if isinstance(source, (str, os.PathLike)):
        path = Path(os.fspath(source))
        if not path.is_file():
            raise FileNotFoundError(f"Input file not found: {path}")
        suffix = path.suffix.lower()
        if suffix == ".docx":
            return path.read_bytes(), path.name
        if suffix == ".json":
            from power_docx.compose import from_json

            doc = from_json(path, safe=safe, base_dir=base_dir or path.parent)
            buf = io.BytesIO()
            doc.save(buf)
            return buf.getvalue(), path.name
        if suffix in {".yaml", ".yml"}:
            from power_docx.compose import from_yaml

            doc = from_yaml(path, safe=safe, base_dir=base_dir or path.parent)
            buf = io.BytesIO()
            doc.save(buf)
            return buf.getvalue(), path.name
        raise ValueError(
            f"Unsupported review input {path.name!r}; expected .docx, .json, .yaml, or .yml"
        )

    # Document object
    buf = io.BytesIO()
    source.save(buf)
    title = source.core_properties.title or "document.docx"
    return buf.getvalue(), title


def _clear_previous_run(out_dir: Path) -> None:
    """Remove artifacts generated by an earlier review run in *out_dir*."""
    stale_files = (
        "document.docx",
        "document.pdf",
        "audit.md",
        "lint.json",
        "lint.sarif",
        "manifest.json",
        "REVIEW.md",
        "index.html",
    )
    for name in stale_files:
        p = out_dir / name
        if p.is_file() or p.is_symlink():
            p.unlink()
    for path in list(out_dir.iterdir()):
        if _CONTACT_SHEET_RE.fullmatch(path.name) and (path.is_file() or path.is_symlink()):
            path.unlink()
    pages_dir = out_dir / "pages"
    if pages_dir.is_dir() and not pages_dir.is_symlink():
        for path in list(pages_dir.iterdir()):
            if _PAGE_IMAGE_RE.fullmatch(path.name) and (path.is_file() or path.is_symlink()):
                path.unlink()
        with suppress(OSError):
            pages_dir.rmdir()


def _render_for_review(
    docx_path: Path,
    stage: Path,
    *,
    dpi: int,
    pages: Sequence[int] | None,
    soffice_bin: str | os.PathLike[str] | None,
    pdftoppm_bin: str | os.PathLike[str] | None,
    timeout: float,
    font_dirs: Sequence[str | os.PathLike[str]] | None,
) -> tuple[list[Path], list[Path]]:
    """Run LibreOffice -> PDF -> PNG + contact sheets inside *stage*."""
    soffice = _require_soffice(soffice_bin)
    with tempfile.TemporaryDirectory(prefix="power-docx-review-render-") as tmp:
        work = Path(tmp)
        local_docx = work / "document.docx"
        shutil.copyfile(docx_path, local_docx)
        env = _soffice_env(work, font_dirs)
        pdf = _run_soffice_pdf(soffice, local_docx, work, timeout=timeout, env=env)
        all_pngs = _pdf_to_pngs(
            pdf, work, dpi=dpi, timeout=timeout, pdftoppm_bin=pdftoppm_bin
        )

        selected: list[int]
        if pages is None:
            selected = list(range(len(all_pngs)))
        else:
            selected = []
            for idx in pages:
                if idx < 0 or idx >= len(all_pngs):
                    raise IndexError(
                        f"Requested page {idx + 1} is out of range for "
                        f"{len(all_pngs)}-page rendered PDF"
                    )
                selected.append(idx)

        shutil.copy2(pdf, stage / "document.pdf")
        pages_dir = stage / "pages"
        pages_dir.mkdir()
        saved_pages: list[Path] = []
        for idx in selected:
            dest = pages_dir / f"page-{idx + 1:02d}.png"
            shutil.copy2(all_pngs[idx], dest)
            saved_pages.append(dest)

    sheets = make_contact_sheets(saved_pages, stage)
    return saved_pages, sheets


def _write_review_index(stage: Path, manifest: dict[str, Any]) -> None:
    """Write a self-contained visual review ``index.html`` gallery."""
    cards: list[str] = []
    for rel in manifest["pages"]:
        stem = Path(rel).stem
        label = stem.replace("page-", "Page ")
        cards.append(
            f'<article><h2>{escape(label)}</h2><a href="{escape(rel)}">'
            f'<img src="{escape(rel)}" alt="Rendered {escape(label)}" loading="lazy">'
            f"</a></article>"
        )

    sheet_links = "".join(
        f'<a href="{escape(rel)}">{escape(rel)}</a>' for rel in manifest["contact_sheets"]
    )
    links = [
        ("document.docx", "Word (.docx)"),
        ("document.pdf", "PDF"),
        ("audit.md", "Audit Markdown"),
        ("lint.json", "Lint JSON"),
        ("lint.sarif", "Lint SARIF"),
        ("manifest.json", "Manifest JSON"),
        ("REVIEW.md", "Review Notes"),
    ]
    nav = " &middot; ".join(
        f'<a href="{href}">{label}</a>' for href, label in links if (stage / href).is_file()
    )
    status = "Automated checks passed" if manifest["passed"] else "Automated checks need attention"
    err_items = "".join(f"<li>{escape(e)}</li>" for e in manifest["errors"])
    warn_items = "".join(f"<li>{escape(w)}</li>" for w in manifest["warnings"])
    err_block = f"<h2>Errors</h2><ul class='errors'>{err_items}</ul>" if err_items else ""
    warn_block = f"<h2>Warnings</h2><ul class='warnings'>{warn_items}</ul>" if warn_items else ""
    sheets_block = f"<p>Contact sheets: {sheet_links}</p>" if sheet_links else ""
    pages_block = (
        f"<div class='grid'>{''.join(cards)}</div>"
        if cards
        else "<p><em>No page images rendered (rendering skipped or unavailable).</em></p>"
    )

    rendered_meta = (
        f" &middot; Rendered pages: {manifest['page_count']}"
        if manifest["page_count"] is not None
        else ""
    )
    html = f"""<!doctype html>
<html lang="en">
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{escape(manifest["title"])} — power-docx review</title>
<style>
body{{font:16px/1.6 system-ui,-apple-system,sans-serif;background:#0f172a;color:#e2e8f0;
margin:36px auto;padding:0 24px;max-width:1400px}}
h1{{font-size:32px;margin-bottom:8px}}
a{{color:#93c5fd}}
.meta{{color:#94a3b8;margin-top:0}}
.errors li{{color:#fca5a5}}
.warnings li{{color:#fcd34d}}
.grid{{display:grid;grid-template-columns:repeat(auto-fill,minmax(360px,1fr));gap:24px;margin-top:20px}}
article{{background:#1e293b;padding:16px;border-radius:10px;border:1px solid #334155}}
article h2{{font-size:18px;margin:0 0 10px}}
img{{width:100%;display:block;border:1px solid #475569;border-radius:6px;background:#fff}}
</style>
<h1>{escape(manifest["title"])}</h1>
<p class="meta">{status} &middot; Visual review: <strong>pending</strong> &middot;
Estimated pages: {manifest["estimated_page_count"]}{rendered_meta}</p>
<p>{nav}</p>
{sheets_block}
{err_block}
{warn_block}
{pages_block}
</html>
"""
    (stage / "index.html").write_text(html, encoding="utf-8")


def _write_review_markdown(stage: Path, manifest: dict[str, Any]) -> None:
    rendered_label = (
        manifest["page_count"] if manifest["page_count"] is not None else "not rendered"
    )
    lines = [
        f"# Visual review pending — {manifest['title']}",
        "",
        "Inspect every rendered page and contact sheet for layout, typography,",
        "wrapping, table alignment, header/footer consistency, and page breaks.",
        "Automated lint/audit checks are supporting evidence, not a substitute",
        "for visual inspection.",
        "",
        f"- **Automated status**: {'PASS' if manifest['passed'] else 'FAIL'}",
        f"- **Estimated pages**: {manifest['estimated_page_count']}",
        f"- **Rendered pages**: {rendered_label}",
        "- **Audit report**: `audit.md`",
        "- **Validation bundle**: `manifest.json`, `lint.json`, `lint.sarif`",
    ]
    if manifest["contact_sheets"]:
        lines.append(f"- **Contact sheets**: {', '.join(manifest['contact_sheets'])}")
    if manifest["errors"]:
        lines += ["", "## Blocking errors", ""]
        lines.extend(f"- {err}" for err in manifest["errors"])
    if manifest["warnings"]:
        lines += ["", "## Warnings", ""]
        lines.extend(f"- {warn}" for warn in manifest["warnings"])
    (stage / "REVIEW.md").write_text("\n".join(lines) + "\n", encoding="utf-8")


def review_document(
    source: DocumentObject | str | os.PathLike[str] | bytes,
    *,
    out_dir: str | os.PathLike[str],
    dpi: int = DEFAULT_DPI,
    render: bool = True,
    pages: Sequence[int] | None = None,
    soffice_bin: str | os.PathLike[str] | None = None,
    pdftoppm_bin: str | os.PathLike[str] | None = None,
    timeout: float = DEFAULT_TIMEOUT_SECONDS,
    font_dirs: Sequence[str | os.PathLike[str]] | None = None,
    font_policy: FontPolicy = "warn",
    fail_on_warnings: bool = False,
    check_schema: bool = True,
    safe: bool = True,
    base_dir: str | os.PathLike[str] | None = None,
) -> ReviewReport:
    """Generate a complete review bundle (pages, contact sheets, audit, lint, manifest).

    Parameters
    ----------
    source
        A :class:`~power_docx.document.Document`, path to a ``.docx`` / ``.json`` /
        ``.yaml`` file, or raw ``.docx`` bytes.
    out_dir
        Destination folder for the review bundle (created if absent).
    dpi
        Rasterization resolution for rendered page PNGs (default ``150``).
    render
        When ``True`` (default), converts the document via LibreOffice + Poppler
        (or ``pypdfium2``) and builds contact sheets. Pass ``False`` to generate
        only the static audit, lint, SARIF, and round-trip validation bundle.
    pages
        Optional 0-based page indices to include in rendered output.
    font_policy
        ``"warn"`` (default), ``"error"``, or ``"ignore"`` for missing local fonts
        detected during page estimation / audit.
    fail_on_warnings
        When ``True``, lint warnings and missing fonts fail the review.
    safe, base_dir
        Passed through to ``from_json`` / ``from_yaml`` when *source* is a
        declarative spec file.
    """
    from power_docx.api import Document as open_document
    from power_docx.text.fonts import register_font_dir

    if font_policy not in _VALID_FONT_POLICIES:
        raise ValueError(
            f"font_policy must be one of {sorted(_VALID_FONT_POLICIES)}; got {font_policy!r}"
        )
    if isinstance(dpi, bool) or not isinstance(dpi, int) or dpi <= 0:  # pyright: ignore[reportUnnecessaryIsInstance]
        raise ValueError(f"dpi must be a positive integer; got {dpi!r}")
    if isinstance(timeout, bool) or timeout <= 0:
        raise ValueError(f"timeout must be positive; got {timeout!r}")

    if font_dirs:
        for directory in font_dirs:
            dpath = Path(os.fspath(directory))
            if not dpath.is_dir():
                raise ValueError(f"font_dir {dpath} is not an existing directory")
            register_font_dir(dpath)

    out = Path(os.fspath(out_dir)).resolve()
    if (
        isinstance(source, (str, os.PathLike))
        and Path(os.fspath(source)).resolve() == (out / "document.docx").resolve()
    ):
        raise ValueError("Review output cannot overwrite its input document")

    from power_docx.validation import iter_schema_violations, roundtrip_changes

    data, input_label = _document_bytes(source, safe=safe, base_dir=base_dir)
    doc = open_document(io.BytesIO(data))

    # 1. Save/reopen round-trip validation (semantic part fidelity)
    roundtrip_ok = True
    roundtrip_error: str | None = None
    roundtrip_changed: list[str] = []
    try:
        rt_buf = io.BytesIO()
        doc.save(rt_buf)
        resaved = rt_buf.getvalue()
        _ = open_document(io.BytesIO(resaved))
        roundtrip_changed = roundtrip_changes(data, resaved)
        if roundtrip_changed:
            roundtrip_ok = False
            roundtrip_error = (
                "Save/reopen changed package parts: " + ", ".join(roundtrip_changed)
            )
    except Exception as exc:
        roundtrip_ok = False
        roundtrip_error = f"{type(exc).__name__}: {exc}"

    # 1b. OOXML XSD & package-structural validation
    schema_violations: list[tuple[str, str]] = []
    if check_schema:
        schema_violations = list(iter_schema_violations(data))

    # 2. Whole-document audit & lint
    audit_report = audit(doc)
    lint_report = audit_report.lint_report

    # 3. Page estimation + missing-font inspection (suppress FontMetricsWarning)
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", FontMetricsWarning)
        page_est = doc.estimate_pages()
    missing_fonts = sorted(set(page_est.fallback_fonts))

    errors: list[str] = []
    warnings_list: list[str] = []

    if schema_violations:
        errors.append(
            f"OOXML schema/package validation found {len(schema_violations)} violation(s)"
        )
    if not roundtrip_ok:
        errors.append(f"Round-trip save/reopen failed: {roundtrip_error}")
    if lint_report.has_errors:
        errors.append(f"Document lint found {len(lint_report.errors)} error(s)")
    if audit_report.broken_images:
        errors.append(f"Broken images: {', '.join(audit_report.broken_images)}")
    if audit_report.empty_sections:
        warnings_list.append(
            f"Empty section(s): {', '.join(str(i) for i in audit_report.empty_sections)}"
        )
    if lint_report.warnings:
        warnings_list.append(f"Document lint found {len(lint_report.warnings)} warning(s)")
    if audit_report.font_warnings:
        warnings_list.append(
            f"Uncommon font families referenced: {', '.join(audit_report.font_warnings)}"
        )
    if audit_report.size_warnings:
        warnings_list.append(
            f"{len(audit_report.size_warnings)} large embedded image(s) exceeded size threshold"
        )
    if font_policy != "ignore" and missing_fonts:
        msg = f"Missing native fonts on this machine: {', '.join(missing_fonts)}"
        if font_policy == "error":
            errors.append(msg)
        else:
            warnings_list.append(msg)

    if fail_on_warnings and warnings_list:
        errors.append("Warnings are configured to fail this review (--fail-on-warnings)")

    title = doc.core_properties.title or input_label
    manifest: dict[str, Any] = {
        "title": title,
        "input": input_label,
        "passed": False,
        "visual_review": "pending",
        "rendered": False,
        "render_error": None,
        "renderer": "LibreOffice PDF + Poppler or PDFium" if render else "disabled (--no-render)",
        "dpi": dpi,
        "page_count": None,
        "estimated_page_count": page_est.page_count,
        "pages": [],
        "contact_sheets": [],
        "missing_fonts": missing_fonts,
        "schema_checked": check_schema,
        "schema_violations": [[part, msg] for part, msg in schema_violations],
        "roundtrip": {
            "ok": roundtrip_ok,
            "changed_parts": roundtrip_changed,
            "error": roundtrip_error,
        },
        "audit": audit_report.to_dict(),
        "lint": lint_report.to_dict(),
        "errors": errors,
        "warnings": warnings_list,
    }

    out.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="power-docx-review-stage-", dir=out.parent) as tmp:
        stage = Path(tmp)
        staged_docx = stage / "document.docx"
        staged_docx.write_bytes(data)

        if render:
            try:
                rendered_pages, sheets = _render_for_review(
                    staged_docx,
                    stage,
                    dpi=dpi,
                    pages=pages,
                    soffice_bin=soffice_bin,
                    pdftoppm_bin=pdftoppm_bin,
                    timeout=timeout,
                    font_dirs=font_dirs,
                )
                manifest["rendered"] = True
                manifest["page_count"] = len(rendered_pages)
                manifest["pages"] = [p.relative_to(stage).as_posix() for p in rendered_pages]
                manifest["contact_sheets"] = [s.relative_to(stage).as_posix() for s in sheets]
            except (RendererUnavailable, RendererError, Exception) as exc:
                err_msg = f"{type(exc).__name__}: {exc}"
                manifest["render_error"] = err_msg
                errors.append(err_msg)

        manifest["passed"] = len(errors) == 0

        # Emit audit Markdown, lint JSON + SARIF, manifest, REVIEW.md, index.html
        audit_md = audit_report.markdown() + "\n"
        (stage / "audit.md").write_text(audit_md, encoding="utf-8")
        (stage / "lint.json").write_text(lint_report.to_json() + "\n", encoding="utf-8")
        (stage / "lint.sarif").write_text(
            json.dumps(lint_report.to_sarif(artifact_uri=input_label), indent=2) + "\n",
            encoding="utf-8",
        )
        (stage / "manifest.json").write_text(
            json.dumps(manifest, indent=2) + "\n", encoding="utf-8"
        )
        _write_review_markdown(stage, manifest)
        _write_review_index(stage, manifest)

        out.mkdir(parents=True, exist_ok=True)
        _clear_previous_run(out)
        shutil.copytree(stage, out, dirs_exist_ok=True)

    return ReviewReport(out_dir=out, manifest=manifest)


# ---------------------------------------------------------------------------
# CLI (`power-docx review`)
# ---------------------------------------------------------------------------


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="power-docx review",
        description=(
            "Render .docx (or JSON/YAML compose spec) pages to PNGs + contact sheets "
            "and emit an audit/lint/SARIF validation bundle."
        ),
    )
    parser.add_argument(
        "inputs",
        nargs="+",
        type=Path,
        help="One or more .docx, .json, .yaml, or .yml files to review",
    )
    parser.add_argument(
        "-o",
        "--out-dir",
        type=Path,
        default=None,
        help=(
            "Output directory for the review bundle "
            "(default: <stem>-review for one input, or ./review-out for multiple)"
        ),
    )
    parser.add_argument("--dpi", type=int, default=DEFAULT_DPI, help="Render DPI (default: 150)")
    parser.add_argument(
        "--pages",
        type=str,
        default=None,
        help="Optional 1-based page filter (e.g. '1-3,5')",
    )
    parser.add_argument("--soffice-bin", type=str, default=None, help="Path to LibreOffice soffice")
    parser.add_argument("--pdftoppm-bin", type=str, default=None, help="Path to Poppler pdftoppm")
    parser.add_argument(
        "--timeout",
        type=float,
        default=float(DEFAULT_TIMEOUT_SECONDS),
        help="Subprocess timeout in seconds (default: 120)",
    )
    parser.add_argument(
        "--no-render",
        action="store_true",
        help="Skip LibreOffice/Poppler rendering and emit audit + lint + validation bundle only",
    )
    parser.add_argument(
        "--font-dir",
        action="append",
        type=Path,
        default=[],
        help="Extra font directory for measurement and LibreOffice rendering (repeatable)",
    )
    parser.add_argument(
        "--font-policy",
        choices=["warn", "error", "ignore"],
        default="warn",
        help="How to treat missing local fonts (default: warn)",
    )
    parser.add_argument(
        "--fail-on-warnings",
        action="store_true",
        help="Fail review when lint warnings or missing fonts are present",
    )
    parser.add_argument(
        "--unsafe",
        action="store_true",
        help="Allow untrusted paths/YAML aliases when building JSON/YAML specs (default: safe)",
    )
    parser.add_argument(
        "--base-dir",
        type=Path,
        default=None,
        help="Base directory for resolving relative paths in JSON/YAML specs",
    )
    return parser


def _say(stream: Any, text: str) -> None:
    try:
        stream.write(text + "\n")
    except UnicodeEncodeError:
        encoding = getattr(stream, "encoding", None) or "ascii"
        stream.write((text + "\n").encode(encoding, "backslashreplace").decode(encoding))
    stream.flush()


def _write_failure(target: Path, path: Path, exc: Exception, record: dict[str, Any]) -> None:
    target.mkdir(parents=True, exist_ok=True)
    (target / "manifest.json").write_text(json.dumps(record, indent=2) + "\n", encoding="utf-8")
    (target / "index.html").write_text(
        "<!doctype html><meta charset='utf-8'><title>Review failed</title>"
        f"<h1>{escape(path.name)}</h1><p>{escape(str(exc))}</p>"
        "<a href='manifest.json'>Failure details</a>\n",
        encoding="utf-8",
    )


def _write_batch_index(
    out_dir: Path, inputs: Sequence[Path], results: Sequence[dict[str, Any]]
) -> None:
    (out_dir / "batch.json").write_text(json.dumps(results, indent=2) + "\n", encoding="utf-8")
    items = "".join(
        f'<li><a href="{escape(path.stem)}/index.html">{escape(path.name)}</a>: '
        f"{'PASS' if res['passed'] else 'FAIL'}</li>"
        for path, res in zip(inputs, results)
    )
    (out_dir / "index.html").write_text(
        "<!doctype html><meta charset='utf-8'><title>Document reviews</title>"
        f"<h1>Document reviews</h1><ul>{items}</ul>"
        "<a href='batch.json'>Batch results</a>\n",
        encoding="utf-8",
    )


def main(argv: Sequence[str] | None = None) -> int:
    """Entry point for ``power-docx review``."""
    parser = _build_parser()
    args = parser.parse_args(list(argv) if argv is not None else None)

    for directory in args.font_dir:
        if not directory.is_dir():
            parser.error(f"--font-dir {directory} is not a directory")

    parsed_pages: list[int] | None = None
    if args.pages is not None:
        try:
            parsed_pages = parse_page_spec(args.pages)
        except ValueError as exc:
            parser.error(str(exc))

    inputs: list[Path] = list(args.inputs)
    if len(inputs) > 1:
        stems = [p.stem for p in inputs]
        if len(set(stems)) != len(stems):
            parser.error("Batch inputs must have distinct basenames")

    if args.out_dir is not None:
        out_root = args.out_dir
    elif len(inputs) == 1:
        out_root = inputs[0].parent / f"{inputs[0].stem}-review"
    else:
        out_root = Path("review-out")

    results: list[dict[str, Any]] = []
    for path in inputs:
        target = out_root / path.stem if len(inputs) > 1 else out_root
        try:
            report = review_document(
                path,
                out_dir=target,
                dpi=args.dpi,
                render=not args.no_render,
                pages=parsed_pages,
                soffice_bin=args.soffice_bin,
                pdftoppm_bin=args.pdftoppm_bin,
                timeout=args.timeout,
                font_dirs=args.font_dir or None,
                font_policy=args.font_policy,
                fail_on_warnings=args.fail_on_warnings,
                safe=not args.unsafe,
                base_dir=args.base_dir,
            )
        except Exception as exc:
            failure = {"input": str(path), "passed": False, "error": str(exc)}
            results.append(failure)
            _write_failure(target, path, exc, failure)
            _say(sys.stderr, f"{path.name}: FAIL - {exc}")
            continue

        results.append(
            {
                "input": str(path),
                "passed": report.passed,
                "directory": str(target),
                "rendered": report.manifest["rendered"],
                "page_count": report.manifest["page_count"],
                "estimated_page_count": report.manifest["estimated_page_count"],
                "errors": report.errors,
            }
        )
        status = "PASS" if report.passed else "FAIL"
        _say(sys.stdout, f"{path.name}: {status} - {target / 'index.html'}")

    out_root.mkdir(parents=True, exist_ok=True)
    if len(inputs) > 1:
        _write_batch_index(out_root, inputs, results)

    return 1 if any(not rec["passed"] for rec in results) else 0


if __name__ == "__main__":
    raise SystemExit(main())
