"""Headless rendering of ``.docx`` documents to PDF and PNG page images.

Converts a :class:`~power_docx.document.Document` (or ``.docx`` file path /
bytes) through LibreOffice Writer headless (``soffice --convert-to pdf``) and
rasterizes pages to PNG via Poppler's ``pdftoppm`` (with optional ``pypdfium2``
fallback). External tools are **optional dependencies**: if LibreOffice or a
PDF rasterizer is missing, :class:`~power_docx.exceptions.RendererUnavailable`
is raised with clear installation instructions and the ``POWER_DOCX_SOFFICE``
environment variable hint.

Security & hygiene:

* Each LibreOffice invocation gets a private temporary ``UserInstallation``
  profile seeded with ``BlockUntrustedRefererLinks=true``,
  ``MacroSecurityLevel=3``, and ``DisableMacrosExecution=true`` so untrusted
  documents cannot execute macros or pull external file links, and concurrent
  runs never collide on the user's shared LibreOffice lock file.
* Subprocesses run in their own process group so timeouts or interrupts kill
  the entire ``soffice`` launcher + ``soffice.bin`` tree cleanly.
* Folders registered with :func:`~power_docx.text.fonts.register_font_dir`,
  :func:`~power_docx.text.fonts.register_font_family`, ``POWER_DOCX_FONT_DIRS``,
  or the per-call *font_dirs* parameter are handed to LibreOffice via a
  temporary ``FONTCONFIG_FILE``.
"""

from __future__ import annotations

import os
import re
import shutil
import signal
import subprocess
import sys
import tempfile
from collections.abc import Iterable, Sequence
from contextlib import suppress
from pathlib import Path
from typing import TYPE_CHECKING, Any, Literal, overload
from xml.sax.saxutils import escape

from PIL import Image, ImageDraw, ImageFont

from power_docx.exceptions import RendererError, RendererUnavailable

if TYPE_CHECKING:
    from power_docx.document import Document as DocumentObject

__all__ = [
    "DEFAULT_DPI",
    "DEFAULT_TIMEOUT_SECONDS",
    "SOFFICE_ENV",
    "RendererError",
    "RendererUnavailable",
    "find_pdftoppm",
    "find_soffice",
    "make_contact_sheets",
    "render_page",
    "render_pages",
    "render_to_pdf",
    "renderer_available",
]

#: Environment variable pointing directly to the LibreOffice ``soffice`` binary.
SOFFICE_ENV = "POWER_DOCX_SOFFICE"

#: Default timeout (seconds) for each LibreOffice / Poppler subprocess step.
DEFAULT_TIMEOUT_SECONDS = 120

#: Default rasterization resolution in dots per inch (150 DPI ≈ 1275×1650 for Letter).
DEFAULT_DPI = 150

_SYSTEM_FONTCONFIG_FILES: tuple[str, ...] = (
    "/etc/fonts/fonts.conf",
    "/opt/homebrew/etc/fonts/fonts.conf",
    "/usr/local/etc/fonts/fonts.conf",
)

_NATURAL_SORT_RE = re.compile(r"(\d+)")

# Hardened LibreOffice user profile settings: disable macros and block external
# link loading (e.g. TargetMode="External" file:/// targets) during rendering.
_PROFILE_SETTINGS = """\
<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry"\
 xmlns:xs="http://www.w3.org/2001/XMLSchema"\
 xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Common/Security/Scripting">\
<prop oor:name="BlockUntrustedRefererLinks" oor:op="fuse"><value>true</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting">\
<prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting">\
<prop oor:name="DisableMacrosExecution" oor:op="fuse"><value>true</value></prop></item>
</oor:items>
"""


# ---------------------------------------------------------------------------
# Binary discovery
# ---------------------------------------------------------------------------


def find_soffice(soffice_bin: str | os.PathLike[str] | None = None) -> str | None:
    """Locate the LibreOffice ``soffice`` executable, or return ``None`` if not found.

    Search order:

    1. Explicit *soffice_bin* argument (if provided; raises :class:`RendererUnavailable`
       if it does not resolve to an executable file).
    2. ``POWER_DOCX_SOFFICE`` environment variable (raises :class:`RendererUnavailable`
       if set to a non-existent path).
    3. ``soffice`` / ``libreoffice`` on ``PATH``.
    4. Standard macOS and Windows LibreOffice install paths.
    """
    if soffice_bin is not None:
        raw = os.fspath(soffice_bin)
        resolved = shutil.which(raw) or (raw if os.path.isfile(raw) else None)
        if resolved is None:
            raise RendererUnavailable(
                f"Specified soffice_bin {raw!r} was not found. Provide a valid path to "
                f"LibreOffice's soffice binary or set {SOFFICE_ENV}."
            )
        return os.path.abspath(resolved)

    env_val = os.environ.get(SOFFICE_ENV, "").strip()
    if env_val:
        resolved = shutil.which(env_val) or (env_val if os.path.isfile(env_val) else None)
        if resolved is None:
            raise RendererUnavailable(
                f"{SOFFICE_ENV}={env_val!r} does not point to an existing executable. "
                f"Update {SOFFICE_ENV} or install LibreOffice."
            )
        return os.path.abspath(resolved)

    for candidate in ("soffice", "libreoffice"):
        found = shutil.which(candidate)
        if found:
            return found

    platform_paths: tuple[str, ...]
    if sys.platform == "darwin":
        platform_paths = (
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
            os.path.expanduser("~/Applications/LibreOffice.app/Contents/MacOS/soffice"),
        )
    elif sys.platform == "win32":
        platform_paths = (
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        )
    else:
        platform_paths = (
            "/usr/bin/soffice",
            "/usr/bin/libreoffice",
            "/usr/local/bin/soffice",
        )

    for path in platform_paths:
        if _is_executable_file(path):
            return path
    return None


def _is_executable_file(path: str) -> bool:
    """Return ``True`` when *path* exists as a regular executable file."""
    return os.path.isfile(path) and os.access(path, os.X_OK)


def find_pdftoppm(pdftoppm_bin: str | os.PathLike[str] | None = None) -> str | None:
    """Locate Poppler's ``pdftoppm`` executable, or return ``None`` if absent."""
    if pdftoppm_bin is not None:
        raw = os.fspath(pdftoppm_bin)
        resolved = shutil.which(raw) or (raw if os.path.isfile(raw) else None)
        if resolved is None:
            raise RendererUnavailable(
                f"Specified pdftoppm_bin {raw!r} was not found. Install Poppler "
                "(e.g. `sudo apt-get install poppler-utils` or `brew install poppler`)."
            )
        return os.path.abspath(resolved)
    return shutil.which("pdftoppm")


def _has_pypdfium2() -> bool:
    try:
        import pypdfium2  # type: ignore[import-not-found]  # noqa: F401
    except ImportError:
        return False
    return True


def _require_soffice(soffice_bin: str | os.PathLike[str] | None = None) -> str:
    found = find_soffice(soffice_bin)
    if found is None:
        raise RendererUnavailable(
            "LibreOffice ('soffice') is required to render .docx files to PDF/PNG, "
            "but was not found on PATH. Install LibreOffice "
            "(Linux: `sudo apt-get install libreoffice`, "
            "macOS: `brew install --cask libreoffice`), "
            f"or set {SOFFICE_ENV}=/path/to/soffice."
        )
    return found


def renderer_available(
    *,
    soffice_bin: str | os.PathLike[str] | None = None,
    pdftoppm_bin: str | os.PathLike[str] | None = None,
) -> bool:
    """Return ``True`` when LibreOffice and a PDF rasterizer (``pdftoppm`` or ``pypdfium2``) exist.

    Never raises :class:`RendererUnavailable`; returns ``False`` if any required
    binary is missing or an explicit path does not exist.
    """
    try:
        has_lo = find_soffice(soffice_bin) is not None
        has_pdf = find_pdftoppm(pdftoppm_bin) is not None or _has_pypdfium2()
    except RendererUnavailable:
        return False
    return has_lo and has_pdf


# ---------------------------------------------------------------------------
# Subprocess, profile, and fontconfig plumbing
# ---------------------------------------------------------------------------


def _natural_sort_key(path: Path) -> tuple[int | str, ...]:
    parts = _NATURAL_SORT_RE.split(path.name)
    return tuple((int(p) if p.isdigit() else p) for p in parts)


def _seed_profile(profile: Path) -> None:
    settings = profile / "user" / "registrymodifications.xcu"
    if settings.exists():
        return
    settings.parent.mkdir(parents=True, exist_ok=True)
    settings.write_text(_PROFILE_SETTINGS, encoding="utf-8")


def _soffice_env(
    work_dir: Path,
    font_dirs: Iterable[str | os.PathLike[str]] | None = None,
) -> dict[str, str] | None:
    """Build a ``FONTCONFIG_FILE`` environment for LibreOffice when custom fonts exist."""
    from power_docx.text.fonts import FontFiles, registered_font_dirs, registered_font_files

    extra: list[str] = []
    for directory in font_dirs or ():
        path = os.path.abspath(str(os.fspath(directory)))
        if not os.path.isdir(path):
            raise ValueError(f"Font directory {path!r} does not exist")
        extra.append(path)
    extra.extend(registered_font_dirs())
    files = registered_font_files()
    if files:
        copies = work_dir / ".fontconfig" / "files"
        copies.mkdir(parents=True, exist_ok=True)
        for idx, font_file in enumerate(files):
            shutil.copyfile(font_file, copies / f"{idx}-{os.path.basename(font_file)}")
        extra.append(str(copies))
    extra = list(dict.fromkeys(extra))
    if not extra:
        return None

    current = os.environ.get("FONTCONFIG_FILE")
    includes = [current] if current else list(_SYSTEM_FONTCONFIG_FILES)
    system_dirs = [
        d
        for d in FontFiles._font_directories()  # pyright: ignore[reportPrivateUsage]
        if os.path.isdir(d)
    ]
    conf_dir = work_dir / ".fontconfig"
    conf_dir.mkdir(parents=True, exist_ok=True)
    lines = [
        '<?xml version="1.0"?>',
        '<!DOCTYPE fontconfig SYSTEM "fonts.dtd">',
        "<fontconfig>",
    ]
    lines += [f'  <include ignore_missing="yes">{escape(f)}</include>' for f in includes]
    lines += [f"  <dir>{escape(d)}</dir>" for d in dict.fromkeys([*system_dirs, *extra])]
    lines += [f"  <cachedir>{escape(str(conf_dir / 'cache'))}</cachedir>", "</fontconfig>"]
    conf = conf_dir / "fonts.conf"
    conf.write_text("\n".join(lines) + "\n", encoding="utf-8")

    env = dict(os.environ)
    env["FONTCONFIG_FILE"] = str(conf)
    return env


def _kill_process_tree(process: subprocess.Popen[bytes]) -> None:
    if sys.platform == "win32":
        with suppress(OSError, subprocess.SubprocessError):
            subprocess.run(
                ["taskkill", "/F", "/T", "/PID", str(process.pid)],
                capture_output=True,
                check=False,
                timeout=30,
            )
    else:
        with suppress(OSError):
            os.killpg(process.pid, signal.SIGKILL)
    with suppress(OSError):
        process.kill()


def _run(
    cmd: Sequence[str],
    *,
    timeout: float,
    env: dict[str, str] | None = None,
) -> subprocess.CompletedProcess[bytes]:
    with subprocess.Popen(
        list(cmd),
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        env=env,
        start_new_session=True,
    ) as process:
        try:
            stdout, stderr = process.communicate(timeout=timeout)
        except subprocess.TimeoutExpired:
            _kill_process_tree(process)
            raise RendererError(
                f"{Path(cmd[0]).name} did not finish within {timeout} seconds and was stopped; "
                "pass a larger timeout= if the document needs longer to convert."
            ) from None
        except BaseException:
            _kill_process_tree(process)
            raise
    return subprocess.CompletedProcess(list(cmd), process.returncode, stdout, stderr)


def _materialize_docx(
    doc_or_path: DocumentObject | str | os.PathLike[str] | bytes,
    dest: Path,
) -> Path:
    """Write *doc_or_path* to *dest* as a standalone ``.docx`` file."""
    if isinstance(doc_or_path, bytes):
        dest.write_bytes(doc_or_path)
        return dest
    if isinstance(doc_or_path, (str, os.PathLike)):
        src = Path(os.fspath(doc_or_path))
        if not src.is_file():
            raise FileNotFoundError(f"Document file not found: {src}")
        shutil.copyfile(src, dest)
        return dest
    # Document object
    doc_or_path.save(str(dest))
    return dest


def _run_soffice_pdf(
    soffice: str,
    docx_path: Path,
    out_dir: Path,
    *,
    timeout: float,
    env: dict[str, str] | None = None,
) -> Path:
    """Convert *docx_path* to PDF in *out_dir* via headless LibreOffice."""
    profile = out_dir / ".lo-profile"
    _seed_profile(profile)
    profile_uri = profile.resolve().as_uri()
    cmd = [
        soffice,
        "--headless",
        "--norestore",
        "--nofirststartwizard",
        f"-env:UserInstallation={profile_uri}",
        "--convert-to",
        "pdf:writer_pdf_Export",
        "--outdir",
        str(out_dir),
        str(docx_path),
    ]
    result = _run(cmd, timeout=timeout, env=env)
    pdf_path = out_dir / f"{docx_path.stem}.pdf"
    if result.returncode != 0 or not pdf_path.is_file():
        stderr = result.stderr.decode("utf-8", "replace").strip()
        stdout = result.stdout.decode("utf-8", "replace").strip()
        detail = stderr or stdout or f"exit code {result.returncode}"
        raise RendererError(f"LibreOffice PDF conversion failed: {detail[:2000]}")
    return pdf_path


def _pdf_to_pngs_pdftoppm(
    pdftoppm: str,
    pdf_path: Path,
    out_dir: Path,
    *,
    dpi: int,
    timeout: float,
) -> list[Path]:
    prefix = out_dir / f"{pdf_path.stem}-page"
    cmd = [pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(prefix)]
    result = _run(cmd, timeout=timeout)
    if result.returncode != 0:
        detail = (
            result.stderr.decode("utf-8", "replace").strip() or f"exit code {result.returncode}"
        )
        raise RendererError(f"pdftoppm failed to rasterize PDF: {detail[:2000]}")
    pages = sorted(out_dir.glob(f"{pdf_path.stem}-page-*.png"), key=_natural_sort_key)
    if not pages:
        raise RendererError("pdftoppm succeeded but produced no PNG page images")
    return pages


def _pdf_to_pngs_pypdfium2(pdf_path: Path, out_dir: Path, *, dpi: int) -> list[Path]:
    import pypdfium2 as pdfium  # type: ignore[import-not-found]

    pdfium_mod: Any = pdfium
    scale = dpi / 72.0
    pdf = pdfium_mod.PdfDocument(str(pdf_path))
    try:
        pages: list[Path] = []
        prefix = f"{pdf_path.stem}-page"
        for i in range(len(pdf)):
            page = pdf[i]
            try:
                bitmap = page.render(scale=scale)
                pil_image = bitmap.to_pil()
                target = out_dir / f"{prefix}-{i + 1}.png"
                pil_image.save(str(target), format="PNG")
                pages.append(target)
            finally:
                page.close()
        return pages
    finally:
        pdf.close()


def _pdf_to_pngs(
    pdf_path: Path,
    out_dir: Path,
    *,
    dpi: int,
    timeout: float,
    pdftoppm_bin: str | os.PathLike[str] | None = None,
) -> list[Path]:
    pdftoppm = find_pdftoppm(pdftoppm_bin)
    if pdftoppm is not None:
        return _pdf_to_pngs_pdftoppm(pdftoppm, pdf_path, out_dir, dpi=dpi, timeout=timeout)
    if _has_pypdfium2():
        return _pdf_to_pngs_pypdfium2(pdf_path, out_dir, dpi=dpi)
    raise RendererUnavailable(
        "No PDF-to-PNG rasterizer found. Install Poppler's 'pdftoppm' "
        "(Linux: `sudo apt-get install poppler-utils`, macOS: `brew install poppler`) "
        "or install the optional Python package `pypdfium2` (`pip install pypdfium2`)."
    )


def _validate_dpi_timeout(dpi: int, timeout: float) -> None:
    if isinstance(dpi, bool) or not isinstance(dpi, int) or dpi <= 0:  # pyright: ignore[reportUnnecessaryIsInstance]
        raise ValueError(f"dpi must be a positive integer; got {dpi!r}")
    if isinstance(timeout, bool) or timeout <= 0:
        raise ValueError(f"timeout must be positive; got {timeout!r}")


def _validate_name_template(name_template: str) -> None:
    try:
        sample_a = name_template.format(1)
        sample_b = name_template.format(2)
    except (IndexError, ValueError, KeyError) as exc:
        raise ValueError(
            f"name_template {name_template!r} is not a valid str.format template "
            f"(expected one positional placeholder like 'page-{{:02d}}.png'): {exc}"
        ) from exc
    if sample_a == sample_b:
        raise ValueError(
            f"name_template {name_template!r} produces the same filename for every page; "
            "include a placeholder such as 'page-{:02d}.png'."
        )


# ---------------------------------------------------------------------------
# Public rendering API
# ---------------------------------------------------------------------------


def render_to_pdf(
    doc_or_path: DocumentObject | str | os.PathLike[str] | bytes,
    out_path: str | os.PathLike[str] | None = None,
    *,
    soffice_bin: str | os.PathLike[str] | None = None,
    timeout: float = DEFAULT_TIMEOUT_SECONDS,
    font_dirs: Sequence[str | os.PathLike[str]] | None = None,
) -> Path:
    """Render *doc_or_path* to a PDF file using LibreOffice headless.

    *doc_or_path* may be a :class:`~power_docx.document.Document`, a path to a
    ``.docx`` file, or raw ``.docx`` bytes. When *out_path* is omitted, writes
    to a persistent temporary ``.pdf`` file (caller owns cleanup).

    Raises :class:`RendererUnavailable` if LibreOffice is not installed and
    :class:`RendererError` if conversion fails or times out.
    """
    _validate_dpi_timeout(DEFAULT_DPI, timeout)
    soffice = _require_soffice(soffice_bin)

    with tempfile.TemporaryDirectory(prefix="power-docx-pdf-") as tmp:
        work = Path(tmp)
        src_docx = _materialize_docx(doc_or_path, work / "_render_input.docx")
        env = _soffice_env(work, font_dirs)
        pdf = _run_soffice_pdf(soffice, src_docx, work, timeout=timeout, env=env)

        if out_path is not None:
            target = Path(os.fspath(out_path))
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(pdf, target)
            return target

        fd, persistent = tempfile.mkstemp(prefix="power-docx-", suffix=".pdf")
        os.close(fd)
        shutil.copyfile(pdf, persistent)
        return Path(persistent)


@overload
def render_pages(
    doc_or_path: DocumentObject | str | os.PathLike[str] | bytes,
    *,
    out_dir: str | os.PathLike[str] | None = ...,
    pages: Sequence[int] | None = ...,
    dpi: int = ...,
    scale: float | None = ...,
    name_template: str | None = ...,
    soffice_bin: str | os.PathLike[str] | None = ...,
    pdftoppm_bin: str | os.PathLike[str] | None = ...,
    timeout: float = ...,
    return_bytes: Literal[False] = ...,
    font_dirs: Sequence[str | os.PathLike[str]] | None = ...,
) -> list[Path]: ...


@overload
def render_pages(
    doc_or_path: DocumentObject | str | os.PathLike[str] | bytes,
    *,
    out_dir: str | os.PathLike[str] | None = ...,
    pages: Sequence[int] | None = ...,
    dpi: int = ...,
    scale: float | None = ...,
    name_template: str | None = ...,
    soffice_bin: str | os.PathLike[str] | None = ...,
    pdftoppm_bin: str | os.PathLike[str] | None = ...,
    timeout: float = ...,
    return_bytes: Literal[True],
    font_dirs: Sequence[str | os.PathLike[str]] | None = ...,
) -> list[bytes]: ...


def render_pages(
    doc_or_path: DocumentObject | str | os.PathLike[str] | bytes,
    *,
    out_dir: str | os.PathLike[str] | None = None,
    pages: Sequence[int] | None = None,
    dpi: int = DEFAULT_DPI,
    scale: float | None = None,
    name_template: str | None = None,
    soffice_bin: str | os.PathLike[str] | None = None,
    pdftoppm_bin: str | os.PathLike[str] | None = None,
    timeout: float = DEFAULT_TIMEOUT_SECONDS,
    return_bytes: bool = False,
    font_dirs: Sequence[str | os.PathLike[str]] | None = None,
) -> list[Path] | list[bytes]:
    """Render *doc_or_path* to per-page PNG images via LibreOffice → PDF → Poppler/PDFium.

    Parameters
    ----------
    doc_or_path
        A :class:`~power_docx.document.Document`, path to a ``.docx`` file, or
        raw ``.docx`` bytes.
    out_dir
        Destination directory for PNG files. When omitted and ``return_bytes``
        is ``False``, a fresh persistent temporary directory is created.
    pages
        Optional 0-based sequence of page indices to return (e.g. ``[0, 2]``).
        Raises :class:`IndexError` if any requested index is out of range.
    dpi
        Rasterization DPI (default ``150``).
    scale
        Optional scale factor (``1.0`` = 72 DPI, ``2.0`` = 144 DPI; floor 36 DPI).
        Overrides *dpi* when given.
    name_template
        Optional ``str.format`` filename template receiving the 1-based page
        number (default ``"page-{:02d}.png"``).
    return_bytes
        When ``True``, returns a ``list[bytes]`` of PNG payloads and removes
        all temporary files before returning.
    """
    effective_dpi = max(int(72 * float(scale)), 36) if scale is not None else dpi
    _validate_dpi_timeout(effective_dpi, timeout)
    template = name_template if name_template is not None else "page-{:02d}.png"
    if not return_bytes:
        _validate_name_template(template)

    soffice = _require_soffice(soffice_bin)
    # Fail fast before invoking LibreOffice if no PDF rasterizer is installed.
    if find_pdftoppm(pdftoppm_bin) is None and not _has_pypdfium2():
        raise RendererUnavailable(
            "No PDF-to-PNG rasterizer found. Install Poppler's 'pdftoppm' "
            "(Linux: `sudo apt-get install poppler-utils`, macOS: `brew install poppler`) "
            "or install `pypdfium2` (`pip install pypdfium2`)."
        )

    with tempfile.TemporaryDirectory(prefix="power-docx-render-") as tmp:
        work = Path(tmp)
        src_docx = _materialize_docx(doc_or_path, work / "_render_input.docx")
        env = _soffice_env(work, font_dirs)
        pdf = _run_soffice_pdf(soffice, src_docx, work, timeout=timeout, env=env)
        rendered = _pdf_to_pngs(
            pdf, work, dpi=effective_dpi, timeout=timeout, pdftoppm_bin=pdftoppm_bin
        )

        selected_indices: list[int]
        if pages is None:
            selected_indices = list(range(len(rendered)))
        else:
            selected_indices = []
            for idx in pages:
                if isinstance(idx, bool) or not isinstance(idx, int):  # pyright: ignore[reportUnnecessaryIsInstance]
                    raise TypeError(f"page index must be an int; got {idx!r}")
                if idx < 0 or idx >= len(rendered):
                    raise IndexError(
                        f"page index {idx} out of range for {len(rendered)}-page document"
                    )
                selected_indices.append(idx)

        if return_bytes:
            return [rendered[i].read_bytes() for i in selected_indices]

        dest_dir = (
            Path(os.fspath(out_dir))
            if out_dir is not None
            else Path(tempfile.mkdtemp(prefix="power-docx-pages-"))
        )
        dest_dir.mkdir(parents=True, exist_ok=True)
        outputs: list[Path] = []
        for idx in selected_indices:
            target = dest_dir / template.format(idx + 1)
            shutil.copyfile(rendered[idx], target)
            outputs.append(target)
        return outputs


@overload
def render_page(
    doc_or_path: DocumentObject | str | os.PathLike[str] | bytes,
    page_index: int = ...,
    *,
    out_path: str | os.PathLike[str] | None = ...,
    dpi: int = ...,
    scale: float | None = ...,
    soffice_bin: str | os.PathLike[str] | None = ...,
    pdftoppm_bin: str | os.PathLike[str] | None = ...,
    timeout: float = ...,
    return_bytes: Literal[False] = ...,
    font_dirs: Sequence[str | os.PathLike[str]] | None = ...,
) -> Path: ...


@overload
def render_page(
    doc_or_path: DocumentObject | str | os.PathLike[str] | bytes,
    page_index: int = ...,
    *,
    out_path: str | os.PathLike[str] | None = ...,
    dpi: int = ...,
    scale: float | None = ...,
    soffice_bin: str | os.PathLike[str] | None = ...,
    pdftoppm_bin: str | os.PathLike[str] | None = ...,
    timeout: float = ...,
    return_bytes: Literal[True],
    font_dirs: Sequence[str | os.PathLike[str]] | None = ...,
) -> bytes: ...


def render_page(
    doc_or_path: DocumentObject | str | os.PathLike[str] | bytes,
    page_index: int = 0,
    *,
    out_path: str | os.PathLike[str] | None = None,
    dpi: int = DEFAULT_DPI,
    scale: float | None = None,
    soffice_bin: str | os.PathLike[str] | None = None,
    pdftoppm_bin: str | os.PathLike[str] | None = None,
    timeout: float = DEFAULT_TIMEOUT_SECONDS,
    return_bytes: bool = False,
    font_dirs: Sequence[str | os.PathLike[str]] | None = None,
) -> Path | bytes:
    """Render a single 0-based *page_index* of *doc_or_path* to PNG."""
    if return_bytes:
        blobs = render_pages(
            doc_or_path,
            pages=[page_index],
            dpi=dpi,
            scale=scale,
            soffice_bin=soffice_bin,
            pdftoppm_bin=pdftoppm_bin,
            timeout=timeout,
            return_bytes=True,
            font_dirs=font_dirs,
        )
        return blobs[0]

    with tempfile.TemporaryDirectory(prefix="power-docx-page-") as tmp:
        paths = render_pages(
            doc_or_path,
            out_dir=tmp,
            pages=[page_index],
            dpi=dpi,
            scale=scale,
            soffice_bin=soffice_bin,
            pdftoppm_bin=pdftoppm_bin,
            timeout=timeout,
            return_bytes=False,
            font_dirs=font_dirs,
        )
        if out_path is not None:
            target = Path(os.fspath(out_path))
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(paths[0], target)
            return target
        fd, persistent = tempfile.mkstemp(prefix="power-docx-page-", suffix=".png")
        os.close(fd)
        shutil.copyfile(paths[0], persistent)
        return Path(persistent)


# ---------------------------------------------------------------------------
# Contact sheet generation (Pillow — zero external renderer dependency)
# ---------------------------------------------------------------------------


def make_contact_sheets(
    image_paths: Sequence[str | os.PathLike[str]],
    out_dir: str | os.PathLike[str],
    *,
    columns: int = 2,
    rows: int = 3,
    thumb_width: int = 560,
    prefix: str = "contact",
) -> list[Path]:
    """Assemble page PNGs into labeled grid contact sheets (``contact-01.png``, ...).

    Defaults to 2 columns × 3 rows (6 portrait pages per sheet), sized so a
    human or vision-capable agent can inspect multi-page rhythm, margins,
    headers/footers, and orphan headings at a glance.
    """
    if columns <= 0 or rows <= 0 or thumb_width <= 0:
        raise ValueError("columns, rows, and thumb_width must be positive integers")

    paths = [Path(os.fspath(p)) for p in image_paths]
    if not paths:
        return []

    dest_dir = Path(os.fspath(out_dir))
    dest_dir.mkdir(parents=True, exist_ok=True)

    font: Any
    try:
        font = ImageFont.truetype("DejaVuSans.ttf", 18)
    except OSError:
        font = ImageFont.load_default()

    resampling: Any = getattr(getattr(Image, "Resampling", Image), "LANCZOS", 1)
    per_sheet = columns * rows
    gutter = 24
    label_h = 34
    sheets: list[Path] = []

    for sheet_idx, start in enumerate(range(0, len(paths), per_sheet), start=1):
        batch = paths[start : start + per_sheet]
        first_img: Any = Image.open(batch[0])
        with first_img:
            first_w = int(first_img.width)
            first_h = int(first_img.height)
            ratio = first_h / max(first_w, 1)
        thumb_h = max(round(thumb_width * ratio), 64)

        used_rows = (len(batch) + columns - 1) // columns
        used_cols = min(len(batch), columns)
        canvas_w = gutter + used_cols * (thumb_width + gutter)
        canvas_h = gutter + used_rows * (thumb_h + label_h + gutter)

        canvas: Any = Image.new("RGB", (canvas_w, canvas_h), "#E5EBF2")
        draw: Any = ImageDraw.Draw(canvas)

        for offset, img_path in enumerate(batch):
            col = offset % columns
            row = offset // columns
            x = gutter + col * (thumb_width + gutter)
            y = gutter + row * (thumb_h + label_h + gutter)
            src_img: Any = Image.open(img_path)
            with src_img:
                preview: Any = src_img.convert("RGB")
                preview.thumbnail((thumb_width, thumb_h), resampling)
                pw, ph = int(preview.width), int(preview.height)
                px = x + (thumb_width - pw) // 2
                py = y + (thumb_h - ph) // 2
                # Frame the actual page bounds so landscape pages render as crisp
                # landscape sheets rather than tall portrait letterboxes.
                draw.rectangle(
                    [px - 1, py - 1, px + pw, py + ph],
                    fill="#FFFFFF",
                    outline="#B8C4D4",
                    width=1,
                )
                canvas.paste(preview, (px, py))
            label = f"Page {start + offset + 1:02d}"
            if pw > ph:
                label = f"{label} (Landscape)"
            draw.text(
                (x, y + thumb_h + 7),
                label,
                font=font,
                fill="#172334",
            )

        sheet_path = dest_dir / f"{prefix}-{sheet_idx:02d}.png"
        canvas.save(str(sheet_path), format="PNG")
        sheets.append(sheet_path)

    return sheets
