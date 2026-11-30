"""Unit tests for headless rendering (`power_docx.render`)."""

from __future__ import annotations

import json
import os
import stat
import sys
from pathlib import Path
from typing import Any

import pytest
from PIL import Image

from power_docx import Document, RendererError, RendererUnavailable
from power_docx.render import (
    SOFFICE_ENV,
    find_pdftoppm,
    find_soffice,
    make_contact_sheets,
    render_page,
    render_pages,
    render_to_pdf,
    renderer_available,
)
from power_docx.text.fonts import clear_registered_fonts, register_font_dir


def _make_stub_soffice(
    tmp_path: Path,
    *,
    log_path: Path | None = None,
    exit_code: int = 0,
    sleep_seconds: float = 0.0,
) -> Path:
    """Create an executable stub ``soffice`` script that writes a fake PDF and logs its args."""
    script = tmp_path / "fake_soffice"
    body = f"""#!{sys.executable}
import json, os, sys, time
from pathlib import Path

if {sleep_seconds!r} > 0:
    time.sleep({sleep_seconds!r})

args = sys.argv[1:]
outdir = None
input_file = None
profile_uri = None
for i, a in enumerate(args):
    if a == "--outdir" and i + 1 < len(args):
        outdir = Path(args[i + 1])
    elif a.startswith("-env:UserInstallation="):
        profile_uri = a.split("=", 1)[1]
if args:
    input_file = Path(args[-1])

log_file = {str(log_path) if log_path else ""!r}
if log_file:
    profile_xcu = None
    if profile_uri and profile_uri.startswith("file://"):
        xcu = Path(profile_uri[len("file://"):]) / "user" / "registrymodifications.xcu"
        if xcu.is_file():
            profile_xcu = xcu.read_text(encoding="utf-8")
    Path(log_file).write_text(
        json.dumps({{
            "args": args,
            "fontconfig": os.environ.get("FONTCONFIG_FILE"),
            "profile_xcu": profile_xcu,
        }}),
        encoding="utf-8",
    )

if {exit_code!r} != 0:
    sys.stderr.write("simulated soffice error\\n")
    sys.exit({exit_code!r})

assert outdir is not None and input_file is not None
pdf = outdir / (input_file.stem + ".pdf")
pdf.write_bytes(b"%PDF-1.4\\n%stub\\n")
"""
    script.write_text(body, encoding="utf-8")
    script.chmod(script.stat().st_mode | stat.S_IEXEC)
    return script


def _make_stub_pdftoppm(
    tmp_path: Path,
    *,
    num_pages: int = 3,
    log_path: Path | None = None,
    exit_code: int = 0,
) -> Path:
    """Create an executable stub ``pdftoppm`` that writes *num_pages* distinct Pillow PNGs."""
    script = tmp_path / "fake_pdftoppm"
    body = f"""#!{sys.executable}
import json, sys
from pathlib import Path
from PIL import Image, ImageDraw

args = sys.argv[1:]
log_file = {str(log_path) if log_path else ""!r}
if log_file:
    Path(log_file).write_text(json.dumps({{"args": args}}), encoding="utf-8")

if {exit_code!r} != 0:
    sys.stderr.write("simulated pdftoppm failure\\n")
    sys.exit({exit_code!r})

prefix = Path(args[-1])
for page_num in range(1, {num_pages!r} + 1):
    img = Image.new("RGB", (200, 260), (240, 240, max(0, 255 - page_num * 15)))
    draw = ImageDraw.Draw(img)
    draw.rectangle([10, 10, 10 + page_num * 10, 40], fill=(page_num * 18 % 255, 40, 120))
    out = Path(f"{{prefix}}-{{page_num}}.png")
    img.save(str(out), format="PNG")
"""
    script.write_text(body, encoding="utf-8")
    script.chmod(script.stat().st_mode | stat.S_IEXEC)
    return script


class DescribeBinaryDiscovery:
    def it_honors_POWER_DOCX_SOFFICE_and_raises_RendererUnavailable_when_missing(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        stub = _make_stub_soffice(tmp_path)
        monkeypatch.setenv(SOFFICE_ENV, str(stub))
        assert find_soffice() == str(stub.resolve())

        # Non-existent POWER_DOCX_SOFFICE raises clear RendererUnavailable
        monkeypatch.setenv(SOFFICE_ENV, str(tmp_path / "missing_soffice"))
        with pytest.raises(RendererUnavailable, match=SOFFICE_ENV):
            find_soffice()
        assert renderer_available() is False

        # Absent from PATH and platform paths -> None, and render_to_pdf raises RendererUnavailable
        def _no_which(_name: str) -> None:
            return None

        def _no_exec(_path: str) -> bool:
            return False

        monkeypatch.delenv(SOFFICE_ENV, raising=False)
        monkeypatch.setattr("power_docx.render.shutil.which", _no_which)
        monkeypatch.setattr("power_docx.render._is_executable_file", _no_exec)
        assert find_soffice() is None
        assert find_pdftoppm() is None
        assert renderer_available() is False

        doc = Document()
        doc.add_paragraph("Hello")
        with pytest.raises(RendererUnavailable, match="POWER_DOCX_SOFFICE"):
            render_to_pdf(doc)


class DescribeRenderingPipeline:
    def it_renders_pdf_with_hardened_profile_and_fontconfig_propagation(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        log_file = tmp_path / "soffice_log.json"
        soffice = _make_stub_soffice(tmp_path, log_path=log_file)
        font_dir = tmp_path / "custom_fonts"
        font_dir.mkdir()
        monkeypatch.setenv(SOFFICE_ENV, str(soffice))

        doc = Document()
        doc.add_heading("Rendered Document", level=1)
        doc.add_paragraph("Body paragraph.")
        pdf_out = tmp_path / "out" / "sample.pdf"

        try:
            register_font_dir(font_dir)
            result = doc.render_pdf(out_path=pdf_out)
        finally:
            clear_registered_fonts()

        assert result == pdf_out
        assert pdf_out.is_file()
        assert pdf_out.read_bytes().startswith(b"%PDF-1.4")

        logged = json.loads(log_file.read_text(encoding="utf-8"))
        assert "--headless" in logged["args"]
        assert "--convert-to" in logged["args"]
        assert "pdf:writer_pdf_Export" in logged["args"]
        assert logged["fontconfig"] is not None
        assert logged["profile_xcu"] is not None
        assert "BlockUntrustedRefererLinks" in logged["profile_xcu"]
        assert "DisableMacrosExecution" in logged["profile_xcu"]

    def it_renders_pages_in_natural_numeric_order_with_filtering_scale_and_bytes(
        self, tmp_path: Path
    ) -> None:
        ppm_log = tmp_path / "ppm_log.json"
        soffice = _make_stub_soffice(tmp_path)
        pdftoppm = _make_stub_pdftoppm(tmp_path, num_pages=12, log_path=ppm_log)

        assert renderer_available(soffice_bin=soffice, pdftoppm_bin=pdftoppm) is True

        doc = Document()
        doc.add_paragraph("Twelve-page document.")
        out_dir = tmp_path / "pages_out"
        paths = render_pages(
            doc,
            out_dir=out_dir,
            scale=2.0,  # 2.0 * 72 = 144 DPI
            name_template="doc-{:03d}.png",
            soffice_bin=soffice,
            pdftoppm_bin=pdftoppm,
        )

        assert len(paths) == 12
        assert [p.name for p in paths] == [f"doc-{i:03d}.png" for i in range(1, 13)]

        # Verify natural sorting preserved distinct page-1 vs page-10 colors
        p1_img: Any = Image.open(paths[0])
        p10_img: Any = Image.open(paths[9])
        with p1_img, p10_img:
            assert p1_img.getpixel((5, 5)) != p10_img.getpixel((5, 5))

        ppm_args = json.loads(ppm_log.read_text(encoding="utf-8"))["args"]
        assert "-r" in ppm_args
        assert ppm_args[ppm_args.index("-r") + 1] == "144"

        # Page subset & return_bytes=True
        blobs = render_pages(
            doc,
            pages=[0, 11],
            return_bytes=True,
            soffice_bin=soffice,
            pdftoppm_bin=pdftoppm,
        )
        assert len(blobs) == 2
        assert all(b.startswith(b"\x89PNG\r\n\x1a\n") for b in blobs)

        # Single-page helper + Document convenience method
        single_out = tmp_path / "page1.png"
        got = render_page(
            doc,
            page_index=0,
            out_path=single_out,
            soffice_bin=soffice,
            pdftoppm_bin=pdftoppm,
        )
        assert got == single_out
        assert single_out.is_file()

        via_doc = doc.render_pages(
            pages=[0],
            return_bytes=True,
            soffice_bin=soffice,
            pdftoppm_bin=pdftoppm,
        )
        assert len(via_doc) == 1

    def it_validates_bad_options_timeouts_and_subprocess_errors(self, tmp_path: Path) -> None:
        soffice_ok = _make_stub_soffice(tmp_path)
        pdftoppm_ok = _make_stub_pdftoppm(tmp_path, num_pages=2)
        doc = Document()
        doc.add_paragraph("Test")

        with pytest.raises(ValueError, match="same filename"):
            render_pages(
                doc,
                name_template="static.png",
                soffice_bin=soffice_ok,
                pdftoppm_bin=pdftoppm_ok,
            )

        with pytest.raises(IndexError, match="out of range"):
            render_pages(
                doc,
                pages=[5],
                return_bytes=True,
                soffice_bin=soffice_ok,
                pdftoppm_bin=pdftoppm_ok,
            )

        # Non-zero exit raises RendererError
        soffice_fail = _make_stub_soffice(tmp_path / "fail_dir" if False else tmp_path, exit_code=2)
        with pytest.raises(RendererError, match="simulated soffice error"):
            render_to_pdf(doc, soffice_bin=soffice_fail)

        # Timeout kills process tree and raises RendererError
        slow_dir = tmp_path / "slow"
        slow_dir.mkdir()
        soffice_slow = _make_stub_soffice(slow_dir, sleep_seconds=5.0)
        with pytest.raises(RendererError, match="did not finish within"):
            render_to_pdf(doc, soffice_bin=soffice_slow, timeout=0.25)

    def it_generates_labeled_contact_sheets_with_pillow(self, tmp_path: Path) -> None:
        img_paths: list[Path] = []
        for idx in range(7):
            p = tmp_path / f"page-{idx + 1:02d}.png"
            Image.new("RGB", (400, 520), (230, 240, 250)).save(str(p), format="PNG")
            img_paths.append(p)

        sheets_dir = tmp_path / "sheets"
        sheets = make_contact_sheets(img_paths, sheets_dir, columns=2, rows=3, thumb_width=240)
        assert len(sheets) == 2  # 6 pages on sheet 1, 1 page on sheet 2
        assert [s.name for s in sheets] == ["contact-01.png", "contact-02.png"]
        for s in sheets:
            assert s.is_file()
            im: Any = Image.open(s)
            with im:
                assert int(im.width) > 0
                assert int(im.height) > 0

        assert make_contact_sheets([], sheets_dir) == []
        assert os.path.isdir(sheets_dir)
