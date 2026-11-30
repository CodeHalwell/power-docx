"""Step definitions for Phase 7 render and review (`features/rnd-render-review.feature`)."""

from __future__ import annotations

import json
import os
import stat
import sys
import tempfile
from pathlib import Path
from unittest import mock

from behave import given, then, when

from power_docx import Document, RendererUnavailable
from power_docx.__main__ import main as cli_main
from power_docx.design import report as report_recipe
from power_docx.render import SOFFICE_ENV, make_contact_sheets, render_pages, render_to_pdf


def _create_stub_binaries(root: Path, *, num_pages: int = 3) -> tuple[Path, Path]:
    soffice = root / "stub_soffice"
    soffice.write_text(
        f"""#!{sys.executable}
import sys
from pathlib import Path
args = sys.argv[1:]
outdir = Path(args[args.index("--outdir") + 1])
src = Path(args[-1])
(outdir / (src.stem + ".pdf")).write_bytes(b"%PDF-1.4\\n%stub\\n")
""",
        encoding="utf-8",
    )
    soffice.chmod(soffice.stat().st_mode | stat.S_IEXEC)

    pdftoppm = root / "stub_pdftoppm"
    pdftoppm.write_text(
        f"""#!{sys.executable}
import sys
from pathlib import Path
from PIL import Image
prefix = Path(sys.argv[-1])
for i in range(1, {num_pages!r} + 1):
    Image.new("RGB", (300, 400), (245, 248, 252)).save(f"{{prefix}}-{{i}}.png", format="PNG")
""",
        encoding="utf-8",
    )
    pdftoppm.chmod(pdftoppm.stat().st_mode | stat.S_IEXEC)
    return soffice, pdftoppm


@given("no LibreOffice binary is available on the system")
def given_no_libreoffice(context):
    context.render_doc = Document()
    context.render_doc.add_paragraph("No renderer test.")


@given("a styled Word document and working LibreOffice and Poppler executables")
def given_doc_and_stub_renderers(context):
    context.render_tmp = tempfile.TemporaryDirectory()
    root = Path(context.render_tmp.name)
    context.stub_soffice, context.stub_pdftoppm = _create_stub_binaries(root, num_pages=4)
    context.render_doc = report_recipe(title="Render Demo", tokens="corporate_navy")


@given("a saved report document on disk")
def given_saved_report_on_disk(context):
    context.review_tmp = tempfile.TemporaryDirectory()
    root = Path(context.review_tmp.name)
    context.stub_soffice, context.stub_pdftoppm = _create_stub_binaries(root, num_pages=2)
    doc = report_recipe(
        title="CLI Review Demo",
        author="Engineering",
        executive_summary="Ready for visual inspection.",
        key_metrics=[("Checks", "100%")],
        tokens="corporate_navy",
    )
    context.review_docx = root / "report.docx"
    doc.save(str(context.review_docx))


@when("I call render_to_pdf() on a Word document")
def when_call_render_to_pdf_missing(context):
    caught = None
    env_clean = {k: v for k, v in os.environ.items() if k != SOFFICE_ENV}
    with (
        mock.patch.dict(os.environ, env_clean, clear=True),
        mock.patch("power_docx.render.shutil.which", return_value=None),
        mock.patch("power_docx.render._is_executable_file", return_value=False),
    ):
        try:
            render_to_pdf(context.render_doc)
        except RendererUnavailable as exc:
            caught = exc
    context.render_error = caught


@when("I render the document to PNG pages and build contact sheets")
def when_render_pages_and_sheets(context):
    root = Path(context.render_tmp.name)
    context.rendered_pages = render_pages(
        context.render_doc,
        out_dir=root / "pages",
        soffice_bin=context.stub_soffice,
        pdftoppm_bin=context.stub_pdftoppm,
    )
    context.rendered_sheets = make_contact_sheets(context.rendered_pages, root / "sheets")


@when('I run "power-docx review" with rendering enabled')
def when_run_power_docx_review(context):
    root = Path(context.review_tmp.name)
    context.review_out = root / "bundle"
    context.review_rc = cli_main(
        [
            "review",
            str(context.review_docx),
            "--out-dir",
            str(context.review_out),
            "--soffice-bin",
            str(context.stub_soffice),
            "--pdftoppm-bin",
            str(context.stub_pdftoppm),
        ]
    )


@then("RendererUnavailable is raised mentioning POWER_DOCX_SOFFICE")
def then_renderer_unavailable_raised(context):
    assert isinstance(context.render_error, RendererUnavailable)
    assert SOFFICE_ENV in str(context.render_error)


@then("ordered PNG page images and a labeled contact sheet are produced")
def then_pages_and_sheet_produced(context):
    assert [p.name for p in context.rendered_pages] == [
        "page-01.png",
        "page-02.png",
        "page-03.png",
        "page-04.png",
    ]
    assert len(context.rendered_sheets) == 1
    assert context.rendered_sheets[0].is_file()
    context.render_tmp.cleanup()


@then(
    "the review folder contains page PNGs, contact sheets, audit.md, lint.sarif, "
    "manifest.json, and index.html"
)
def then_review_bundle_complete(context):
    assert context.review_rc == 0
    out = context.review_out
    for rel in (
        "document.docx",
        "document.pdf",
        "pages/page-01.png",
        "pages/page-02.png",
        "contact-01.png",
        "audit.md",
        "lint.json",
        "lint.sarif",
        "manifest.json",
        "REVIEW.md",
        "index.html",
    ):
        assert (out / rel).is_file(), f"Missing review artifact {rel}"
    manifest = json.loads((out / "manifest.json").read_text(encoding="utf-8"))
    assert manifest["passed"] is True
    assert manifest["page_count"] == 2


@then('running "power-docx review --no-render" exits 0 with a static validation bundle')
def then_no_render_exits_zero(context):
    root = Path(context.review_tmp.name)
    static_out = root / "static-bundle"
    rc = cli_main(
        ["review", str(context.review_docx), "--out-dir", str(static_out), "--no-render"]
    )
    assert rc == 0
    assert (static_out / "audit.md").is_file()
    assert (static_out / "manifest.json").is_file()
    manifest = json.loads((static_out / "manifest.json").read_text(encoding="utf-8"))
    assert manifest["rendered"] is False
    assert manifest["passed"] is True
    context.review_tmp.cleanup()
