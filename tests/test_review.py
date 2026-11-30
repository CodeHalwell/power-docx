"""Unit tests for document review bundles and `power-docx review` CLI."""

from __future__ import annotations

import json
import stat
import sys
from pathlib import Path

import pytest

from power_docx import Document
from power_docx.__main__ import main as cli_main
from power_docx.design import report as report_recipe
from power_docx.review import main as review_main
from power_docx.review import parse_page_spec, review_document
from power_docx.shared import Inches


def _make_stub_soffice(tmp_path: Path) -> Path:
    script = tmp_path / "stub_soffice"
    script.write_text(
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
    script.chmod(script.stat().st_mode | stat.S_IEXEC)
    return script


def _make_stub_pdftoppm(tmp_path: Path, *, num_pages: int = 3) -> Path:
    script = tmp_path / "stub_pdftoppm"
    script.write_text(
        f"""#!{sys.executable}
import sys
from pathlib import Path
from PIL import Image
prefix = Path(sys.argv[-1])
for i in range(1, {num_pages!r} + 1):
    Image.new("RGB", (300, 400), (250, 250, 250)).save(f"{{prefix}}-{{i}}.png", format="PNG")
""",
        encoding="utf-8",
    )
    script.chmod(script.stat().st_mode | stat.S_IEXEC)
    return script


class DescribeParsePageSpec:
    def it_parses_single_pages_and_ranges_into_zero_based_indices(self) -> None:
        assert parse_page_spec("1") == [0]
        assert parse_page_spec("1-3,5,2") == [0, 1, 2, 4]

        for bad in ("", "0", "3-1", "abc", "1-x"):
            with pytest.raises(ValueError, match="page"):
                parse_page_spec(bad)


class DescribeReviewDocument:
    def it_builds_a_complete_rendered_review_bundle_and_clears_stale_pages(
        self, tmp_path: Path
    ) -> None:
        soffice = _make_stub_soffice(tmp_path)
        pdftoppm = _make_stub_pdftoppm(tmp_path, num_pages=3)

        doc = report_recipe(
            title="Q4 Operations Review",
            author="Engineering",
            executive_summary="Throughput increased 24%.",
            key_metrics=[("Throughput", "+24%"), ("Uptime", "99.98%")],
            tokens="corporate_navy",
        )
        out_dir = tmp_path / "review_bundle"

        # Seed a stale page image to verify cleanup between runs
        (out_dir / "pages").mkdir(parents=True)
        stale_page = out_dir / "pages" / "page-99.png"
        stale_page.write_bytes(b"stale")

        result = doc.review(
            out_dir,
            dpi=120,
            soffice_bin=soffice,
            pdftoppm_bin=pdftoppm,
        )

        assert result.passed is True
        assert result.has_errors is False
        assert not stale_page.exists()
        assert result.pdf_path is not None
        assert result.pdf_path.is_file()
        assert len(result.pages) == 3
        assert [p.name for p in result.pages] == ["page-01.png", "page-02.png", "page-03.png"]
        assert len(result.contact_sheets) == 1
        assert result.contact_sheets[0].name == "contact-01.png"
        assert result.audit_path.is_file()
        assert result.manifest_path.is_file()
        assert result.index_path.is_file()
        assert (out_dir / "document.docx").is_file()
        assert (out_dir / "lint.json").is_file()
        assert (out_dir / "lint.sarif").is_file()
        assert (out_dir / "REVIEW.md").is_file()

        manifest = json.loads(result.manifest_path.read_text(encoding="utf-8"))
        assert manifest["passed"] is True
        assert manifest["rendered"] is True
        assert manifest["page_count"] == 3
        assert manifest["roundtrip"]["ok"] is True
        assert manifest["visual_review"] == "pending"

        sarif = json.loads((out_dir / "lint.sarif").read_text(encoding="utf-8"))
        assert sarif["version"] == "2.1.0"

    def it_emits_static_audit_and_lint_bundle_when_render_is_False(self, tmp_path: Path) -> None:
        doc = Document()
        doc.core_properties.title = "Static Check"
        h = doc.add_heading("Overview", level=1)
        h.paragraph_format.keep_with_next = True
        doc.add_paragraph("Clean paragraph.")

        out_dir = tmp_path / "static_review"
        report = review_document(doc, out_dir=out_dir, render=False)
        assert report.passed is True
        assert report.pages == []
        assert report.contact_sheets == []
        assert report.pdf_path is None
        assert report.audit_path.is_file()
        assert report.manifest["rendered"] is False

    def it_fails_gracefully_with_audit_bundle_when_renderer_is_unavailable(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        def _no_which(_name: str) -> None:
            return None

        def _no_exec(_path: str) -> bool:
            return False

        monkeypatch.delenv("POWER_DOCX_SOFFICE", raising=False)
        monkeypatch.setattr("power_docx.render.shutil.which", _no_which)
        monkeypatch.setattr("power_docx.render._is_executable_file", _no_exec)

        doc = Document()
        doc.add_paragraph("Body text.")
        out_dir = tmp_path / "no_lo_review"
        report = review_document(doc, out_dir=out_dir, render=True)

        assert report.passed is False
        assert report.manifest["rendered"] is False
        assert "RendererUnavailable" in (report.manifest["render_error"] or "")
        assert report.audit_path.is_file()
        assert report.manifest_path.is_file()
        assert report.index_path.is_file()

    def it_fails_on_lint_errors_or_missing_fonts_under_strict_policy(
        self, tmp_path: Path
    ) -> None:
        # Wide table triggers TableTooWide error
        doc = Document()
        tbl = doc.add_table(rows=1, cols=2)
        tbl.set_column_widths([Inches(5.0), Inches(5.0)])
        out_dir = tmp_path / "lint_fail"
        rep = review_document(doc, out_dir=out_dir, render=False)
        assert rep.passed is False
        assert any("Document lint found" in e for e in rep.errors)

        # Missing native font fails when font_policy="error"
        doc2 = Document()
        p = doc2.add_paragraph()
        r = p.add_run("Hello")
        r.font.name = "NonExistentFontXYZ123"
        out_dir2 = tmp_path / "font_fail"
        rep2 = review_document(doc2, out_dir=out_dir2, render=False, font_policy="error")
        assert rep2.passed is False
        assert any("Missing native fonts" in e for e in rep2.errors)


class DescribeReviewCli:
    def it_dispatches_power_docx_review_for_docx_yaml_and_batch_inputs(
        self, tmp_path: Path
    ) -> None:
        soffice = _make_stub_soffice(tmp_path)
        pdftoppm = _make_stub_pdftoppm(tmp_path, num_pages=2)

        # 1. Single .docx with default out-dir (<stem>-review) via top-level CLI
        docx_path = tmp_path / "brief.docx"
        doc = report_recipe(title="Brief", tokens="modern_light")
        doc.save(str(docx_path))

        rc = cli_main(
            [
                "review",
                str(docx_path),
                "--soffice-bin",
                str(soffice),
                "--pdftoppm-bin",
                str(pdftoppm),
            ]
        )
        assert rc == 0
        default_out = tmp_path / "brief-review"
        assert (default_out / "index.html").is_file()
        assert (default_out / "contact-01.png").is_file()
        assert (default_out / "pages" / "page-01.png").is_file()
        assert (default_out / "pages" / "page-02.png").is_file()

        # 2. Declarative YAML spec reviewed with --no-render
        yaml_path = tmp_path / "spec.yaml"
        yaml_path.write_text(
            "design: corporate_navy\n"
            "blocks:\n"
            "  - type: heading\n"
            "    level: 1\n"
            "    text: YAML Spec\n"
            "  - type: paragraph\n"
            "    style: Body\n"
            "    text: Composed and reviewed.\n",
            encoding="utf-8",
        )
        yaml_out = tmp_path / "yaml-review"
        rc_yaml = review_main([str(yaml_path), "--out-dir", str(yaml_out), "--no-render"])
        assert rc_yaml == 0
        assert (yaml_out / "audit.md").is_file()
        assert (yaml_out / "manifest.json").is_file()

        # 3. Batch review of 2 documents produces batch.json + top-level index.html
        doc2_path = tmp_path / "memo.docx"
        Document().save(str(doc2_path))
        batch_out = tmp_path / "batch-review"
        rc_batch = review_main(
            [
                str(docx_path),
                str(doc2_path),
                "--out-dir",
                str(batch_out),
                "--no-render",
            ]
        )
        assert rc_batch == 0
        assert (batch_out / "batch.json").is_file()
        assert (batch_out / "index.html").is_file()
        assert (batch_out / "brief" / "manifest.json").is_file()
        assert (batch_out / "memo" / "manifest.json").is_file()
