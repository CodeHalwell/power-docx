"""Tests verifying examples/ starter pack, from_spec report, stress suite, and docs sync."""

from __future__ import annotations

import importlib.util
import sys
from pathlib import Path
from typing import Any

from examples.from_spec_report import build_report_from_spec
from examples.starter_pack import build_letter, build_memo, build_report
from examples.starter_pack.build_preview import build_all_previews
from power_docx import validate_document
from power_docx.skill import skill_root

REPO_ROOT = Path(__file__).resolve().parent.parent


def _load_stress_harness() -> Any:
    harness_path = REPO_ROOT / "examples" / "stress_test" / "_harness.py"
    spec = importlib.util.spec_from_file_location("stress_harness_module", harness_path)
    assert spec is not None
    assert spec.loader is not None
    mod = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = mod
    spec.loader.exec_module(mod)
    return mod


class DescribeStarterPackExamples:
    def it_builds_and_validates_all_nine_starter_pack_previews(self, tmp_path: Path) -> None:
        written = build_all_previews(out_dir=tmp_path)
        assert len(written) == 9
        for path in written:
            assert path.is_file()
            assert path.stat().st_size > 0

    def it_supports_individual_memo_report_and_letter_builders(self) -> None:
        for doc in (build_memo(), build_report(), build_letter()):
            result = validate_document(doc)
            assert result.is_valid
            assert result.schema_violations == []
            assert result.roundtrip_changed_parts == []


class DescribeFromSpecReportExample:
    def it_builds_and_validates_the_yaml_quarterly_report(self, tmp_path: Path) -> None:
        out_docx = tmp_path / "quarterly_report.docx"
        doc = build_report_from_spec(
            variables={"quarter": "Q1 2027", "revenue": "$52.4M"},
            output_path=out_docx,
        )
        assert out_docx.is_file()
        assert doc.core_properties.title == "Northstar Systems — Q1 2027 Performance Report"
        assert len(doc.sections) == 2
        result = validate_document(out_docx)
        assert result.is_valid
        assert result.schema_violations == []
        assert result.roundtrip_changed_parts == []


class DescribeStressTestSuite:
    def it_passes_every_stress_script_across_all_five_gates(self, tmp_path: Path) -> None:
        harness = _load_stress_harness()
        results = harness.run_suite(out_dir=tmp_path, render=False)
        assert len(results) == 8
        failures = [r for r in results if not r.passed]
        assert failures == [], (
            "Stress-test failures: "
            + ", ".join(
                f"{r.name}(build={r.build_ok}, lint={r.lint_ok}, rt={r.roundtrip_ok}, "
                f"open={r.reopen_ok}, xsd={r.schema_ok}, err={r.error})"
                for r in failures
            )
        )


class DescribeRealWorldShowcaseBank:
    def it_builds_and_validates_all_thirty_real_world_showcase_documents(
        self, tmp_path: Path
    ) -> None:
        builder_path = REPO_ROOT / "examples" / "real_world" / "build_all.py"
        spec = importlib.util.spec_from_file_location("real_world_build_all", builder_path)
        assert spec is not None
        assert spec.loader is not None
        mod = importlib.util.module_from_spec(spec)
        sys.modules[spec.name] = mod
        spec.loader.exec_module(mod)

        records = mod.build_all(out_dir=tmp_path, emit_review=False)
        assert len(records) == 30
        for rec in records:
            assert rec.valid, f"{rec.name} failed validation"
            assert rec.schema_violations == 0, f"{rec.name} had XSD violations"
            assert rec.roundtrip_diffs == 0, f"{rec.name} had round-trip diffs"
            assert rec.output_path is not None
            assert rec.output_path.is_file()
            assert rec.output_path.stat().st_size > 0

        # Confirm the bank collectively exercises multi-section, tables, images, and comments
        assert sum(r.sections for r in records) >= 45
        assert sum(r.tables for r in records) >= 75
        assert sum(r.images for r in records) >= 30
        assert sum(r.comments for r in records) >= 14


class DescribeDocsAndSkillSync:
    def it_includes_every_phase_user_guide_in_docs_index(self) -> None:
        index_rst = (REPO_ROOT / "docs" / "index.rst").read_text(encoding="utf-8")
        expected_guides = (
            "agents",
            "layout",
            "measurement",
            "lint",
            "compose",
            "design",
            "render",
            "validation",
            "examples",
        )
        for guide in expected_guides:
            guide_path = REPO_ROOT / "docs" / "user" / f"{guide}.rst"
            assert guide_path.is_file(), f"Missing user doc: {guide_path}"
            assert f"user/{guide}" in index_rst, f"user/{guide} missing from docs/index.rst"

    def it_lists_every_bundled_skill_reference_in_skill_md_and_agents_doc(self) -> None:
        root = skill_root()
        skill_md = (root / "SKILL.md").read_text(encoding="utf-8")
        agents_rst = (REPO_ROOT / "docs" / "user" / "agents.rst").read_text(encoding="utf-8")
        ref_names = sorted(p.name for p in (root / "references").glob("*.md"))
        assert len(ref_names) == 14
        for name in ref_names:
            assert f"references/{name}" in skill_md, f"{name} missing from SKILL.md"
            assert name in agents_rst, f"{name} missing from docs/user/agents.rst"
