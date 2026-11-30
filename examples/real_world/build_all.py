"""Build and verify all 10 real-world showcase documents in examples/real_world/.

Run::

    python examples/real_world/build_all.py                # build + validate all 10
    python examples/real_world/build_all.py 01 06          # build selected prefixes
    python examples/real_world/build_all.py --review       # also emit review bundles
    python examples/real_world/build_all.py --verify-only  # build in temp dir only
"""

from __future__ import annotations

import argparse
import importlib.util
import sys
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

HERE = Path(__file__).parent
OUT = HERE / "_out"
REPO_ROOT = HERE.parents[1]
for _p in (str(HERE), str(REPO_ROOT), str(REPO_ROOT / "src")):
    if _p not in sys.path:
        sys.path.insert(0, _p)

from power_docx import validate_document  # noqa: E402
from power_docx.render import renderer_available  # noqa: E402


@dataclass(frozen=True)
class ShowcaseRecord:
    """Summary metrics recorded for a built real-world showcase document."""

    name: str
    output_path: Path | None
    sections: int
    estimated_pages: int
    tables: int
    images: int
    comments: int
    valid: bool
    schema_violations: int
    roundtrip_diffs: int


def discover_scripts(filters: list[str] | None = None) -> list[Path]:
    """Return sorted ``NN_*.py`` showcase scripts in ``examples/real_world/``."""
    scripts = sorted(
        p for p in HERE.glob("[0-9][0-9]_*.py") if p.is_file() and not p.name.startswith("_")
    )
    if not filters:
        return scripts
    return [p for p in scripts if any(f in p.stem for f in filters)]


def _load_build(script: Path) -> Any:
    spec = importlib.util.spec_from_file_location(f"real_world_{script.stem}", script)
    if spec is None or spec.loader is None:
        raise RuntimeError(f"Cannot load showcase script {script}")
    mod = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = mod
    spec.loader.exec_module(mod)
    build_fn = getattr(mod, "build", None)
    if not callable(build_fn):
        raise AttributeError(f"{script.name} must define build() -> Document")
    return build_fn


def build_all(
    filters: list[str] | None = None,
    *,
    out_dir: Path | None = None,
    emit_review: bool = False,
) -> list[ShowcaseRecord]:
    """Build and validate every matching showcase document into *out_dir*."""
    scripts = discover_scripts(filters)
    records: list[ShowcaseRecord] = []

    for script in scripts:
        build_fn = _load_build(script)
        doc = build_fn()
        val = validate_document(doc)
        est = doc.estimate_pages(warn=False)
        audit = doc.audit()

        dest: Path | None = None
        if out_dir is not None:
            out_dir.mkdir(parents=True, exist_ok=True)
            dest = out_dir / f"{script.stem}.docx"
            doc.save(str(dest))
            if emit_review:
                doc.review(out_dir / f"{script.stem}-review", render=renderer_available())

        records.append(
            ShowcaseRecord(
                name=script.stem,
                output_path=dest,
                sections=audit.section_count,
                estimated_pages=est.page_count,
                tables=audit.table_count,
                images=audit.image_count,
                comments=audit.comment_count,
                valid=val.is_valid,
                schema_violations=len(val.schema_violations),
                roundtrip_diffs=len(val.roundtrip_changed_parts),
            )
        )
    return records


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Build and validate the 10-document power-docx real-world showcase bank."
    )
    parser.add_argument("filters", nargs="*", help="Optional prefix filters (e.g. 01 06)")
    parser.add_argument(
        "--out-dir",
        type=Path,
        default=OUT,
        help="Destination folder for generated .docx files (default: examples/real_world/_out)",
    )
    parser.add_argument(
        "--review",
        action="store_true",
        help="Also emit power-docx review bundles alongside each document",
    )
    parser.add_argument(
        "--verify-only",
        action="store_true",
        help="Build and validate inside a temporary directory without writing to _out/",
    )
    args = parser.parse_args(argv)

    if args.verify_only:
        with tempfile.TemporaryDirectory(prefix="power_docx_real_world_") as td:
            records = build_all(args.filters or None, out_dir=Path(td), emit_review=args.review)
    else:
        records = build_all(args.filters or None, out_dir=args.out_dir, emit_review=args.review)

    if not records:
        print("No matching showcase scripts found.")
        return 2

    header = (
        f"{'Document':<36} {'Sec':>3} {'Pgs':>4} {'Tbl':>4} {'Img':>4} "
        f"{'Cmt':>4} {'XSD':>5} {'RT':>4} {'Status':>7}"
    )
    print(header)
    print("-" * len(header))
    for r in records:
        status = "PASS" if r.valid else "FAIL"
        print(
            f"{r.name:<36} {r.sections:>3} {r.estimated_pages:>4} {r.tables:>4} "
            f"{r.images:>4} {r.comments:>4} {r.schema_violations:>5} "
            f"{r.roundtrip_diffs:>4} {status:>7}"
        )

    passed = sum(1 for r in records if r.valid)
    print(f"\n{passed}/{len(records)} showcase documents built and validated cleanly.")
    return 0 if passed == len(records) else 1


if __name__ == "__main__":
    raise SystemExit(main())
