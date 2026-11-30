"""Generate a quarterly report .docx from report_spec.yaml using power_docx.compose.from_yaml."""

from __future__ import annotations

import argparse
import shutil
import sys
import tempfile
from collections.abc import Mapping
from pathlib import Path

from PIL import Image, ImageDraw

_REPO_ROOT = Path(__file__).resolve().parents[2]
for _p in (str(_REPO_ROOT), str(_REPO_ROOT / "src")):
    if _p not in sys.path:
        sys.path.insert(0, _p)

from power_docx.compose import from_yaml  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402

HERE = Path(__file__).parent
SPEC_PATH = HERE / "report_spec.yaml"

DEFAULT_VARS: dict[str, str] = {
    "company": "Northstar Systems",
    "quarter": "Q4 2026",
    "revenue": "$48.2M",
    "growth": "+24%",
    "uptime": "99.98%",
    "prepared_by": "Platform Analytics",
}


def _write_chart_png(dest: Path) -> None:
    """Synthesize a clean PNG trend chart inside *dest* using Pillow."""
    w, h = 880, 320
    img = Image.new("RGB", (w, h), (248, 250, 252))
    draw = ImageDraw.Draw(img)
    draw.rectangle([1, 1, w - 2, h - 2], outline=(203, 213, 225), width=2)

    points = [(90, 240), (310, 195), (530, 140), (760, 78)]
    draw.line([(60, 268), (w - 50, 268)], fill=(100, 116, 139), width=2)
    draw.line(points, fill=(15, 118, 110), width=5)
    for x, y in points:
        draw.ellipse([x - 8, y - 8, x + 8, y + 8], fill=(27, 54, 93))

    img.save(dest, format="PNG")


def build_report_from_spec(
    *,
    spec_path: Path = SPEC_PATH,
    variables: Mapping[str, str] | None = None,
    output_path: Path | None = None,
) -> DocumentObject:
    """Compile *spec_path* with *variables* in a confined temp workdir and validate."""
    merged_vars = {**DEFAULT_VARS, **(dict(variables) if variables else {})}

    with tempfile.TemporaryDirectory(prefix="power_docx_spec_report_") as td:
        work_dir = Path(td)
        local_spec = work_dir / spec_path.name
        shutil.copy2(spec_path, local_spec)
        _write_chart_png(work_dir / "quarterly_chart.png")

        doc = from_yaml(
            local_spec,
            safe=True,
            base_dir=work_dir,
            vars=merged_vars,
        )

    validation = doc.validate()
    if not validation.is_valid:
        raise AssertionError(
            f"Generated report failed validation: "
            f"schema={validation.schema_violations}, "
            f"roundtrip={validation.roundtrip_changed_parts}, "
            f"errors={validation.errors}"
        )

    if output_path is not None:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(output_path))
    return doc


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Generate a quarterly Word report from a declarative YAML spec."
    )
    parser.add_argument(
        "--out",
        type=Path,
        default=HERE / "_out" / "quarterly_report.docx",
        help="Output .docx path (default: examples/from_spec_report/_out/quarterly_report.docx)",
    )
    parser.add_argument("--company", default=DEFAULT_VARS["company"])
    parser.add_argument("--quarter", default=DEFAULT_VARS["quarter"])
    parser.add_argument("--revenue", default=DEFAULT_VARS["revenue"])
    parser.add_argument("--growth", default=DEFAULT_VARS["growth"])
    parser.add_argument("--uptime", default=DEFAULT_VARS["uptime"])
    parser.add_argument("--prepared-by", default=DEFAULT_VARS["prepared_by"])
    args = parser.parse_args(argv)

    doc = build_report_from_spec(
        variables={
            "company": args.company,
            "quarter": args.quarter,
            "revenue": args.revenue,
            "growth": args.growth,
            "uptime": args.uptime,
            "prepared_by": args.prepared_by,
        },
        output_path=args.out,
    )
    est = doc.estimate_pages(warn=False)
    audit = doc.audit()
    print(
        f"Wrote {args.out} (valid=True, estimated_pages={est.page_count}, "
        f"paragraphs={audit.paragraph_count}, tables={audit.table_count})"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
