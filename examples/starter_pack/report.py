"""Starter pack: multi-section business report builder with chart and landscape appendix."""

from __future__ import annotations

import io
import sys
from collections.abc import Sequence
from pathlib import Path

from PIL import Image, ImageDraw

_REPO_ROOT = Path(__file__).resolve().parents[2]
for _p in (str(_REPO_ROOT), str(_REPO_ROOT / "src")):
    if _p not in sys.path:
        sys.path.insert(0, _p)

from examples.starter_pack.tokens import MODERN_TOKENS  # noqa: E402
from power_docx.design import DesignTokens, report  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from power_docx.layout import PageSize  # noqa: E402
from power_docx.shared import Inches  # noqa: E402


def _render_sample_bar_chart() -> bytes:
    """Render a clean deterministic PNG bar chart using Pillow (no matplotlib required)."""
    width, height = 840, 340
    img = Image.new("RGB", (width, height), (248, 250, 252))
    draw = ImageDraw.Draw(img)
    draw.rectangle([1, 1, width - 2, height - 2], outline=(203, 213, 225), width=2)

    bars = [
        ("Q1", 110, (148, 163, 184)),
        ("Q2", 148, (100, 116, 139)),
        ("Q3", 182, (37, 99, 235)),
        ("Q4", 232, (29, 78, 216)),
    ]
    baseline = height - 48
    draw.line([(64, baseline), (width - 48, baseline)], fill=(71, 85, 105), width=2)
    bar_w = 110
    gap = 64
    for idx, (_label, bar_h, color) in enumerate(bars):
        x0 = 96 + idx * (bar_w + gap)
        y0 = baseline - bar_h
        draw.rectangle([x0, y0, x0 + bar_w, baseline], fill=color)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def build_report(
    *,
    title: str = "Q4 Operations & Reliability Review",
    subtitle: str = "Throughput, Cost Efficiency, and Regional Capacity",
    author: str = "Platform Analytics",
    date: str = "2026-11-30",
    organization: str = "Northstar Systems",
    tokens: DesignTokens | str = MODERN_TOKENS,
    page_size: str | PageSize = "letter",
    regional_rows: Sequence[Sequence[str]] | None = None,
) -> DocumentObject:
    """Build a multi-section report with KPI table, chart figure, and landscape appendix."""
    doc = report(
        title=title,
        subtitle=subtitle,
        author=author,
        date=date,
        organization=organization,
        executive_summary=(
            "Global throughput rose 24% year-over-year while p99 latency declined 18% "
            "across all production clusters. Automated document validation cut manual "
            "QA review overhead by over 60%."
        ),
        key_metrics=[
            ("Annualized Revenue", "$48.2M", "+24% YoY"),
            ("p99 API Latency", "41 ms", "-18% YoY"),
            ("Service Availability", "99.98%", "+0.03 pp"),
            ("Unit Compute Cost", "$0.14 / 1k req", "-12% YoY"),
        ],
        metrics_headers=("Metric", "Q4 Actual", "YoY Change"),
        sections=[
            (
                "1. Capacity & Performance Highlights",
                [
                    "All four primary regions remained below 62% peak CPU during "
                    "holiday traffic spikes after rolling out adaptive autoscaling.",
                    "Storage compaction reduced hot-tier footprint by 19% without "
                    "impacting read tail latency.",
                ],
            ),
            (
                "2. Upcoming Q1 Priorities",
                [
                    "Complete active-active failover rehearsals in EU-Central.",
                    "Adopt declarative YAML specs for recurring board packets.",
                    "Automate weekly visual review bundles via power-docx review.",
                ],
            ),
        ],
        tokens=tokens,
        page_size=page_size,
        cover_page=True,
        running_header=f"{organization} — {title}",
        running_footer="Confidential — Internal Distribution",
    )

    # Embed a column-safe chart PNG with caption in section 0
    doc.add_heading("3. Quarterly Throughput Trend", level=1, keep_with_next=True)
    doc.add_picture(
        io.BytesIO(_render_sample_bar_chart()),
        fit_to_width=True,
        max_height=Inches(3.2),
    )
    cap = doc.add_paragraph(
        "Figure 1: Quarterly request volume progression (Q1–Q4).", style="Caption"
    )
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Add an unlinked landscape appendix section for wide regional metrics
    appendix = doc.add_landscape_section(link_headers_and_footers=False)
    appendix.different_first_page_header_footer = False
    appendix.header.paragraphs[0].text = f"{title} — Appendix (Landscape)"
    appendix.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    appendix.footer.paragraphs[0].text = "Appendix A: Regional Breakdown"

    doc.add_heading("Appendix A: Regional Capacity Matrix", level=1, keep_with_next=True)
    intro = doc.add_paragraph(
        "Wide regional metrics table automatically fitted to the landscape text column.",
        style="Body",
    )
    if intro.runs:
        doc.add_comment(
            intro.runs[0],
            text="Verify EU-Central standby headroom prior to Q1 board meeting.",
            author="Finance Ops",
            initials="FO",
        )

    headers = ("Region", "Cluster", "Peak RPS", "p99 Latency", "Availability", "Status")
    rows = list(
        regional_rows
        or [
            ("US-East", "prod-use1", "48,200", "38 ms", "99.99%", "Healthy"),
            ("US-West", "prod-usw2", "31,900", "41 ms", "99.98%", "Healthy"),
            ("EU-Central", "prod-euc1", "27,400", "44 ms", "99.97%", "Scaling Q1"),
            ("AP-South", "prod-aps1", "19,600", "46 ms", "99.98%", "Healthy"),
        ]
    )

    tbl = doc.add_table(
        rows=1 + len(rows),
        cols=len(headers),
        style="Table Grid",
        width=appendix.content_width,
        col_ratios=[1.4, 1.4, 1.1, 1.1, 1.1, 1.2],
    )
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.rows[0].is_header = True
    for row in tbl.rows:
        row.cant_split = True

    for col_idx, heading in enumerate(headers):
        cell = tbl.rows[0].cells[col_idx]
        cell.text = heading
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        for run in cell.paragraphs[0].runs:
            run.bold = True

    for row_idx, row_values in enumerate(rows, start=1):
        for col_idx, val in enumerate(row_values):
            cell = tbl.rows[row_idx].cells[col_idx]
            cell.text = val
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    doc.apply_pagination_defaults(keep_table_rows_together=True)
    return doc


if __name__ == "__main__":
    out_dir = Path(__file__).parent / "_out"
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / "report.docx"
    document = build_report()
    document.save(str(out_path))
    val = document.validate()
    est = document.estimate_pages(warn=False)
    print(f"Wrote {out_path} (valid={val.is_valid}, estimated_pages={est.page_count})")
