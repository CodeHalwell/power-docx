"""09 — SRE Incident Postmortem Memo (memo recipe, latency chart, col_widths, multi-run comment)."""

from __future__ import annotations

import io

from _brands import SRE_AMBER
from _common import (
    add_callout_box,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    make_dual_line_chart_png,
    save_standalone,
)

ensure_repo_on_path()

from power_docx.design import memo  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from power_docx.layout import PageSize  # noqa: E402
from power_docx.shared import Inches  # noqa: E402


def build() -> DocumentObject:
    doc = memo(
        to=("VP of Engineering", "Site Reliability Leadership"),
        from_="Incident Commander — Core Infrastructure SRE",
        date="November 30, 2026",
        subject="SEV-2 Blameless Postmortem: INC-2026-1127 Document Export Latency Spike",
        cc="Customer Support Operations",
        summary=(
            "Between 14:12 and 14:39 UTC on November 27, p99 latency on the synchronous "
            "document export tier climbed from 410ms to 6,800ms after a font-cache "
            "invalidation deployment triggered repeated cold font directory scans. "
            "Zero data loss occurred and automated circuit breakers protected checkout traffic."
        ),
        sections=[
            (
                "1. Impact & Root Cause Summary",
                "Approximately 3.4% of batch export requests timed out during the 27-minute "
                "window. Root cause was traced to clearing the shared font registry cache on "
                "each worker fork rather than pre-warming once in the parent supervisor.",
            ),
        ],
        action_items=[
            "Pre-warm power_docx.text.fonts registry in worker parent process before fork (P0).",
            (
                "Add synthetic canary monitoring p99 export latency with auto-rollback "
                "at 1,500ms (P1)."
            ),
            "Migrate batch export tenants onto async RFC-042 worker pool (P1).",
        ],
        tokens=SRE_AMBER,
        page_size=PageSize.LETTER,
    )

    # Multi-run review comment spanning a key SLA metric phrase
    p_sla = doc.add_paragraph("Monthly error-budget burn from INC-2026-1127 totaled ", style="Body")
    r_a = p_sla.add_run("11.4% of the Q4 SLA")
    r_a.bold = True
    r_b = p_sla.add_run(" (27 degraded minutes)")
    r_b.italic = True
    p_sla.add_run(", leaving 62% error budget remaining for December.")
    doc.add_comment(
        [r_a, r_b],
        text="Confirmed against Prometheus recording rule slo:export_latency_p99:burn_rate.",
        author="Reliability Governance",
        initials="RG",
    )

    doc.add_heading("2. Latency & Error-Rate Telemetry", level=1, keep_with_next=True)
    chart = make_dual_line_chart_png(
        series_a=[410.0, 425.0, 2850.0, 6800.0, 5200.0, 910.0, 405.0],
        series_b=[390.0, 395.0, 410.0, 405.0, 400.0, 398.0, 395.0],
        tokens=SRE_AMBER,
    )
    doc.add_picture(io.BytesIO(chart), fit_to_width=True, max_height=Inches(2.3))
    cap = doc.add_paragraph(
        "Figure 1: Export tier p99 latency during INC-2026-1127 vs. 7-day baseline (ms).",
        style="Caption",
    )
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Exact explicit col_widths table summing cleanly to 6.5in content width
    doc.add_heading("3. Incident Timeline (UTC)", level=1, keep_with_next=True)
    add_styled_table(
        doc,
        headers=("Time (UTC)", "Event & Operator Action", "Owner"),
        rows=[
            (
                "14:08",
                "Release v2.7.4 rolled to 50% of export-api pods in us-east-1.",
                "Deploy Bot",
            ),
            (
                "14:12",
                "p99 export latency crosses 2,500ms; PagerDuty pages primary SRE.",
                "Alerting",
            ),
            (
                "14:19",
                "Flamegraph identifies repeated TrueType scan in worker forks.",
                "On-Call SRE",
            ),
            ("14:26", "Traffic shifted away from v2.7.4; automated rollback initiated.", "IC"),
            ("14:39", "p99 returns to 405ms baseline; incident declared mitigated.", "IC"),
        ],
        tokens=SRE_AMBER,
        col_widths=[Inches(1.0), Inches(4.3), Inches(1.2)],
    )

    add_callout_box(
        doc,
        "What Went Well",
        "Automated alerting fired within 4 minutes, rollback tooling completed in under 13 "
        "minutes, and zero customer documents were corrupted.",
        tokens=SRE_AMBER,
        accent_key="accent",
    )

    # Run tidy() explicitly to demonstrate safe hygiene pass
    doc.tidy()
    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
