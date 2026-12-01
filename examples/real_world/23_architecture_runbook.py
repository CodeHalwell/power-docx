"""23 — SRE Disaster Recovery Runbook (4 callout tones, bash/YAML code, 4 restarted procedures)."""

from __future__ import annotations

import io

from _brands import DEVELOPER_CYAN
from _common import (
    add_callout_box,
    add_footer_with_page_numbers,
    add_kpi_strip,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    make_architecture_diagram_png,
    save_standalone,
)

ensure_repo_on_path()

from power_docx import Document, PageSize  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from power_docx.shared import Inches  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "RUNBOOK-DR-07: Multi-Region Active-Passive Failover Procedure"
    doc.core_properties.author = "Site Reliability Engineering"

    sec = doc.sections[0]
    sec.set_page_size(PageSize.LETTER).set_margins(all=Inches(0.8))
    DEVELOPER_CYAN.apply_to(doc)
    sec.different_first_page_header_footer = True
    sec.header.paragraphs[0].text = "RUNBOOK-DR-07 — Regional Disaster Recovery & Failover"
    sec.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_footer_with_page_numbers(
        sec, "SRE Production Runbook — Classification: Internal Operational", tokens=DEVELOPER_CYAN
    )

    doc.add_heading("RUNBOOK-DR-07: Regional Failover & Recovery", level=0)
    doc.add_paragraph(
        "Primary: us-east-1  →  Standby: us-west-2  |  Last Game-Day Verified: Nov 18, 2026",
        style="Subtitle",
    )

    add_kpi_strip(
        doc,
        [
            ("RTO Target", "< 15 min", "Last Drill: 9m 40s"),
            ("RPO Target", "< 30 sec", "Async WAL: 4.2s"),
            ("Standby Warmth", "Pilot Light+", "Auto-scales 8x"),
            ("Runbook Owner", "Core SRE", "Review: Quarterly"),
        ],
        tokens=DEVELOPER_CYAN,
    )

    add_callout_box(
        doc,
        "DANGER — Irreversible Split-Brain Prevention",
        "NEVER promote the us-west-2 PostgreSQL replica before confirming us-east-1 write "
        "endpoints are fenced at the Global Load Balancer and pgBouncer write pools are drained. "
        "Dual-primary writes will require manual ledger reconciliation.",
        tokens=DEVELOPER_CYAN,
        tone="danger",
    )

    topo = make_architecture_diagram_png(
        [
            ("Global DNS / WAF", "Route53 health +\nweighted shift"),
            ("Fence Primary", "Drain us-east-1\nset read-only"),
            ("Promote Standby", "PostgreSQL WAL\npromote us-west-2"),
            ("Scale Workers", "HPA 8 -> 64 pods\nwarm font cache"),
            ("Verify SLOs", "Canary compile +\nXSD smoke gate"),
        ],
        tokens=DEVELOPER_CYAN,
        title="Five-Phase Regional Failover Execution Sequence",
        width=1120,
        height=280,
    )
    doc.add_picture(io.BytesIO(topo), fit_to_width=True, max_height=Inches(1.9))
    cap = doc.add_paragraph(
        "Figure 1: Deterministic failover choreography with fencing guardrails.", style="Caption"
    )
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Procedure 1 (restarted at 1.)
    doc.add_heading("1. Pre-Flight Verification & Authorization", level=1, keep_with_next=True)
    add_callout_box(
        doc,
        "Authorization Gate",
        "Failover requires explicit approval from the Incident Commander (IC) and the on-call "
        "VP of Engineering in #inc-war-room prior to executing Step 2.",
        tokens=DEVELOPER_CYAN,
        tone="info",
    )
    doc.add_numbered_list(
        [
            "Confirm outage is regional (not a bad deployment) via AWS Health & synthetic probes.",
            "Declare SEV-1 in PagerDuty and verify standby replication lag is < 30 seconds.",
            "Verify your kubectl context points to prod-us-west-2-dr and MFA token is fresh.",
            "Snapshot current Route53 traffic weights for automated failback auditability.",
        ]
    )
    doc.add_paragraph(
        "# Check replication lag on standby cluster before fencing\n"
        "kubectl --context prod-us-west-2-dr exec -n db sts/pg-standby-0 -- \\\n"
        '  psql -U repl_monitor -c "SELECT now() - pg_last_xact_replay_timestamp() AS lag;"',
        style="Code",
    )

    # Page 2: Procedure 2 & Procedure 3
    doc.add_heading(
        "2. Execute Primary Fencing & Standby Promotion",
        level=1,
        keep_with_next=True,
        page_break_before=True,
    )
    add_callout_box(
        doc,
        "Warning — Expected 90-Second Read-Only Window",
        "Export API writes return HTTP 503 with Retry-After: 30 during the 60–90 second "
        "database promotion window. Read-only CDN artifact downloads remain 100% available.",
        tokens=DEVELOPER_CYAN,
        tone="warning",
    )
    doc.add_numbered_list(
        [
            "Fence us-east-1 ingress by setting weighted DNS record us-east-1=0, us-west-2=100.",
            "Drain active pgBouncer writer connections in us-east-1 (max wait 20 seconds).",
            "Promote PostgreSQL standby cluster in us-west-2 using the signed DR manifest below.",
            "Scale document render worker Deployment in us-west-2 from 8 to 64 replicas.",
            "Flush stale regional Redis session pointers so clients reconnect to us-west-2.",
        ]
    )
    doc.add_paragraph(
        "# Terraform / ArgoCD failover overlay (clusters/prod-us-west-2/dr-override.yaml)\n"
        "regionRole: primary\n"
        "database:\n"
        "  promoteStandby: true\n"
        "  readOnlyFallback: false\n"
        "renderWorkers:\n"
        "  minReplicas: 64\n"
        "  prewarmFontRegistry: true",
        style="Code",
    )

    # Procedure 3 (restarted at 1.)
    doc.add_heading(
        "3. Post-Failover Data Integrity & Smoke Verification", level=1, keep_with_next=True
    )
    doc.add_numbered_list(
        [
            "Run synthetic compile + offline XSD validation probe against us-west-2 API endpoint.",
            "Verify p99 latency < 800ms and 5xx error rate < 0.05% for 10 consecutive minutes.",
            "Confirm webhook deliveries to top 10 enterprise tenants succeed with HTTP 200.",
            "Post status update to status.atlas-api.example marking regional failover complete.",
        ]
    )
    add_callout_box(
        doc,
        "Success Criteria Met",
        "Once all four checks stay green for 15 continuous minutes, downgrade the incident "
        "from SEV-1 to Monitoring and schedule failback during the next maintenance window.",
        tokens=DEVELOPER_CYAN,
        tone="success",
    )

    # Page 3: Procedure 4 (Failback) + Escalation Matrix
    doc.add_heading(
        "4. Planned Failback to us-east-1", level=1, keep_with_next=True, page_break_before=True
    )
    doc.add_numbered_list(
        [
            "Rebuild us-east-1 PostgreSQL as a streaming replica of us-west-2 via pg_basebackup.",
            "Wait until continuous WAL replay lag holds steady under 2 seconds for 4 hours.",
            "Schedule a 5-minute maintenance banner and repeat Procedure 2 in reverse direction.",
            "Log total RTO/RPO metrics and action items in the quarterly DR game-day ledger.",
        ]
    )

    doc.add_heading("5. Escalation Contact Matrix", level=1, keep_with_next=True)
    add_styled_table(
        doc,
        headers=("Role", "Primary Contact", "Escalation Path", "Pager SLA", "Status"),
        rows=[
            ("Incident Commander", "SRE On-Call Primary", "PagerDuty: #dr-ic", "5 min", "On Track"),
            (
                "Database Lead",
                "M. Kowalski (Staff DBA)",
                "PagerDuty: #db-core",
                "10 min",
                "On Track",
            ),
            (
                "Network / DNS Lead",
                "T. Osei (Principal Net)",
                "PagerDuty: #edge-net",
                "10 min",
                "On Track",
            ),
            ("Security Officer", "R. Delgado (CISO)", "Signal / #sec-bridge", "15 min", "On Track"),
            (
                "Executive Comms",
                "H. Brooks (VP Comms)",
                "PagerDuty: #exec-pr",
                "30 min",
                "On Track",
            ),
        ],
        tokens=DEVELOPER_CYAN,
        col_ratios=[1.3, 1.5, 1.4, 0.85, 0.9],
        status_col=4,
        font_size_pt=8.5,
    )

    p_ref = doc.add_paragraph(
        "Automated DR drill logs and Terraform modules are archived at ", style="Body"
    )
    p_ref.add_hyperlink(
        "https://github.internal.example/sre/dr-runbooks", "sre/dr-runbooks", bold=True
    )
    p_ref.add_run(".")

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
