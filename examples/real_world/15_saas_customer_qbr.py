"""15 — SaaS Customer QBR (3-page executive review, KPI strip, adoption chart, health scorecard)."""

from __future__ import annotations

import io

from _brands import SAAS_VIOLET
from _common import (
    add_callout_box,
    add_footer_with_page_numbers,
    add_kpi_strip,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    make_dual_line_chart_png,
    save_standalone,
)

ensure_repo_on_path()

from power_docx.design import report  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from power_docx.layout import PageSize  # noqa: E402
from power_docx.shared import Inches  # noqa: E402


def build() -> DocumentObject:
    doc = report(
        title="Q4 2026 Executive Business Review",
        subtitle="Prepared for Meridian Financial Group — Enterprise Platform Tier",
        author="Customer Success & Solutions Architecture",
        date="November 30, 2026",
        organization="Stratos Workflow Cloud",
        executive_summary=(
            "During Q4 2026, Meridian Financial Group expanded active platform adoption by "
            "38% QoQ, automating 41,200 regulated client statements and compliance packs with "
            "99.97% API availability and an estimated 3,140 analyst hours saved."
        ),
        sections=[
            (
                "1. Partnership Value Realized",
                [
                    "Meridian's Wealth Advisory and Institutional Reporting desks migrated 19 "
                    "legacy Word mail-merge templates to declarative YAML pipelines ahead of "
                    "year-end audit freeze.",
                    "Zero schema repair tickets were logged by external audit partners during "
                    "the Q4 dry-run, down from 14 escalations in Q1 2026.",
                ],
            )
        ],
        tokens=SAAS_VIOLET,
        page_size=PageSize.LETTER,
        cover_page=True,
        running_header="Meridian Financial Group — Q4 2026 Executive Business Review",
        running_footer="Confidential — Stratos Workflow Cloud × Meridian Financial",
    )

    add_footer_with_page_numbers(
        doc.sections[0],
        "Stratos Workflow Cloud × Meridian Financial Group — Q4 2026 QBR",
        tokens=SAAS_VIOLET,
    )

    doc.add_heading("2. Usage & Adoption Telemetry", level=1, keep_with_next=True)
    add_kpi_strip(
        doc,
        [
            ("Docs Automated (Q4)", "41,200", "+38% QoQ"),
            ("Active Seats", "312 / 350", "89% Utilized"),
            ("API Availability", "99.97%", "SLA 99.90%"),
            ("Analyst Hours Saved", "3,140 hrs", "$424K Est ROI"),
        ],
        tokens=SAAS_VIOLET,
    )

    chart = make_dual_line_chart_png(
        series_a=[14.2, 18.8, 23.5, 29.4, 35.1, 41.2],
        series_b=[148.0, 176.0, 204.0, 242.0, 279.0, 312.0],
        tokens=SAAS_VIOLET,
        x_labels=["Jul", "Aug", "Sep", "Oct", "Nov", "Dec*"],
        label_a="Monthly Docs (k)",
        label_b="Weekly Active Users",
        title="6-Month Platform Adoption & Automation Growth",
        y_unit="Docs (thousands) / Active Users",
    )
    doc.add_picture(io.BytesIO(chart), fit_to_width=True, max_height=Inches(2.5))
    cap = doc.add_paragraph(
        "Figure 1: Automated document volume (thousands) vs. weekly active licensed seats.",
        style="Caption",
    )
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_page_break()
    doc.add_heading("3. Account Health Scorecard", level=1, keep_with_next=True)
    add_styled_table(
        doc,
        headers=("Dimension", "Q3 Score", "Q4 Score", "Benchmark", "Health"),
        rows=[
            ("Seat Activation Rate", "76%", "89%", "80%", "Healthy"),
            ("Automated XSD Validation Adoption", "64%", "100%", "90%", "Exceeded"),
            ("Mean Time to Support Resolution", "5.4 hrs", "2.1 hrs", "4.0 hrs", "Exceeded"),
            ("EMEA Desk Template Migration", "40%", "65%", "85%", "Watch"),
            ("Executive Sponsor Engagement", "92%", "95%", "85%", "Healthy"),
        ],
        tokens=SAAS_VIOLET,
        col_ratios=[2.3, 0.9, 0.9, 1.0, 1.0],
        right_align_cols={1, 2, 3},
        status_col=4,
    )

    doc.add_heading("4. Support & SLA Summary", level=1, keep_with_next=True)
    p_sla = doc.add_paragraph(
        "All 11 priority tickets submitted in Q4 met contractual response SLAs. ", style="Body"
    )
    r_hl = p_sla.add_run("Two font-substitution tickets in the Frankfurt cluster")
    r_hl.bold = True
    p_sla.add_run(" were permanently resolved by pinning Noto Sans CJK and Carlito metrics in the ")
    p_sla.add_hyperlink("https://status.stratos-cloud.example/meridian", "Dedicated Tenant Portal")
    p_sla.add_run(".")
    doc.add_comment(
        r_hl,
        text=(
            "Confirm with Frankfurt IT Ops that custom corporate TTFs are mirrored in EU-Central-1."
        ),
        author="Solutions Architect",
        initials="SA",
    )

    doc.add_heading("5. Q1 2027 Mutual Action Plan", level=1, keep_with_next=True)
    add_styled_table(
        doc,
        headers=(
            "Workstream",
            "Deliverable",
            "Stratos Owner",
            "Meridian Owner",
            "Target",
            "Status",
        ),
        rows=[
            (
                "EMEA Rollout",
                "Migrate remaining 7 London templates",
                "A. Patel",
                "C. Wright",
                "Jan 22",
                "In Progress",
            ),
            (
                "SSO Upgrade",
                "Enable SCIM group sync for EU desks",
                "M. Silva",
                "R. Becker",
                "Feb 05",
                "Planned",
            ),
            (
                "Visual QA",
                "Wire power-docx review into GitLab CI",
                "A. Patel",
                "L. Chen",
                "Feb 19",
                "On Track",
            ),
            (
                "Renewal Prep",
                "Review 500-seat enterprise expansion",
                "K. Ross",
                "S. Morgan",
                "Mar 10",
                "On Track",
            ),
        ],
        tokens=SAAS_VIOLET,
        col_ratios=[1.1, 2.0, 0.9, 0.95, 0.7, 0.95],
        status_col=5,
        font_size_pt=8.5,
    )

    add_callout_box(
        doc,
        "Expansion Opportunity — Q2 2027",
        "Onboarding Meridian's APAC Private Banking division (+140 seats) is projected to "
        "unlock an additional 1,900 analyst hours/quarter and qualify for Volume Tier 3 pricing.",
        tokens=SAAS_VIOLET,
        tone="success",
    )

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
