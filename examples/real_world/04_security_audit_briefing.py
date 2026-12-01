"""04 — Cybersecurity Audit Briefing (labeled risk heatmap, severity register, 1-page brief)."""

from __future__ import annotations

import io
import json
import tempfile
from pathlib import Path

from _brands import CYBER_CRIMSON
from _common import (
    add_callout_box,
    add_footer_with_page_numbers,
    add_kpi_strip,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    make_risk_heatmap_png,
    save_standalone,
)

ensure_repo_on_path()

from power_docx import Document, PageSize, audit  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from power_docx.shared import Inches, Pt  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "Q4 2026 Enterprise Security Posture & Risk Briefing"
    doc.core_properties.author = "Office of the CISO"
    doc.core_properties.subject = "Board Risk Committee Assessment"

    section = doc.sections[0]
    section.set_page_size(PageSize.LETTER).set_margins(
        top=Inches(0.62), bottom=Inches(0.62), left=Inches(0.72), right=Inches(0.72)
    )
    CYBER_CRIMSON.apply_to(doc)

    # Compact vertical rhythm so the entire CISO brief sits cleanly on 1 high-impact page
    for name, before, after in (
        ("Title", 0, 2),
        ("Subtitle", 0, 6),
        ("Heading 1", 9, 3),
        ("Caption", 2, 4),
        ("Quote", 5, 2),
    ):
        st = doc.styles[name]
        st.paragraph_format.space_before = Pt(before)  # type: ignore[union-attr]
        st.paragraph_format.space_after = Pt(after)  # type: ignore[union-attr]

    add_footer_with_page_numbers(
        section,
        "TLP:AMBER — Office of the CISO | Board Risk & Audit Committee",
        tokens=CYBER_CRIMSON,
    )

    doc.add_heading("Enterprise Security Posture Briefing", level=0)
    doc.add_paragraph(
        "Q4 2026 Penetration Test, Supply-Chain Hardening, and Remediation Tracker",
        style="Subtitle",
    )

    add_kpi_strip(
        doc,
        [
            ("Critical Findings", "0", "-2 vs Q3"),
            ("High Findings", "2", "Patch in 14d"),
            ("Mean Time to Patch", "4.2d", "SLA <= 7d"),
            ("MFA Coverage", "99.8%", "+0.6% QoQ"),
        ],
        tokens=CYBER_CRIMSON,
    )

    add_callout_box(
        doc,
        "Executive Assessment",
        "Zero critical vulnerabilities remain open across external internet-facing assets. "
        "Two high-severity findings in legacy document-ingestion workers are scheduled for "
        "remediation prior to December 15.",
        tokens=CYBER_CRIMSON,
        tone="danger",
    )

    doc.add_heading(
        "1. Residual Risk Heatmap (Likelihood vs. Impact)", level=1, keep_with_next=True
    )
    heatmap = make_risk_heatmap_png(
        [
            [2, 3, 4, 4],
            [1, 2, 3, 4],
            [0, 1, 2, 3],
            [0, 0, 1, 2],
        ],
        tokens=CYBER_CRIMSON,
        row_labels=["Almost Certain", "Likely", "Possible", "Unlikely"],
        col_labels=["Minor", "Moderate", "Major", "Severe"],
        cell_labels=[
            ["0 open", "0 open", "0 open", "0 open"],
            ["1 low", "1 med", "2 high", "0 crit"],
            ["3 low", "2 med", "0 high", "0 crit"],
            ["4 pass", "2 pass", "1 pass", "0 crit"],
        ],
        title="Residual Control Risk Distribution (16 Assessed Domains)",
        width=980,
        height=370,
    )
    doc.add_picture(io.BytesIO(heatmap), max_width=Inches(6.2), max_height=Inches(2.15))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap = doc.add_paragraph(
        "Figure 1: Residual risk grid across 16 assessed control domains (0 critical open).",
        style="Caption",
    )
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_heading("2. Open Findings Register", level=1, keep_with_next=True)
    add_styled_table(
        doc,
        headers=("ID", "Domain", "Finding Summary", "Severity", "Target SLA", "Status"),
        rows=[
            (
                "SEC-401",
                "Document Parser",
                "Enforce resolve_entities=False on legacy XML hook",
                "High",
                "2026-12-10",
                "In Progress",
            ),
            (
                "SEC-404",
                "CI/CD Secrets",
                "Migrate remaining OIDC tokens to short-lived grants",
                "High",
                "2026-12-15",
                "In Progress",
            ),
            (
                "SEC-409",
                "API Gateway",
                "Tighten per-tenant burst quotas on export endpoint",
                "Medium",
                "2027-01-05",
                "On Track",
            ),
            (
                "SEC-412",
                "Observability",
                "Mask PII headers in debug trace exporter",
                "Low",
                "2027-01-20",
                "Approved",
            ),
            (
                "SEC-388",
                "KMS Rotation",
                "Automated 90-day key rotation verified",
                "Low",
                "Completed",
                "Pass",
            ),
        ],
        tokens=CYBER_CRIMSON,
        col_ratios=[0.85, 1.25, 2.6, 0.85, 0.95, 0.95],
        status_col=3,
        font_size_pt=8.5,
        compact=True,
    )

    doc.add_paragraph(
        '"Automated offline XSD validation and no-network XML parsers eliminated an entire '
        'category of XXE and archive-bomb edge cases from our document pipeline."',
        style="Quote",
    )

    doc = finalize_and_validate(doc)

    # Demonstrate read-only audit() + static review bundle verification
    audit_report = audit(doc)
    assert not audit_report.has_errors
    with tempfile.TemporaryDirectory(prefix="power_docx_sec_review_") as td:
        review_dir = Path(td) / "sec-review"
        bundle = doc.review(review_dir, render=False)
        assert bundle.passed is True
        manifest = json.loads((review_dir / "manifest.json").read_text(encoding="utf-8"))
        assert manifest["schema_checked"] is True
        assert manifest["schema_violations"] == []

    return doc


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
