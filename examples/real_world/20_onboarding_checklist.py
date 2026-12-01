"""20 — Engineering 30/60/90-Day Onboarding Workbook (checklists, steps, code, sign-off)."""

from __future__ import annotations

from _brands import LAUNCH_COBALT
from _common import (
    add_callout_box,
    add_footer_with_page_numbers,
    add_signature_block,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    save_standalone,
)

ensure_repo_on_path()

from power_docx import Document, PageSize  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from power_docx.shared import Inches  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "30/60/90-Day Engineering Onboarding Workbook"
    doc.core_properties.author = "Engineering Enablement"

    sec = doc.sections[0]
    sec.set_page_size(PageSize.LETTER).set_margins(all=Inches(0.8))
    LAUNCH_COBALT.apply_to(doc)
    sec.different_first_page_header_footer = True
    sec.header.paragraphs[0].text = "Engineering Onboarding Workbook — 30 / 60 / 90-Day Plan"
    sec.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_footer_with_page_numbers(
        sec, "Atlas Engineering — New Hire Onboarding Workbook (2027)", tokens=LAUNCH_COBALT
    )

    doc.add_heading("Engineering 30 / 60 / 90-Day Onboarding Workbook", level=0)
    doc.add_paragraph(
        "Structured Ramp-Up Checklist, Workstation Setup, and Milestone Sign-Off",
        style="Subtitle",
    )

    add_styled_table(
        doc,
        headers=("New Hire", "Role & Level", "Team", "Onboarding Buddy", "Start Date"),
        rows=[
            (
                "Alex Rivera",
                "Senior Platform Engineer (L5)",
                "Document Core",
                "Priya Nair (Staff Eng)",
                "Jan 11, 2027",
            )
        ],
        tokens=LAUNCH_COBALT,
        col_ratios=[1.2, 1.55, 1.1, 1.45, 0.95],
        font_size_pt=8.5,
    )

    add_callout_box(
        doc,
        "Welcome to Document Core!",
        "Your first 90 days are designed for sustainable mastery—not rushing. Pair often "
        "with your buddy, ask questions openly in #eng-onboarding, and log friction points "
        "so we continuously improve this guide.",
        tokens=LAUNCH_COBALT,
        tone="info",
    )

    # Restarted Numbered List #1: Day 1 Workstation Setup
    doc.add_heading("1. Day-1 Workstation & Toolchain Setup", level=1, keep_with_next=True)
    doc.add_numbered_list(
        [
            "Configure hardware security key (YubiKey) with Okta SSO, GitHub Enterprise, and AWS.",
            "Clone the core monorepo and install Python 3.12, uv, and LibreOffice renderers.",
            "Install the bundled coding-agent skill into your IDE workspace.",
            "Run the smoke-test command below and confirm all unit, lint, and XSD gates pass.",
        ]
    )
    doc.add_paragraph(
        "uv sync && uv run power-docx-skill install .claude/skills/power-docx\n"
        "uv run ruff check src tests && uv run pytest -q tests/test_validation.py",
        style="Code",
    )

    p_links = doc.add_paragraph("Essential bookmarks: ", style="Body")
    p_links.add_hyperlink(
        "https://wiki.atlas.example/eng-handbook", "Engineering Handbook", bold=True
    )
    p_links.add_run("  •  ")
    p_links.add_hyperlink(
        "https://wiki.atlas.example/rfc-index", "Architecture RFC Index", bold=True
    )
    p_links.add_run("  •  ")
    p_links.add_hyperlink(
        "https://grafana.atlas.example/d/core", "Production Dashboards", bold=True
    )

    # Week 1 Checklist
    doc.add_heading(
        "2. Days 1–30: Foundations & First Production Ship", level=1, keep_with_next=True
    )
    add_styled_table(
        doc,
        headers=("Done", "Task / Deliverable", "Target", "Buddy / Reviewer"),
        rows=[
            (
                "☐",
                "Complete InfoSec, GDPR, and SOC 2 compliance training modules",
                "Day 3",
                "People Ops",
            ),
            (
                "☐",
                "Ship first starter PR (bug fix or lint rule) with full unit tests",
                "Day 7",
                "Priya Nair",
            ),
            (
                "☐",
                "Shadow two on-call incident triage rotations (no pager duty yet)",
                "Day 14",
                "SRE Lead",
            ),
            (
                "☐",
                "Walk through ECMA-376 XSD validation and save->open->save pipeline",
                "Day 21",
                "Tech Lead",
            ),
            (
                "☐",
                "Deliver end-to-end feature PR with visual review bundle sign-off",
                "Day 30",
                "Eng Manager",
            ),
        ],
        tokens=LAUNCH_COBALT,
        col_ratios=[0.55, 3.85, 0.75, 1.25],
        center_align_cols={0},
        font_size_pt=9.0,
    )

    # Page 2: 60 & 90 Days + First PR Review Protocol (Restarted List #2!) + Sign-off
    doc.add_page_break()
    doc.add_heading(
        "3. Days 31–60: Ownership & Cross-Team Collaboration", level=1, keep_with_next=True
    )
    add_styled_table(
        doc,
        headers=("Done", "Task / Deliverable", "Target", "Stakeholder"),
        rows=[
            (
                "☐",
                "Author and present one short Design Doc / RFC at Architecture Review",
                "Day 42",
                "Staff Group",
            ),
            (
                "☐",
                "Review 8+ pull requests across layout, compose, and validation modules",
                "Day 50",
                "Core Team",
            ),
            (
                "☐",
                "Join secondary on-call rotation and complete one game-day failover drill",
                "Day 55",
                "SRE On-Call",
            ),
            (
                "☐",
                "Pair with Solutions Architecture on one live enterprise customer POC",
                "Day 60",
                "Solutions Eng",
            ),
        ],
        tokens=LAUNCH_COBALT,
        col_ratios=[0.55, 3.85, 0.75, 1.25],
        center_align_cols={0},
        font_size_pt=9.0,
    )

    doc.add_heading("4. Days 61–90: Autonomous Delivery & Impact", level=1, keep_with_next=True)
    add_styled_table(
        doc,
        headers=("Done", "Task / Deliverable", "Target", "Stakeholder"),
        rows=[
            (
                "☐",
                "Lead a multi-sprint roadmap deliverable from RFC through GA launch",
                "Day 75",
                "Eng Manager",
            ),
            (
                "☐",
                "Present a 15-minute lightning demo at Engineering All-Hands",
                "Day 80",
                "VP Eng",
            ),
            (
                "☐",
                "Update this onboarding workbook with 3 improvements from your ramp",
                "Day 85",
                "DevEx Team",
            ),
            (
                "☐",
                "Complete 90-day career calibration and Q2 goal-setting session",
                "Day 90",
                "Eng Manager",
            ),
        ],
        tokens=LAUNCH_COBALT,
        col_ratios=[0.55, 3.85, 0.75, 1.25],
        center_align_cols={0},
        font_size_pt=9.0,
    )

    # Restarted Numbered List #2: PR Quality Protocol
    doc.add_heading("5. Pull Request Quality Protocol", level=1, keep_with_next=True)
    doc.add_numbered_list(
        [
            "Verify zero warnings under ruff check, pyright strict mode, and pytest.",
            "Attach rendered PNG contact sheets whenever a PR touches layout, design, or examples.",
            "Update HISTORY.rst and sync bundled agent skills whenever public APIs change.",
        ]
    )

    doc.add_heading("6. 90-Day Graduation Sign-Off", level=1, keep_with_next=True)
    add_signature_block(
        doc,
        [
            ("New Hire", "Alex Rivera — Senior Platform Engineer"),
            ("Onboarding Buddy", "Priya Nair — Staff Engineer"),
            ("Engineering Manager", "Jordan Brooks — Core Platform"),
        ],
        tokens=LAUNCH_COBALT,
    )

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
