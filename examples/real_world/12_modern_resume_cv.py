"""12 — Modern Software Architect Resume / CV (tab-stop dates, hyperlinks, skills matrix)."""

from __future__ import annotations

from _brands import CAREER_SLATE
from _common import (
    add_divider,
    add_footer_with_page_numbers,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    pick_rgb,
    save_standalone,
)

ensure_repo_on_path()

from power_docx import Document, PageSize  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.text import WD_TAB_ALIGNMENT  # noqa: E402
from power_docx.shared import Inches, Pt, RGBColor  # noqa: E402


def _add_role_header(
    doc: DocumentObject,
    role: str,
    company: str,
    dates: str,
    *,
    width: Inches,
    primary: RGBColor,
    muted: RGBColor,
) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(5)
    p.paragraph_format.space_after = Pt(1.5)
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.tab_stops.add_tab_stop(  # type: ignore[reportUnknownMemberType]
        width, WD_TAB_ALIGNMENT.RIGHT
    )
    r_role = p.add_run(role)
    r_role.bold = True
    r_role.font.size = Pt(10.5)
    r_role.font.color.rgb = primary
    r_co = p.add_run(f"  |  {company}")
    r_co.bold = True
    r_co.font.size = Pt(10)
    r_co.font.color.rgb = muted
    r_dt = p.add_run(f"\t{dates}")
    r_dt.italic = True
    r_dt.font.size = Pt(9.5)
    r_dt.font.color.rgb = muted


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "Jordan Alvarez — Principal Distributed Systems Architect CV"
    doc.core_properties.author = "Jordan Alvarez"

    sec = doc.sections[0]
    sec.set_page_size(PageSize.LETTER).set_margins(
        top=Inches(0.5), bottom=Inches(0.5), left=Inches(0.72), right=Inches(0.72)
    )
    CAREER_SLATE.apply_to(doc)
    for name, before, after in (
        ("Heading 1", 7, 2),
        ("Body", 0, 2.5),
        ("List Bullet", 0, 1.5),
    ):
        st = doc.styles[name]
        st.paragraph_format.space_before = Pt(before)  # type: ignore[union-attr]
        st.paragraph_format.space_after = Pt(after)  # type: ignore[union-attr]

    add_footer_with_page_numbers(sec, "Jordan Alvarez — Curriculum Vitae", tokens=CAREER_SLATE)

    primary = pick_rgb(CAREER_SLATE, "primary", fallback=RGBColor(0x1E, 0x29, 0x3B))
    accent = pick_rgb(CAREER_SLATE, "accent", fallback=RGBColor(0x1D, 0x4E, 0xD8))
    muted = pick_rgb(CAREER_SLATE, "muted", fallback=RGBColor(0x47, 0x55, 0x69))
    col_w = Inches(sec.content_width.inches)

    # Name + clickable contact bar
    p_name = doc.add_paragraph()
    p_name.paragraph_format.space_after = Pt(2)
    rn = p_name.add_run("JORDAN ALVAREZ")
    rn.bold = True
    rn.font.size = Pt(22)
    rn.font.color.rgb = primary

    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_after = Pt(4)
    rt = p_title.add_run(
        "Principal Distributed Systems & Document Platform Architect  •  Seattle, WA"
    )
    rt.bold = True
    rt.font.size = Pt(11)
    rt.font.color.rgb = accent

    p_contact = doc.add_paragraph()
    p_contact.paragraph_format.space_after = Pt(4)
    p_contact.add_hyperlink("mailto:jordan.alvarez@example.dev", "jordan.alvarez@example.dev")
    p_contact.add_run("   |   ")
    p_contact.add_hyperlink("https://github.com/jalvarez-sys", "github.com/jalvarez-sys")
    p_contact.add_run("   |   ")
    p_contact.add_hyperlink(
        "https://linkedin.com/in/jalvarez-arch", "linkedin.com/in/jalvarez-arch"
    )
    p_contact.add_run("   |   +1 (206) 555-0198")
    for r in p_contact.runs:
        r.font.size = Pt(9.5)
        r.font.color.rgb = muted

    add_divider(doc, tokens=CAREER_SLATE, thickness_pt=1.5, space_before=Pt(1), space_after=Pt(6))

    # Executive summary
    doc.add_heading("PROFESSIONAL SUMMARY", level=1, keep_with_next=True)
    doc.add_paragraph(
        "Principal engineer with 12+ years architecting high-throughput document compilation "
        "pipelines, multi-region Kubernetes data planes, and zero-trust developer platforms. "
        "Track record of scaling SaaS APIs past 180M monthly requests at 99.99% availability "
        "while mentoring 40+ senior and staff engineers.",
        style="Body",
    )

    # Core technical competencies matrix
    doc.add_heading("TECHNICAL COMPETENCIES", level=1, keep_with_next=True)
    add_styled_table(
        doc,
        headers=("Domain", "Primary Stack & Standards"),
        rows=[
            ("Languages & Runtimes", "Python 3.12, Rust, Go, TypeScript, SQL, C++20"),
            ("Document & XML Systems", "ISO/IEC 29500 OOXML, XSD/lxml, PDF/A, HarfBuzz, Pillow"),
            ("Distributed Infrastructure", "Kubernetes, gRPC, Kafka, PostgreSQL, Redis, Terraform"),
            ("Reliability & Security", "OpenTelemetry, Prometheus, SLSA L3, SOC 2, mTLS/SPIFFE"),
        ],
        tokens=CAREER_SLATE,
        col_ratios=[1.7, 4.8],
        font_size_pt=9.0,
        compact=True,
    )

    # Experience section
    doc.add_heading("EXPERIENCE", level=1, keep_with_next=True)
    _add_role_header(
        doc,
        "Principal Systems Architect",
        "Atlas Document Systems (Seattle, WA)",
        "2023 – Present",
        width=col_w,
        primary=primary,
        muted=muted,
    )
    for item in (
        "Architected an event-sourced OOXML document compilation and offline XSD validation "
        "platform serving 420 enterprise finance and clinical customers (99.98% SLA).",
        "Designed a page-aware layout engine and declarative YAML composer, cutting customer "
        "onboarding time for regulated quarterly reports from 3 weeks to 2 days.",
        "Led RFC-042 async worker migration, reducing p99 PDF/PNG visual review latency by 87% "
        "and saving $1.4M/yr in compute spend.",
    ):
        doc.add_paragraph(item, style="List Bullet")

    _add_role_header(
        doc,
        "Staff Software Engineer — Cloud Data Platform",
        "Cascadia FinTech (Seattle, WA)",
        "2019 – 2023",
        width=col_w,
        primary=primary,
        muted=muted,
    )
    for item in (
        "Built deterministic multi-currency ledger reconciliation pipelines processing $18B+ "
        "in annual settlement volume across 14 regulatory jurisdictions.",
        "Introduced automated schema contract testing and zero-downtime PostgreSQL sharding, "
        "eliminating 100% of Sev-1 schema rollout incidents over 36 months.",
        "Authored internal engineering career ladder and led 16 cross-team architecture reviews.",
    ):
        doc.add_paragraph(item, style="List Bullet")

    _add_role_header(
        doc,
        "Senior Backend Engineer",
        "Meridian Analytics (San Francisco, CA)",
        "2015 – 2019",
        width=col_w,
        primary=primary,
        muted=muted,
    )
    for item in (
        "Engineered real-time anomaly detection ingestion in Go and Kafka sustaining 220k "
        "events/sec with sub-150ms end-to-end alerting latency.",
        "Migrated monolithic reporting export service to containerized workers, improving "
        "memory efficiency by 3.4x.",
    ):
        doc.add_paragraph(item, style="List Bullet")

    # Education & Selected Speaking / OSS
    doc.add_heading("EDUCATION & SELECTED PUBLICATIONS", level=1, keep_with_next=True)
    _add_role_header(
        doc,
        "M.S. in Computer Science (Distributed Systems)",
        "University of Washington",
        "2013 – 2015",
        width=col_w,
        primary=primary,
        muted=muted,
    )
    _add_role_header(
        doc,
        "B.S. in Computer Engineering (Magna Cum Laude)",
        "University of Michigan",
        "2009 – 2013",
        width=col_w,
        primary=primary,
        muted=muted,
    )

    p_pub = doc.add_paragraph(style="List Bullet")
    p_pub.add_run("Speaker, PyCon US 2026: ")
    r_talk = p_pub.add_run('"Zero-Repair OOXML: Offline XSD Gates for Agentic Document Pipelines"')
    r_talk.italic = True
    p_pub.add_run(" — ")
    p_pub.add_hyperlink("https://pycon.example/2026/zero-repair-ooxml", "Slides & Video")

    p_oss = doc.add_paragraph(style="List Bullet")
    p_oss.add_run("Core Maintainer: ")
    p_oss.add_hyperlink("https://github.com/CodeHalwell/power-docx", "power-docx")
    p_oss.add_run(" — Pure-Python page-aware Word authoring, linting, and validation library.")

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
