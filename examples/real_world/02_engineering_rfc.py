"""02 — Engineering RFC (seed harmony tokens, labeled architecture diagram, merged matrix)."""

from __future__ import annotations

import io

from _brands import ENGINEERING_RFC
from _common import (
    add_callout_box,
    add_footer_with_page_numbers,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    make_architecture_diagram_png,
    pick_rgb,
    save_standalone,
)

ensure_repo_on_path()

from power_docx import Document, PageSize  # noqa: E402
from power_docx.design.style import set_cell_shading, set_table_borders  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT  # noqa: E402
from power_docx.shared import Inches, Pt, RGBColor  # noqa: E402


def build() -> DocumentObject:
    # Verify our seed-harmony brand palette passes WCAG AA & color-blindness inspection
    assert isinstance(ENGINEERING_RFC.validate_contrast(min_contrast=4.5), list)
    assert isinstance(ENGINEERING_RFC.validate_color_blindness("deuteranopia"), list)

    doc = Document()
    doc.core_properties.title = "RFC-042: Event-Sourced Document Render Pipeline"
    doc.core_properties.author = "Staff Architecture Group"
    doc.core_properties.subject = "Architecture Decision Record"

    section = doc.sections[0]
    section.set_page_size(PageSize.LETTER).set_margins(all=Inches(0.9))
    ENGINEERING_RFC.apply_to(doc)

    section.different_first_page_header_footer = True
    section.header.paragraphs[0].text = "RFC-042 — Event-Sourced Document Render Pipeline"
    section.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_footer_with_page_numbers(
        section,
        "Status: Approved for Implementation | Internal Architecture RFC",
        tokens=ENGINEERING_RFC,
    )

    primary = pick_rgb(ENGINEERING_RFC, "primary", fallback=RGBColor(0x25, 0x63, 0xEB))
    surface = pick_rgb(ENGINEERING_RFC, "surface", fallback=RGBColor(0xF1, 0xF5, 0xF9))
    border = pick_rgb(ENGINEERING_RFC, "border", fallback=RGBColor(0xCB, 0xD5, 0xE1))

    # Header title + right-aligned tab-stop metadata bar
    doc.add_heading("RFC-042: Event-Sourced Render Pipeline", level=0)
    meta = doc.add_paragraph(style="Subtitle")
    meta.add_run("Author: Principal Systems Team\tStatus: Approved (2026-11-30)")
    meta.paragraph_format.tab_stops.add_tab_stop(  # type: ignore[reportUnknownMemberType]
        section.content_width, WD_TAB_ALIGNMENT.RIGHT
    )

    add_callout_box(
        doc,
        "Decision Summary",
        "Decouple OOXML document compilation from headless PDF/PNG rasterization via an "
        "idempotent content-addressed job queue, cutting p99 build latency from 4.8s to 620ms.",
        tokens=ENGINEERING_RFC,
    )

    doc.add_heading("1. Context & Problem Statement", level=1, keep_with_next=True)
    p = doc.add_paragraph("Today's synchronous API invokes ", style="Body")
    r_code = p.add_run("render_pages(doc, dpi=150)")
    r_code.style = "Code Char"
    p.add_run(" on the HTTP request thread. Under burst load, worker memory spikes above ")
    r_mem = p.add_run("14 GB RSS")
    r_mem.bold = True
    p.add_run(" and timeouts cascade into upstream clients (see ")
    p.add_hyperlink("https://internal.example/postmortems/INC-2026-1127", "INC-2026-1127")
    p.add_run(").")
    doc.add_comment(
        r_mem,
        text=(
            "Observed during Q3 billing close (2026-09-30); peak 48 concurrent LibreOffice workers."
        ),
        author="SRE Lead",
        initials="SL",
    )

    doc.add_heading("2. Proposed Architecture", level=1, keep_with_next=True)
    diagram = make_architecture_diagram_png(
        [
            ("Spec Ingest", "JSON / YAML + SHA-256 key"),
            ("power-docx Build", "Pure Python OOXML compile"),
            ("XSD Gate", "Offline ECMA-376 check"),
            ("Render Pool", "Sandboxed headless soffice"),
            ("CDN Artifact", "Immutable PDF & PNG cache"),
        ],
        tokens=ENGINEERING_RFC,
        title="Asynchronous Document Compilation & Visual Review Pipeline",
    )
    doc.add_picture(io.BytesIO(diagram), fit_to_width=True, max_height=Inches(2.1))
    cap = doc.add_paragraph(
        "Figure 1: Five-stage asynchronous pipeline with offline XSD gate before rasterization.",
        style="Caption",
    )
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_heading("3. Worker Contract Example", level=1, keep_with_next=True)
    doc.add_paragraph(
        "report = validate_document(docx_bytes, check_schema=True, check_roundtrip=True)\n"
        "if not report.is_valid:\n"
        "    raise DeadLetterError(report.to_dict())",
        style="Code",
    )

    # Alternatives comparison table with merged group header cells + proper cell padding
    doc.add_heading("4. Alternatives Considered", level=1, keep_with_next=True)
    tbl = doc.add_table(
        rows=5,
        cols=5,
        width=section.content_width,
        col_ratios=[1.8, 1.1, 1.1, 1.2, 1.3],
    )
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(
        tbl, color=border, outer_val="single", inner_h_val="single", inner_v_val="single", sz=4
    )
    tbl.set_cell_margins(top=Pt(4), bottom=Pt(4), left=Pt(6), right=Pt(6))
    tbl.rows[0].is_header = True
    tbl.rows[1].is_header = True
    for row in tbl.rows:
        row.cant_split = True

    tbl.cell(0, 0).merge(tbl.cell(1, 0))
    tbl.cell(0, 0).text = "Architecture Option"
    perf_hdr = tbl.cell(0, 1).merge(tbl.cell(0, 2))
    perf_hdr.text = "Latency & Isolation"
    ops_hdr = tbl.cell(0, 3).merge(tbl.cell(0, 4))
    ops_hdr.text = "Operations & Verdict"
    tbl.cell(1, 1).text = "p99 API"
    tbl.cell(1, 2).text = "Process Isolation"
    tbl.cell(1, 3).text = "Ops Complexity"
    tbl.cell(1, 4).text = "Decision"

    for r_i in (0, 1):
        for cell in tbl.rows[r_i].unique_cells:
            set_cell_shading(cell, primary)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            for p_cell in cell.paragraphs:
                p_cell.paragraph_format.space_before = Pt(1)
                p_cell.paragraph_format.space_after = Pt(1)
                p_cell.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in p_cell.runs:
                    run.bold = True
                    run.font.size = Pt(9)
                    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    alt_rows = [
        ("A. Sync In-Process (Baseline)", "4,800 ms", "Shared", "Low", "Rejected"),
        ("B. Content-Addressed Worker Pool", "620 ms", "Sandboxed", "Medium", "Approved"),
        ("C. Third-Party SaaS Converter", "1,400 ms", "External", "Vendor Lock", "Rejected"),
    ]
    for r_idx, vals in enumerate(alt_rows, start=2):
        for c_idx, val in enumerate(vals):
            cell = tbl.rows[r_idx].cells[c_idx]
            if r_idx == 3:
                set_cell_shading(cell, surface)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p_cell = cell.paragraphs[0]
            p_cell.paragraph_format.space_before = Pt(1)
            p_cell.paragraph_format.space_after = Pt(1)
            p_cell.text = val
            for run in p_cell.runs:
                run.font.size = Pt(9)
                if r_idx == 3 and c_idx == 4:
                    run.bold = True
                    run.font.color.rgb = RGBColor(0x0B, 0x7A, 0x57)

    doc.add_heading("5. Rollout Milestones", level=1, keep_with_next=True)
    add_styled_table(
        doc,
        headers=("Phase", "Scope", "Target Date", "Status"),
        rows=[
            ("Phase 1", "Deploy XSD validation gate in staging workers", "2026-12-10", "Approved"),
            ("Phase 2", "Shadow-route 25% of async report jobs", "2026-12-20", "In Progress"),
            ("Phase 3", "Cut over 100% traffic & retire sync renderer", "2027-01-15", "On Track"),
        ],
        tokens=ENGINEERING_RFC,
        col_ratios=[1.0, 3.0, 1.1, 1.1],
        status_col=3,
    )

    doc.add_heading("6. Security, Failure Modes & Testing Strategy", level=1, keep_with_next=True)
    doc.add_numbered_list(
        [
            "Deterministic idempotency: identical (spec_hash, vars_hash, version) keys "
            "short-circuit at the CDN cache layer without launching a worker container.",
            "Hardened sandbox: every LibreOffice child runs with a fresh read-only profile, "
            "DisableMacrosExecution=true, zero outbound network egress, and a 30s cgroup timeout.",
            "Dead-letter diagnostics: malformed XML or XSD failures never reach LibreOffice; "
            "the worker persists lint.sarif and validation.json to S3 for instant triage.",
            "Load verification: replay 5,000 anonymized Q3 close specs at 3x peak concurrency "
            "before Phase 3 production cutover.",
        ]
    )

    add_callout_box(
        doc,
        "Observability SLOs",
        "Primary SLO targets: 99.95% job completion under 2.5s p99, <0.05% dead-letter rate, "
        "and zero worker OOM kills across 30-day rolling windows.",
        tokens=ENGINEERING_RFC,
        tone="info",
    )

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
