"""22 — Multi-Page Financial Variance Ledger (65-row split table proving repeating headers)."""

from __future__ import annotations

from _brands import PROCUREMENT_STEEL
from _common import (
    add_callout_box,
    add_footer_with_page_numbers,
    add_kpi_strip,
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


def _generate_gl_rows() -> list[tuple[str, str, str, str, str, str, str]]:
    """Build 65 deterministic departmental GL variance rows plus consolidated total."""
    departments = [
        ("ENG", "Core Platform Engineering", 4100),
        ("INF", "Cloud Infrastructure & SRE", 4200),
        ("SEC", "Information Security & GRC", 4300),
        ("PRD", "Product Management & Design", 4400),
        ("SLS", "Enterprise Field Sales", 4500),
        ("MKT", "Demand Gen & Brand Studio", 4600),
        ("CSM", "Customer Success & Support", 4700),
        ("FIN", "Finance, Tax & Legal Ops", 4800),
        ("PPL", "Global People & Workplace", 4900),
        ("OPS", "Supply Chain & Logistics", 5000),
        ("RND", "Applied AI & Typography Lab", 5100),
        ("INT", "EMEA & APAC Expansion", 5200),
        ("ADM", "Executive & Corporate Admin", 5300),
    ]
    sub_accounts = [
        ("Salaries & Payroll Taxes", 485.0, 0.985),
        ("Cloud Compute & Storage", 192.0, 1.045),
        ("Software & SaaS Licenses", 84.5, 0.962),
        ("Contractors & Advisory", 118.0, 1.088),
        ("Travel, Events & Training", 46.0, 0.915),
    ]

    rows: list[tuple[str, str, str, str, str, str, str]] = []
    tot_budget = 0.0
    tot_actual = 0.0
    for d_idx, (code, dept_name, base_acct) in enumerate(departments):
        scale = 0.65 + (d_idx % 5) * 0.22
        for s_idx, (acct_label, base_k, mult) in enumerate(sub_accounts):
            gl = f"{base_acct + s_idx * 10}-{code}"
            budget = round(base_k * scale, 1)
            # Deterministic small drift per row
            drift = 1.0 + (((d_idx * 7 + s_idx * 3) % 11) - 5) * 0.018
            actual = round(budget * mult * drift, 1)
            var = round(budget - actual, 1)
            pct = (var / budget) * 100.0
            tot_budget += budget
            tot_actual += actual
            if var >= 0:
                status = "Favorable"
                var_str = f"+${var:,.1f}K"
                pct_str = f"+{pct:.1f}%"
            elif pct > -5.0:
                status = "Watch"
                var_str = f"-${abs(var):,.1f}K"
                pct_str = f"{pct:.1f}%"
            else:
                status = "Over Budget"
                var_str = f"-${abs(var):,.1f}K"
                pct_str = f"{pct:.1f}%"

            rows.append(
                (
                    gl,
                    dept_name,
                    acct_label,
                    f"${budget:,.1f}K",
                    f"${actual:,.1f}K",
                    f"{var_str} ({pct_str})",
                    status,
                )
            )

    tot_var = tot_budget - tot_actual
    tot_pct = (tot_var / tot_budget) * 100.0
    tot_sign = "+" if tot_var >= 0 else "-"
    rows.append(
        (
            "TOTAL",
            "Consolidated FY2026 OpEx",
            "All 65 General Ledger Lines",
            f"${tot_budget:,.1f}K",
            f"${tot_actual:,.1f}K",
            f"{tot_sign}${abs(tot_var):,.1f}K ({tot_sign}{abs(tot_pct):.1f}%)",
            "Favorable" if tot_var >= 0 else "Over Budget",
        )
    )
    return rows


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "FY2026 Q4 Consolidated OpEx Variance Ledger (65 GL Accounts)"
    doc.core_properties.author = "Corporate FP&A"

    sec = doc.sections[0]
    sec.set_page_size(PageSize.LETTER).set_margins(
        top=Inches(0.75), bottom=Inches(0.75), left=Inches(0.65), right=Inches(0.65)
    )
    PROCUREMENT_STEEL.apply_to(doc)
    sec.different_first_page_header_footer = True
    sec.header.paragraphs[
        0
    ].text = "FY2026 Q4 Consolidated OpEx Variance Ledger — Multi-Page Schedule"
    sec.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_footer_with_page_numbers(
        sec,
        "Corporate FP&A — Unaudited General Ledger Variance Schedule",
        tokens=PROCUREMENT_STEEL,
    )

    doc.add_heading("FY2026 Q4 Consolidated OpEx Variance Ledger", level=0)
    doc.add_paragraph(
        "Full 65-Line Departmental General Ledger Detail — Budget vs. Actuals ($ Thousands)",
        style="Subtitle",
    )

    rows = _generate_gl_rows()
    favorable_cnt = sum(1 for r in rows[:-1] if r[6] == "Favorable")
    over_cnt = sum(1 for r in rows[:-1] if r[6] == "Over Budget")

    add_kpi_strip(
        doc,
        [
            ("Total GL Accounts", "65 Lines", "13 Cost Centers"),
            ("Total Plan OpEx", rows[-1][3], "Board Approved"),
            ("Total Actual OpEx", rows[-1][4], rows[-1][5]),
            ("Variance Mix", f"{favorable_cnt} Fav / {over_cnt} Over", "Net Under Plan"),
        ],
        tokens=PROCUREMENT_STEEL,
    )

    add_callout_box(
        doc,
        "Multi-Page Table Pagination Note",
        "The ledger below spans multiple pages with repeating table headers (<w:tblHeader/>) "
        "on every page and row split protection (<w:cantSplit/>) on all 66 rows.",
        tokens=PROCUREMENT_STEEL,
        tone="info",
    )

    doc.add_heading(
        "1. Departmental Budget-to-Actual Ledger (65 Accounts)", level=1, keep_with_next=True
    )
    add_styled_table(
        doc,
        headers=(
            "GL Code",
            "Department",
            "Expense Category",
            "Budget",
            "Actual",
            "Variance",
            "Status",
        ),
        rows=rows,
        tokens=PROCUREMENT_STEEL,
        col_ratios=[0.85, 1.55, 1.45, 0.78, 0.78, 1.15, 0.84],
        right_align_cols={3, 4, 5},
        status_col=6,
        font_size_pt=8.0,
        bold_last_row=True,
        compact=True,
    )

    doc.add_heading(
        "2. Controller Variance Commentary & Sign-Off Notes", level=1, keep_with_next=True
    )
    doc.add_numbered_list(
        [
            "Cloud Compute & Storage lines averaged +4.5% above plan due to peak Q4 visual-QA "
            "batch rendering; migrating to spot worker pools in Q1 2027 recovers $180K/quarter.",
            "Contractors & Advisory variance reflects accelerated SOC 2 Type II and ISO 27001 "
            "audit readiness spend pulled forward from Q1 2027.",
            "Travel, Events & Training finished 8.5% favorable following hybrid regional kickoffs.",
        ]
    )

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
