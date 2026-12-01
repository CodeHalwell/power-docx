"""08 — Executive Offer Letter (letter recipe, Executive stationery, comp table, signatures)."""

from __future__ import annotations

from _brands import TALENT_FOREST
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

from power_docx.design import letter  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.layout import PageSize  # noqa: E402


def build() -> DocumentObject:
    doc = letter(
        sender_name="Claire Beaumont",
        sender_address=(
            "Chief People Officer, Verdant Energy Systems",
            "100 Congress Avenue, Suite 1400",
            "Austin, TX 78701",
        ),
        date="November 30, 2026",
        recipient_name="Samuel Okafor",
        recipient_address=(
            "742 Evergreen Terrace",
            "Denver, CO 80202",
        ),
        subject="Offer of Employment — Vice President of Platform Engineering",
        salutation="Dear Samuel,",
        body=[
            "We are delighted to extend this formal offer to join Verdant Energy Systems "
            "as Vice President of Platform Engineering, reporting directly to our Chief "
            "Technology Officer. Your leadership scaling distributed data infrastructure "
            "and developer tooling makes you an exceptional fit for our next stage of growth.",
            "In this role, you will lead our 65-engineer Core Platform, Observability, and "
            "Document Automation organizations across Austin, Denver, and remote North America. "
            "Your anticipated start date is January 11, 2027.",
            "Exhibit A on the following page details your total annual compensation package, "
            "equity grant vesting schedule, executive benefits, and formal acceptance terms.",
        ],
        closing="Warm regards,",
        signature_title="Chief People Officer, Verdant Energy Systems",
        tokens=TALENT_FOREST,
        page_size=PageSize.EXECUTIVE,
    )

    doc.sections[0].different_first_page_header_footer = True
    add_footer_with_page_numbers(
        doc.sections[0],
        "Verdant Energy Systems — Confidential Executive Offer",
        tokens=TALENT_FOREST,
    )

    # Page 2: Structured compensation & equity schedule cleanly fitted to Executive page width
    doc.add_page_break()
    doc.add_heading("Exhibit A: Total Compensation & Equity Schedule", level=1, keep_with_next=True)
    add_styled_table(
        doc,
        headers=("Component", "Target Value", "Schedule & Terms"),
        rows=[
            ("Base Salary", "$315,000 / yr", "Paid bi-weekly via direct deposit"),
            ("Annual Performance Bonus", "25% ($78,750)", "Tied to company OKRs; paid Q1"),
            ("Sign-On Bonus", "$40,000", "Paid on first payroll cycle (12-mo retention)"),
            (
                "Equity Grant (RSUs)",
                "48,000 units",
                "4-year vest; 25% 1-yr cliff, quarterly thereafter",
            ),
            ("Relocation & Home Office", "$15,000", "Lump-sum flexible executive stipend"),
            ("Target Year-1 Cash + Sign-On", "$448,750", "Excludes RSU grant appreciation"),
        ],
        tokens=TALENT_FOREST,
        col_ratios=[1.6, 1.3, 2.3],
        bold_last_row=True,
    )

    add_callout_box(
        doc,
        "Executive Benefits Summary",
        "Comprehensive medical/dental/vision (100% employer-paid), 401(k) with 5% immediate "
        "match, flexible PTO, and $6,000 annual executive health & learning allowance.",
        tokens=TALENT_FOREST,
        accent_key="accent",
    )

    p_ben = doc.add_paragraph("Full plan summaries are available in the ", style="Body")
    p_ben.add_hyperlink(
        "https://people.verdant-energy.example/benefits-2027",
        "2027 Executive Benefits Handbook",
        bold=True,
    )
    p_ben.add_run(". Employment is at-will and contingent upon standard background verification.")

    doc.add_heading("Acceptance", level=2, keep_with_next=True)
    doc.add_paragraph(
        "To accept this offer, please sign and return this letter no later than December 11, 2026.",
        style="Body",
    )
    add_signature_block(
        doc,
        [
            ("Verdant Energy Systems", "Claire Beaumont — Chief People Officer"),
            ("Accepted & Agreed", "Samuel Okafor — Candidate"),
        ],
        tokens=TALENT_FOREST,
    )

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
