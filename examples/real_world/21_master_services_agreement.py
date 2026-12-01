"""21 — Master Services Agreement (PageSize.LEGAL contract, Articles 1-8, redline comments)."""

from __future__ import annotations

from _brands import LEGAL_EMERALD
from _common import (
    add_callout_box,
    add_divider,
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
    doc.core_properties.title = "Enterprise Master Services Agreement (MSA-2026-8801)"
    doc.core_properties.author = "Corporate Legal Counsel"
    doc.settings.odd_and_even_pages_header_footer = True

    # US Legal (8.5in x 14in) with formal odd/even headers and Page X of Y footers
    sec = doc.sections[0]
    sec.set_page_size(PageSize.LEGAL).set_margins(
        top=Inches(0.95), bottom=Inches(0.95), left=Inches(0.95), right=Inches(0.95)
    )
    LEGAL_EMERALD.apply_to(doc)

    sec.different_first_page_header_footer = True
    sec.header.paragraphs[0].text = "MSA-2026-8801 — Enterprise Master Services Agreement"
    sec.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    sec.even_page_header.paragraphs[0].text = "Helios Cloud Systems Inc. × Meridian Capital Group"
    add_footer_with_page_numbers(
        sec,
        "CONFIDENTIAL LEGAL AGREEMENT — MSA-2026-8801 (US LEGAL)",
        tokens=LEGAL_EMERALD,
        even_page=True,
    )

    doc.add_heading("ENTERPRISE MASTER SERVICES AGREEMENT", level=0)
    doc.add_paragraph(
        "Agreement No. MSA-2026-8801  |  Effective: December 1, 2026  |  Law: New York",
        style="Subtitle",
    )
    add_divider(doc, tokens=LEGAL_EMERALD, thickness_pt=1.25)

    p_recital = doc.add_paragraph(
        'This Enterprise Master Services Agreement ("Agreement") is entered into as of '
        'December 1, 2026 ("Effective Date") by and between Helios Cloud Systems, Inc., '
        "a Delaware corporation with offices at 450 Lexington Avenue, New York, NY 10017 "
        '("Provider"), and Meridian Capital Group LLC, a Delaware limited liability company '
        'with offices at 200 West Street, New York, NY 10282 ("Customer").',
        style="Body",
    )
    p_recital.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # Article 1: Definitions
    doc.add_heading("ARTICLE 1 — DEFINITIONS", level=1, keep_with_next=True)
    doc.add_paragraph(
        "Capitalized terms used throughout this Agreement and any attached Statements of Work "
        "(SOWs) or Order Forms have the meanings assigned in the table below:",
        style="Body",
    )
    add_styled_table(
        doc,
        headers=("Defined Term", "Contractual Meaning"),
        rows=[
            (
                "Affiliate",
                "Any entity controlling, controlled by, or under common control "
                "(>50% voting equity).",
            ),
            (
                "Authorized User",
                "Employees, officers, and vetted contractors provisioned by Customer under SSO.",
            ),
            (
                "Confidential Information",
                "Non-public technical, financial, security, and customer data disclosed "
                "under this Agreement.",
            ),
            (
                "Customer Data",
                "All electronic specifications, Word documents, assets, and telemetry "
                "uploaded by Customer.",
            ),
            (
                "Deliverables",
                "Custom templates, DesignTokens, and integration artifacts identified in "
                "an executed SOW.",
            ),
            (
                "Documentation",
                "Published technical guides, API references, and security whitepapers "
                "maintained by Provider.",
            ),
            (
                "Service Level (SLA)",
                "The monthly availability and response-time commitments detailed in Exhibit B.",
            ),
        ],
        tokens=LEGAL_EMERALD,
        col_ratios=[1.65, 4.95],
        font_size_pt=9.0,
    )

    # Article 2: Scope & Order Precedence
    doc.add_heading("ARTICLE 2 — SERVICES, ORDERS & PRECEDENCE", level=1, keep_with_next=True)
    doc.add_numbered_list(
        [
            "Subscription Access: Provider grants Customer and its Affiliates a non-exclusive, "
            "non-transferable right during each Subscription Term to access and operate the "
            "Hosted Document Platform solely for Customer's internal business operations.",
            "Professional Services: Advisory, template modernization, and custom schema mapping "
            "shall be governed by mutually executed Statements of Work referencing this Agreement.",
            "Order of Precedence: In the event of conflict, precedence flows from: (a) the Data "
            "Processing Addendum (DPA), (b) an executed Order Form or SOW solely for commercial "
            "pricing and scope, and (c) the main body of this Agreement.",
        ]
    )

    # Article 3: Fees, Billing & Taxes (with Legal redline comment #1)
    doc.add_heading("ARTICLE 3 — FEES, INVOICING & TAXES", level=1, keep_with_next=True)
    p_fees = doc.add_paragraph(
        "3.1 Payment Terms. Undisputed invoices are due within ", style="Body"
    )
    r_net = p_fees.add_run("forty-five (45) calendar days")
    r_net.bold = True
    p_fees.add_run(
        " of receipt via ACH or wire transfer in US Dollars. Customer may withhold disputed "
        "amounts in good faith provided Customer delivers written notice specifying the basis "
        "of the dispute within fifteen (15) days of invoice receipt."
    )
    doc.add_comment(
        r_net,
        text="Customer Procurement requested Net 45 (up from standard Net 30); approved by CFO.",
        author="Outside Counsel",
        initials="OC",
    )
    doc.add_paragraph(
        "3.2 Taxes & Price Caps. Fees exclude applicable sales, VAT, or withholding taxes. "
        "Annual renewal uplifts on identical seat volumes shall not exceed the lesser of "
        "four percent (4.0%) or US CPI-U over the immediately preceding twelve-month period.",
        style="Body",
    )

    # Article 4: Intellectual Property
    doc.add_heading("ARTICLE 4 — INTELLECTUAL PROPERTY RIGHTS", level=1, keep_with_next=True)
    doc.add_paragraph(
        "4.1 Customer Ownership. As between the parties, Customer retains all right, title, "
        "and interest in and to Customer Data, compiled Word deliverables, and proprietary "
        "brand guidelines. Provider shall never train generative AI models on Customer Data.",
        style="Body",
    )
    doc.add_paragraph(
        "4.2 Provider Platform & Pre-Existing IP. Provider retains exclusive ownership of the "
        "underlying compilation engine, offline XSD validators, and general-purpose libraries. "
        "Upon full payment of applicable SOW fees, Provider grants Customer a perpetual, "
        "worldwide, royalty-free license to use, modify, and redistribute all SOW Deliverables.",
        style="Body",
    )

    # Article 5: Confidentiality & Data Security
    doc.add_heading(
        "ARTICLE 5 — CONFIDENTIALITY & INFORMATION SECURITY", level=1, keep_with_next=True
    )
    doc.add_paragraph(
        "5.1 Standard of Care. Each Receiving Party shall protect Confidential Information "
        "using at least the same degree of care it uses to protect its own sensitive assets, "
        "and never less than reasonable care, for a survival period of five (5) years following "
        "termination (and indefinitely for trade secrets).",
        style="Body",
    )
    p_sec = doc.add_paragraph(
        "5.2 Technical Safeguards & Breach Notification. Provider shall maintain SOC 2 Type II "
        "and ISO/IEC 27001 certification, enforce AES-256 encryption at rest and TLS 1.3 in "
        "transit, and notify Customer's Security Operations Center within ",
        style="Body",
    )
    r_breach = p_sec.add_run("twenty-four (24) hours")
    r_breach.bold = True
    p_sec.add_run(" of confirming any Security Incident impacting Customer Data.")
    doc.add_comment(
        r_breach,
        text="Aligned with Customer's NYDFS 23 NYCRR Part 500 72-hour regulatory reporting window.",
        author="CISO Office",
        initials="CS",
    )

    # Article 6: Service Levels & Support Credits
    doc.add_heading(
        "ARTICLE 6 — SERVICE LEVELS & REMEDIES (EXHIBIT B SUMMARY)", level=1, keep_with_next=True
    )
    add_styled_table(
        doc,
        headers=(
            "Severity Level",
            "Incident Definition",
            "Initial Response",
            "Target Resolution",
            "Monthly Uptime Credit",
        ),
        rows=[
            (
                "Sev-1 (Critical)",
                "Production API unavailable or schema engine offline",
                "15 minutes",
                "4 hours",
                "< 99.95%: 10% credit",
            ),
            (
                "Sev-2 (High)",
                "Degraded p99 latency > 5s or render queue stalled",
                "1 hour",
                "8 hours",
                "< 99.50%: 25% credit",
            ),
            (
                "Sev-3 (Normal)",
                "Non-blocking layout edge case with workaround",
                "4 bus. hours",
                "3 bus. days",
                "< 99.00%: 50% credit",
            ),
            (
                "Sev-4 (Low)",
                "Documentation query or enhancement request",
                "1 bus. day",
                "Next release",
                "Chronic SLA: Termination right",
            ),
        ],
        tokens=LEGAL_EMERALD,
        col_ratios=[1.15, 2.25, 0.95, 1.0, 1.25],
        font_size_pt=8.5,
    )

    # Article 7: Indemnification & Liability Cap (with Legal redline comment #3)
    doc.add_heading(
        "ARTICLE 7 — INDEMNIFICATION & LIMITATION OF LIABILITY", level=1, keep_with_next=True
    )
    doc.add_paragraph(
        "7.1 Mutual Indemnification. Provider shall defend and indemnify Customer against "
        "third-party claims alleging that the unmodified Platform infringes any valid patent, "
        "copyright, or trade secret. Customer shall indemnify Provider against claims arising "
        "from unlawful content supplied within Customer Data.",
        style="Body",
    )
    p_cap = doc.add_paragraph(
        "7.2 Liability Cap & Super-Cap. Except for Excluded Claims, each party's aggregate "
        "liability under this Agreement shall not exceed ",
        style="Body",
    )
    r_cap = p_cap.add_run(
        "two times (2x) the Fees paid or payable in the preceding twelve (12) months"
    )
    r_cap.bold = True
    p_cap.add_run(
        ". For Data Breach and Confidentiality breaches, a heightened super-cap of three times "
        "(3x) trailing twelve-month Fees (minimum $2,500,000) shall apply."
    )
    doc.add_comment(
        r_cap,
        text="Confirm 3x super-cap aligns with our Cyber E&O excess policy ($10M limit).",
        author="General Counsel",
        initials="GC",
    )

    # Article 8: Term, Termination & Governing Law
    doc.add_heading("ARTICLE 8 — TERM, TERMINATION & MISCELLANEOUS", level=1, keep_with_next=True)
    doc.add_numbered_list(
        [
            "Initial Term: Three (3) years from the Effective Date, renewing for successive "
            "one-year periods unless either party gives sixty (60) days' non-renewal notice.",
            "Termination for Cause: Either party may terminate upon thirty (30) days' written "
            "notice of an uncured material breach, with pro-rata refund of prepaid unused fees.",
            "Transition Assistance: Upon expiration or termination, Provider will export all "
            "Customer templates, YAML specs, and audit logs in open formats within 30 days.",
            "Governing Law & Venue: Governed exclusively by the laws of the State of New York "
            "without regard to conflict-of-laws principles; exclusive venue in Manhattan courts.",
        ]
    )

    doc.add_heading(
        "EXHIBIT A — ORDER FORM & SUBSCRIPTION FEE SCHEDULE", level=1, keep_with_next=True
    )
    doc.add_paragraph(
        "This Order Form is incorporated into and governed by MSA-2026-8801. All subscription "
        "fees are billed annually in advance on each anniversary of the Effective Date:",
        style="Body",
    )
    add_styled_table(
        doc,
        headers=(
            "SKU",
            "Platform Module / Service",
            "Entitlement",
            "Annual Fee (USD)",
        ),
        rows=[
            (
                "HCS-ENT-CORE",
                "Atlas Dedicated OOXML Engine (US-East + EU)",
                "Up to 250 req/s",
                "$144,000",
            ),
            (
                "HCS-XSD-GATE",
                "Offline ECMA-376 Schema & Audit Compliance Pack",
                "Unlimited validations",
                "$36,000",
            ),
            (
                "HCS-RND-FARM",
                "Dedicated Headless PDF/PNG Visual Review Cluster",
                "128 concurrent workers",
                "$48,000",
            ),
            (
                "HCS-SUP-24X7",
                "Enterprise 24×7 Named TAM & 15-min Sev-1 SLA",
                "Included (Exhibit B)",
                "$24,000",
            ),
            (
                "TOTAL",
                "Year 1 Committed Annual Subscription (Net 45)",
                "3-Year Locked Cap (<=4%)",
                "$252,000",
            ),
        ],
        tokens=LEGAL_EMERALD,
        col_ratios=[1.2, 2.75, 1.45, 1.2],
        right_align_cols={3},
        font_size_pt=8.5,
        bold_last_row=True,
    )

    add_callout_box(
        doc,
        "Counterparts & Electronic Execution",
        "This Agreement may be executed in counterparts and via qualified electronic signature "
        "(eIDAS / ESIGN), each of which constitutes an original binding legal instrument.",
        tokens=LEGAL_EMERALD,
    )

    doc.add_heading("IN WITNESS WHEREOF", level=2, keep_with_next=True)
    doc.add_paragraph(
        "The parties have caused this Master Services Agreement to be executed by their duly "
        "authorized corporate officers as of the Effective Date written above.",
        style="Body",
    )
    add_signature_block(
        doc,
        [
            ("HELIOS CLOUD SYSTEMS, INC.", "Authorized Signatory — General Counsel & SVP"),
            ("MERIDIAN CAPITAL GROUP LLC", "Authorized Signatory — Managing Director & COO"),
        ],
        tokens=LEGAL_EMERALD,
    )

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
