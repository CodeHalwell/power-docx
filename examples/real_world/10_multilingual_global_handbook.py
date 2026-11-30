"""10 — Multilingual Global Handbook (Unicode/CJK, TextFitter, 3 mixed orientations, iter)."""

from __future__ import annotations

from _brands import GLOBAL_INDIGO
from _common import (
    add_callout_box,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    save_standalone,
)

ensure_repo_on_path()

from power_docx import Document, PageSize  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.section import WD_ORIENT  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from power_docx.shared import Inches  # noqa: E402
from power_docx.text.measurement import TextFitter, truncate_text  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "Global Employee & Compliance Handbook (2027 Edition)"
    doc.core_properties.author = "Global People & Legal Compliance"

    # Section 0: Letter Portrait — Welcome & Multilingual Code of Conduct
    s0 = doc.sections[0]
    s0.set_page_size(PageSize.LETTER).set_margins(all=Inches(0.95))
    GLOBAL_INDIGO.apply_to(doc)
    s0.different_first_page_header_footer = True
    s0.header.paragraphs[0].text = "Global Handbook 2027 — Core Policies"
    s0.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    s0.footer.paragraphs[0].text = "Aurora Global Holdings — All Regions"

    doc.add_heading("Global Employee & Compliance Handbook", level=0)
    doc.add_paragraph(
        "Multilingual Policy Reference, Regional Leave Matrix, and Legal Notices (2027)",
        style="Subtitle",
    )

    add_callout_box(
        doc,
        "Global Values",
        "Integrity, psychological safety, transparent documentation, and strict protection "
        "of customer and employee privacy apply across every Aurora office worldwide.",
        tokens=GLOBAL_INDIGO,
    )

    doc.add_heading("1. Multilingual Welcome Statements", level=1, keep_with_next=True)
    multilingual_samples = [
        (
            "English (US / UK)",
            "Welcome to Aurora Global. Every team member shares stewardship of "
            "our security, ethics, and inclusive workplace commitments.",
        ),
        (
            "Français (Paris / Montréal)",
            "Bienvenue chez Aurora Global. Chaque collaborateur "
            "contribue à l'intégrité, à la confidentialité des données et au respect mutuel.",
        ),
        (
            "Deutsch (München / Zürich)",
            "Willkommen bei Aurora Global. Datenschutz, Fairness und "
            "transparente Zusammenarbeit prägen unsere tägliche Arbeit.",
        ),
        (
            "Español (Madrid / Ciudad de México)",
            "Bienvenidos a Aurora Global. Protegemos la "
            "privacidad de los clientes y promovemos un entorno laboral respetuoso.",
        ),
        (
            "日本語 (東京)",
            "Aurora Globalへようこそ。私たちは誠実さ、情報セキュリティ、そして"
            "すべての社員が尊重される職場環境を大切にしています。",
        ),
        (
            "中文 (新加坡 / 台北)",
            "欢迎加入 Aurora Global。我们共同维护数据安全、合规标准与开放包容的全球团队文化。",
        ),
        (
            "한국어 (서울)",
            "Aurora Global에 오신 것을 환영합니다. 투명한 소통과 개인정보 보호는 "
            "우리의 핵심 원칙입니다.",
        ),
    ]

    fitter = TextFitter(s0.content_width)
    for region_lbl, statement in multilingual_samples:
        wrapped = fitter.wrap_lines(statement, 10.5)
        assert wrapped is not None
        assert len(wrapped) >= 1
        badge_preview = truncate_text(statement, Inches(3.2), max_lines=1, size_pt=10.0, warn=False)
        assert len(badge_preview) > 0

        p = doc.add_paragraph(style="Body")
        r_lbl = p.add_run(f"{region_lbl}: ")
        r_lbl.bold = True
        p.add_run(statement)

    # Section 1: A4 Landscape — Wide Regional Statutory Compliance Matrix
    s1 = doc.add_landscape_section(link_headers_and_footers=False)
    s1.set_page_size(PageSize.A4, orientation=WD_ORIENT.LANDSCAPE).set_margins(all=Inches(0.8))
    s1.different_first_page_header_footer = False
    s1.header.paragraphs[
        0
    ].text = "Section 2 — Regional Statutory Leave & Privacy Matrix (Landscape)"
    s1.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    s1.footer.paragraphs[0].text = "Effective January 1, 2027 — Subject to Local Labor Law"

    doc.add_heading("2. Regional Statutory Compliance Matrix", level=1, keep_with_next=True)
    add_styled_table(
        doc,
        headers=(
            "Hub",
            "Annual PTO",
            "Parental Leave",
            "Data Regulation",
            "Workweek",
            "Local Counsel",
            "Audit Status",
        ),
        rows=[
            (
                "San Francisco / NYC",
                "Flexible (20d+)",
                "16 weeks paid",
                "CCPA / SOC 2",
                "40 hrs",
                "US Employment",
                "Approved",
            ),
            (
                "London / Dublin",
                "25 days + BH",
                "20 weeks paid",
                "UK GDPR / EU GDPR",
                "37.5 hrs",
                "EMEA Legal",
                "Approved",
            ),
            (
                "Munich / Zurich",
                "30 days",
                "20 weeks paid",
                "EU GDPR / FADP",
                "40 hrs",
                "DACH Legal",
                "Approved",
            ),
            (
                "Tokyo / Singapore",
                "20 days",
                "16 weeks paid",
                "APPI / PDPA",
                "40 hrs",
                "APAC Legal",
                "On Track",
            ),
            ("Seoul", "18 days", "16 weeks paid", "PIPA", "40 hrs", "Korea Counsel", "On Track"),
        ],
        tokens=GLOBAL_INDIGO,
        width=s1.content_width,
        col_ratios=[1.6, 1.2, 1.2, 1.5, 0.9, 1.2, 1.0],
        status_col=6,
    )

    # Section 2: Return to Letter Portrait — Legal Acknowledgment Appendix
    s2 = doc.add_portrait_section(link_headers_and_footers=False)
    s2.set_page_size(PageSize.LETTER).set_margins(all=Inches(0.95))
    s2.different_first_page_header_footer = False
    s2.header.paragraphs[0].text = "Appendix — Ethics Hotline & Acknowledgment"
    s2.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    s2.footer.paragraphs[0].text = "Aurora Global Holdings — Legal Appendix"

    doc.add_heading("3. Ethics Reporting & Policy Updates", level=1, keep_with_next=True)
    doc.add_paragraph(
        "Employees may report concerns confidentially in any supported language via our "
        "24/7 independent ethics portal. Retaliation against good-faith reporters is "
        "strictly prohibited under global policy.",
        style="Body",
    )

    # Verify document-order block traversal across all 3 sections
    blocks = list(doc.iter_inner_content())
    assert len(blocks) >= 12
    assert len(doc.sections) == 3

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
