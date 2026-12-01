"""29 — Enterprise Training Manual (6-page 3-module workshop guide, labs, quizzes, answer key)."""

from __future__ import annotations

import io

from _brands import ACADEMIC_OXFORD
from _common import (
    add_callout_box,
    add_divider,
    add_footer_with_page_numbers,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    make_architecture_diagram_png,
    make_bar_chart_png,
    save_standalone,
)

ensure_repo_on_path()

from power_docx import Document, PageSize  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from power_docx.shared import Inches  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "Workshop Manual: Mastering Page-Aware Document Automation"
    doc.core_properties.author = "Atlas Developer Academy"

    sec = doc.sections[0]
    sec.set_page_size(PageSize.LETTER).set_margins(all=Inches(0.8))
    ACADEMIC_OXFORD.apply_to(doc)
    # Slightly tighter line spacing for workshop handbook readability
    doc.styles["Body"].paragraph_format.line_spacing = 1.18  # type: ignore[union-attr]
    doc.styles["Normal"].paragraph_format.line_spacing = 1.18  # type: ignore[union-attr]

    sec.different_first_page_header_footer = True
    sec.header.paragraphs[0].text = "Atlas Developer Academy — Workshop Manual (DOC-301)"
    sec.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_footer_with_page_numbers(
        sec,
        "Course DOC-301: Page-Aware OOXML Engineering — Student Workbook",
        tokens=ACADEMIC_OXFORD,
    )

    # Cover / Syllabus Page
    doc.add_heading("Course DOC-301: Page-Aware Document Automation", level=0)
    doc.add_paragraph(
        "Hands-On Enterprise Training Manual  •  3 Modules  •  Labs, Troubleshooting & Answer Key",
        style="Subtitle",
    )
    add_divider(doc, tokens=ACADEMIC_OXFORD, thickness_pt=1.5)

    add_callout_box(
        doc,
        "Course Goal & Certification",
        "By the end of this full-day engineering workshop, participants can architect "
        "multi-section Word pipelines, enforce brand DesignTokens, run offline ECMA-376 "
        "XSD gates, and execute visual contact-sheet QA loops inside CI/CD.",
        tokens=ACADEMIC_OXFORD,
        tone="info",
    )

    doc.add_heading("Course Syllabus & Schedule", level=1, keep_with_next=True)
    add_styled_table(
        doc,
        headers=("Module", "Topic", "Duration", "Hands-On Lab Deliverable"),
        rows=[
            (
                "Module 1",
                "Page Geometry, ContentBox & Styled Tables",
                "90 min",
                "Mixed portrait/landscape report",
            ),
            (
                "Module 2",
                "DesignTokens, Themes & Declarative YAML Specs",
                "90 min",
                "Tokenized board brief via from_yaml",
            ),
            (
                "Module 3",
                "Offline XSD Validation, Linting & Visual Review",
                "90 min",
                "CI gate + rendered contact sheet",
            ),
            (
                "Capstone",
                "Self-Assessment Quiz & Certification Rubric",
                "45 min",
                "Score >= 85% + clean build",
            ),
        ],
        tokens=ACADEMIC_OXFORD,
        col_ratios=[0.95, 2.45, 0.85, 2.25],
    )

    doc.add_heading("Environment Prerequisites", level=2, keep_with_next=True)
    doc.add_numbered_list(
        [
            "Python 3.10–3.15 installed with uv or pip virtualenv access.",
            "Install optional YAML/rendering dependencies: pip install 'power-docx[yaml]'.",
            "LibreOffice 24+ and Poppler (pdftoppm) installed for Module 3 visual rendering.",
        ]
    )

    # Module 1
    doc.add_heading(
        "Module 1: Page Geometry, ContentBox & Styled Tables",
        level=1,
        keep_with_next=True,
        page_break_before=True,
    )
    doc.add_paragraph(
        "Every Word section owns an independent printable rectangle called its ContentBox: "
        "width equals page_width minus left_margin, right_margin, and gutter. Using "
        "section.content_width eliminates raw EMU arithmetic and guarantees zero table or "
        "image clipping across Portrait, Landscape, A4, Letter, and Legal transitions.",
        style="Body",
    )

    m1_diag = make_architecture_diagram_png(
        [
            ("Section Setup", "PageSize.LETTER /\nA4 + set_margins()"),
            ("ContentBox", "content_width &\ncontent_height"),
            ("Fitted Tables", "col_ratios +\nset_cell_margins()"),
            ("Pagination", "is_header=True &\ncant_split=True"),
        ],
        tokens=ACADEMIC_OXFORD,
        title="Module 1 Mental Model: Section-Aware Layout Pipeline",
        width=1100,
        height=270,
    )
    doc.add_picture(io.BytesIO(m1_diag), fit_to_width=True, max_height=Inches(1.85))
    cap1 = doc.add_paragraph(
        "Figure 1.1: From section page geometry to schema-valid fitted tables.", style="Caption"
    )
    cap1.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_heading("Lab 1.1 — Build a Column-Fitted Landscape Table", level=2, keep_with_next=True)
    doc.add_numbered_list(
        [
            "Create a new Document() and set Section 0 to PageSize.LETTER with 0.85in margins.",
            "Add a landscape section via add_landscape_section(link_headers_and_footers=False).",
            "Insert a 5-column table fitted to appendix.content_width with col_ratios=[2,1,1,1,1].",
            "Apply style_table(tbl, tokens=tokens) for borders, cell margins, and headers.",
        ]
    )
    doc.add_paragraph(
        "appendix = doc.add_landscape_section(link_headers_and_footers=False)\n"
        "tbl = doc.add_table(\n"
        "    rows=6, cols=5, width=appendix.content_width,\n"
        "    col_ratios=[2, 1, 1, 1, 1],\n"
        ")\n"
        "style_table(tbl, tokens=DesignTokens.from_preset('corporate_navy'))",
        style="Code",
    )
    add_callout_box(
        doc,
        "Common Pitfall — Inherited different_first_page_header_footer",
        "When Section 0 enables different_first_page_header_footer=True, Word's <w:sectPr> "
        "clones that flag to new sections. Set appendix.different_first_page_header_footer = False "
        "imperatively (compose.from_spec resets it automatically on unlinked sections!).",
        tokens=ACADEMIC_OXFORD,
        tone="warning",
    )

    # Module 2
    doc.add_heading(
        "Module 2: DesignTokens, Themes & Declarative YAML Specs",
        level=1,
        keep_with_next=True,
        page_break_before=True,
    )
    doc.add_paragraph(
        "DesignTokens centralize brand colors, heading/body/code typography, and vertical "
        "spacing into a single immutable token tree. Calling tokens.apply_to(doc) updates "
        "both styles.xml and word/theme/theme1.xml simultaneously so downstream editors "
        "opening the file in Word see your brand colors natively in the ribbon picker.",
        style="Body",
    )

    doc.add_heading(
        "Lab 2.1 — Compile a Safe Declarative YAML Report", level=2, keep_with_next=True
    )
    doc.add_numbered_list(
        [
            "Create a report.yaml file defining design: corporate_navy and two sections.",
            "Include a callout block, divider, clickable url run, and a styled: true table.",
            "Compile with from_yaml('report.yaml', vars={'quarter': 'Q4 2026'}, safe=True).",
            "Verify that attempting to reference '../secret.png' raises SpecError under safe=True.",
        ]
    )
    doc.add_paragraph(
        "doc = from_yaml('report.yaml', vars={'quarter': 'Q4 2026'}, safe=True)\n"
        "doc.save('q4_brief.docx')",
        style="Code",
    )

    add_callout_box(
        doc,
        "Security Note — YAML Alias & Path Confinement",
        "from_yaml(..., safe=True) rejects YAML anchor aliases (*name) prior to parsing to "
        "defend against billion-laughs expansion and confines every path to base_dir.",
        tokens=ACADEMIC_OXFORD,
        tone="danger",
    )

    doc.add_heading("Module 2 Reference — Token Hierarchy & Presets", level=2, keep_with_next=True)
    add_styled_table(
        doc,
        headers=("Built-in Preset", "Primary / Accent", "Heading & Body Fonts", "Best Fit"),
        rows=[
            ("corporate_navy", "#1B365D / #0B7A57", "Calibri / Calibri", "Board packs & finance"),
            ("modern_slate", "#1E293B / #0284C7", "Calibri / Calibri", "Engineering & SaaS"),
            ("editorial_serif", "#1F2937 / #9F1239", "Georgia / Georgia", "Academic & press"),
            ("clinical_teal", "#0F4C5C / #0D9488", "Calibri / Calibri", "Clinical & regulatory"),
        ],
        tokens=ACADEMIC_OXFORD,
        col_ratios=[1.35, 1.45, 1.5, 2.2],
        font_size_pt=8.8,
    )
    add_callout_box(
        doc,
        "Module 2 Key Takeaways",
        "Always mutate tokens via tokens.with_overrides({...}) instead of hand-editing individual "
        "paragraph styles; every table, callout, divider, and theme swatch stays synchronized.",
        tokens=ACADEMIC_OXFORD,
        tone="success",
    )

    # Module 3
    doc.add_heading(
        "Module 3: Offline XSD Validation, Linting & Visual QA",
        level=1,
        keep_with_next=True,
        page_break_before=True,
    )
    doc.add_paragraph(
        "A passing unit test is necessary but insufficient for visual publication quality. "
        "Module 3 combines three verification layers: structural lint (overflow, orphan headings, "
        "empty tables), offline ECMA-376 XSD + save->open->save round-trip verification, and "
        "rendered PNG contact sheets inspected by humans or vision-capable agents.",
        style="Body",
    )

    m3_chart = make_bar_chart_png(
        [
            ("No QA", 34.0),
            ("Unit Only", 19.5),
            ("+ Lint/Tidy", 7.2),
            ("+ XSD Gate", 2.1),
            ("+ Visual PNG", 0.3),
        ],
        tokens=ACADEMIC_OXFORD,
        title="Defects Escaping to Stakeholders per 100 Documents",
        y_unit="Defects / 100 Docs",
        value_fmt="{:.1f}",
        width=1040,
        height=370,
    )
    doc.add_picture(io.BytesIO(m3_chart), fit_to_width=True, max_height=Inches(2.25))
    cap2 = doc.add_paragraph(
        "Figure 3.1: Layered verification drives escaped visual and schema defects near zero.",
        style="Caption",
    )
    cap2.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_heading(
        "Lab 3.1 — Run the Full CLI Review & SARIF CI Gate", level=2, keep_with_next=True
    )
    doc.add_numbered_list(
        [
            "Execute power-docx lint q4_brief.docx --format sarif > lint.sarif.",
            "Execute power-docx review q4_brief.docx --out-dir ./review-bundle --dpi 140.",
            "Inspect ./review-bundle/contact-01.png and verify margins, labels, and page balance.",
            "Assert validate_document(doc).is_valid in pytest as a release-blocking merge check.",
        ]
    )
    doc.add_paragraph(
        "power-docx lint q4_brief.docx --format sarif\n"
        "power-docx review q4_brief.docx --out-dir ./review-bundle --dpi 140",
        style="Code",
    )

    # Capstone Quiz + Answer Key
    doc.add_heading(
        "Module 4: Self-Assessment Quiz & Answer Key",
        level=1,
        keep_with_next=True,
        page_break_before=True,
    )
    add_styled_table(
        doc,
        headers=("Q#", "Assessment Question", "Module"),
        rows=[
            (
                "Q1",
                "Which property returns a section's printable width minus margins and gutter?",
                "Module 1",
            ),
            (
                "Q2",
                "Which two row flags prevent awkward table splits and missing headers?",
                "Module 1",
            ),
            (
                "Q3",
                "What happens when from_yaml(..., safe=True) encounters a YAML alias (*ref)?",
                "Module 2",
            ),
            (
                "Q4",
                "Which method restarts numbered list items cleanly at 1. across multiple lists?",
                "Module 2",
            ),
            (
                "Q5",
                "What two checks does validate_document(doc) execute in addition to linting?",
                "Module 3",
            ),
        ],
        tokens=ACADEMIC_OXFORD,
        col_ratios=[0.55, 4.9, 1.05],
        font_size_pt=9.0,
    )

    doc.add_heading(
        "Appendix: Instructor Answer Key & Certification Rubric", level=2, keep_with_next=True
    )
    add_styled_table(
        doc,
        headers=("Q#", "Canonical Answer", "Points"),
        rows=[
            ("Q1", "section.content_width (from section.content_box.width)", "20"),
            (
                "Q2",
                "row.is_header = True (<w:tblHeader/>) and row.cant_split = True (<w:cantSplit/>)",
                "20",
            ),
            (
                "Q3",
                "Raises SpecError before parsing to prevent exponential alias-expansion attacks",
                "20",
            ),
            ("Q4", "doc.add_numbered_list(..., restart=True) or doc.new_list_numbering()", "20"),
            (
                "Q5",
                "Offline ECMA-376 WML/DML/OPC XSD validation + save->open->save round-trip check",
                "20",
            ),
            ("Pass", "Minimum Certification Score: 85 / 100 + Zero-Defect Capstone Bundle", "100"),
        ],
        tokens=ACADEMIC_OXFORD,
        col_ratios=[0.6, 5.1, 0.8],
        right_align_cols={2},
        font_size_pt=8.8,
        bold_last_row=True,
    )

    add_callout_box(
        doc,
        "Congratulations!",
        "Submit your completed Capstone review folder to academy@atlas-docengine.example to "
        "receive your Verified OOXML Architect badge.",
        tokens=ACADEMIC_OXFORD,
        tone="success",
    )

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
