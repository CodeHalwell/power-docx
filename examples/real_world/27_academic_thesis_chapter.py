"""27 — Academic Thesis Chapter (A4 chapter, 1.45 spacing, indents, figures, bibliography)."""

from __future__ import annotations

import io

from _brands import ACADEMIC_OXFORD
from _common import (
    add_divider,
    add_footer_with_page_numbers,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    make_architecture_diagram_png,
    make_dual_line_chart_png,
    pick_rgb,
    save_standalone,
)

ensure_repo_on_path()

from power_docx import Document, PageSize  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from power_docx.shared import Inches, Pt, RGBColor  # noqa: E402


def _add_academic_para(doc: DocumentObject, text: str, *, indent: bool = True) -> None:
    p = doc.add_paragraph(text, style="Body")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if indent:
        p.paragraph_format.first_line_indent = Inches(0.32)


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "Chapter 4: Deterministic Constraint Solvers for Flow-Layout OOXML"
    doc.core_properties.author = "Dr. Samuel K. Osei — Doctoral Dissertation"
    doc.settings.odd_and_even_pages_header_footer = True

    sec = doc.sections[0]
    sec.set_page_size(PageSize.A4).set_margins(
        top=Inches(1.0), bottom=Inches(1.0), left=Inches(1.1), right=Inches(0.95)
    )
    sec.gutter = Inches(0.2)
    ACADEMIC_OXFORD.apply_to(doc)

    sec.different_first_page_header_footer = True
    sec.header.paragraphs[0].text = "Chapter 4 — Deterministic Flow-Layout Verification"
    sec.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    sec.even_page_header.paragraphs[0].text = "S. K. Osei (2026) — Doctoral Thesis"
    add_footer_with_page_numbers(
        sec,
        "University of Oxford — Department of Computer Science",
        tokens=ACADEMIC_OXFORD,
        even_page=True,
    )

    accent = pick_rgb(ACADEMIC_OXFORD, "accent", fallback=RGBColor(0x9F, 0x12, 0x39))
    p_ch = doc.add_paragraph()
    p_ch.paragraph_format.space_after = Pt(2)
    rc = p_ch.add_run("CHAPTER 4")
    rc.bold = True
    rc.font.size = Pt(11)
    rc.font.color.rgb = accent

    doc.add_heading(
        "Deterministic Constraint Verification for Flow-Layout WordprocessingML", level=0
    )
    add_divider(
        doc, tokens=ACADEMIC_OXFORD, thickness_pt=1.25, space_before=Pt(2), space_after=Pt(8)
    )

    doc.add_paragraph(
        '"Typography exists to honor content. Yet in automated enterprise publishing, '
        "structural schema integrity is the prerequisite without which typography cannot "
        'even reach the reader." — Adapted from Bringhurst (2004)',
        style="Quote",
    )

    doc.add_heading("4.1 Motivation and Problem Formulation", level=1, keep_with_next=True)
    _add_academic_para(
        doc,
        "Unlike page-description languages such as PostScript or PDF, where every glyph "
        "coordinate is materialized at authoring time, ISO/IEC 29500 WordprocessingML "
        "encodes a semantic flow tree whose final pagination depends on downstream layout "
        "engines (Microsoft Word, LibreOffice Writer, or Google Docs). Consequently, "
        "programmatic generators frequently introduce silent geometric defects: tables whose "
        "explicit column widths exceed the owning section's printable ContentBox, headings "
        "orphaned at the foot of a page, and out-of-order XML child sequences that violate "
        "ECMA-376 complex types.",
        indent=False,
    )
    _add_academic_para(
        doc,
        "In this chapter we formalize a three-stage verification pipeline—comprising "
        "(i) section-scoped geometric invariants, (ii) metric-aware line and page budget "
        "estimation using TrueType advance tables, and (iii) offline XSD and round-trip "
        "equivalence gates—and evaluate its defect-detection recall on a corpus of 300 "
        "heterogeneous corporate, legal, clinical, and multilingual documents.",
    )

    arch = make_architecture_diagram_png(
        [
            ("AST & Tokens", "Semantic tree +\nDesignTokens"),
            ("Metric Estimator", "TrueType glyph\nline budgets"),
            ("Static Linter", "Overflow & orphan\nrule engine"),
            ("ECMA-376 XSD", "30 offline WML /\nDML / OPC XSDs"),
        ],
        tokens=ACADEMIC_OXFORD,
        title="Figure 4.1: Layered Pre-Save Verification Architecture",
        width=1100,
        height=280,
    )
    doc.add_picture(io.BytesIO(arch), fit_to_width=True, max_height=Inches(1.95))
    cap1 = doc.add_paragraph(
        "Figure 4.1: Three-stage static verification pipeline run prior to headless rendering.",
        style="Caption",
    )
    cap1.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_heading("4.2 Formal Geometry Model and Algorithm", level=1, keep_with_next=True)
    _add_academic_para(
        doc,
        "Let S = {s_0, s_1, ..., s_{k-1}} denote the ordered sections of a WordprocessingML "
        "package. Each section s_i defines a printable ContentBox width W(s_i) = page_width "
        "- left_margin - right_margin - gutter, expressed in English Metric Units (1 inch = "
        "914,400 EMU). Any block-level table T attached to s_i is geometrically sound if and "
        "only if the sum of its resolved grid column widths satisfies sum(w_j) <= W(s_i) + "
        "epsilon, where epsilon = 12,700 EMU (1 pt) accounts for integer twip rounding.",
        indent=False,
    )
    _add_academic_para(
        doc,
        "Algorithm 1 summarizes the deterministic column-fit and pagination enforcement pass "
        "executed before serialization. Importantly, the pass is idempotent: re-running it "
        "on an already-valid package yields zero XML tree mutations.",
    )

    doc.add_paragraph(
        "Algorithm 1: Deterministic Table Fit & Schema-Safe Margin Insertion\n"
        "Input:  Section s, Table T with column ratios R = [r_1, ..., r_m]\n"
        "Output: Schema-valid CT_Tbl with sum(gridCol) == ContentBox(s).width\n"
        "1: W_avail <- s.page_width - s.left_margin - s.right_margin - s.gutter\n"
        "2: for j in 1..m do w_j <- floor(W_avail * r_j / sum(R))\n"
        "3: w_m <- W_avail - sum(w_1..w_{m-1})   // absorb integer rounding remainder\n"
        "4: emit <w:tblLayout w:type='fixed'/> and <w:tblCellMar> before <w:tblLook>\n"
        "5: mark header rows <w:tblHeader/> and body rows <w:cantSplit/>",
        style="Code",
    )

    doc.add_heading("4.3 Empirical Corpus Evaluation", level=1, keep_with_next=True)
    _add_academic_para(
        doc,
        "We evaluated the verification harness across five document archetypes (60 documents "
        "per archetype, N = 300 total) ranging from dense single-page executive summaries to "
        "multi-section 12-page financial ledgers with mixed Portrait, Landscape, A4, Legal, "
        "and Tabloid geometry. Table 4.1 compares pre-gate baseline defects against post-gate "
        "outcomes confirmed by headless LibreOffice 24.2 rasterization.",
        indent=False,
    )

    p_t1 = doc.add_paragraph(
        "Table 4.1: Defect incidence across 300 benchmark documents (pre vs. post gate).",
        style="Caption",
    )
    p_t1.paragraph_format.keep_with_next = True
    add_styled_table(
        doc,
        headers=(
            "Document Archetype",
            "N",
            "Baseline Overflow",
            "Baseline XSD Err",
            "Post-Gate Defect",
            "Mean Build (ms)",
        ),
        rows=[
            ("Executive Briefs & Memos", "60", "18.3%", "6.7%", "0.0%", "42 ms"),
            ("Financial Ledgers (>40 rows)", "60", "41.7%", "15.0%", "0.0%", "118 ms"),
            ("Mixed-Orientation Reports", "60", "53.3%", "21.7%", "0.0%", "96 ms"),
            ("Legal Contracts (US Legal)", "60", "15.0%", "11.7%", "0.0%", "84 ms"),
            ("Multilingual CJK Handbooks", "60", "26.7%", "8.3%", "0.0%", "73 ms"),
            ("Corpus Total / Mean", "300", "31.0%", "12.7%", "0.0%", "82.6 ms"),
        ],
        tokens=ACADEMIC_OXFORD,
        col_ratios=[2.0, 0.45, 1.05, 1.05, 1.0, 0.95],
        right_align_cols={1, 2, 3, 4, 5},
        font_size_pt=8.5,
        bold_last_row=True,
    )

    perf_chart = make_dual_line_chart_png(
        series_a=[42.0, 74.0, 118.0, 185.0, 290.0, 440.0],
        series_b=[14.0, 19.0, 26.0, 38.0, 54.0, 78.0],
        tokens=ACADEMIC_OXFORD,
        x_labels=["2 pgs", "5 pgs", "10 pgs", "20 pgs", "40 pgs", "60 pgs"],
        label_a="OOXML Build + XSD (ms)",
        label_b="Lint + Estimate (ms)",
        title="Figure 4.2: Verification Latency Scaling by Document Length",
        y_unit="Wall-Clock Latency (ms)",
    )
    doc.add_picture(io.BytesIO(perf_chart), fit_to_width=True, max_height=Inches(2.35))
    cap2 = doc.add_paragraph(
        "Figure 4.2: Sub-linear overhead of offline XSD validation and linting up to 60 pages.",
        style="Caption",
    )
    cap2.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_heading("4.4 Threats to Validity and Discussion", level=1, keep_with_next=True)
    _add_academic_para(
        doc,
        "A principal threat to external validity is metric divergence between installed open "
        "TrueType surrogates (such as Carlito for Calibri or Caladea for Cambria) and "
        "proprietary ClearType hinting inside desktop Microsoft Word on Windows. While "
        "horizontal advance tables match within 0.4% across ASCII and Latin-1 glyphs, "
        "complex East Asian line-justification rules can shift page breaks by ±1–2 lines on "
        "multi-page CJK documents. For this reason, all pre-save estimates explicitly expose "
        "estimated=True and pair with rendered image inspection for publication sign-off.",
        indent=False,
    )
    _add_academic_para(
        doc,
        "Table 4.2 summarizes the observed page-count estimation accuracy between our pure-Python "
        "Pillow metric estimator and headless LibreOffice Writer PDF output across the corpus.",
    )

    p_t2 = doc.add_paragraph(
        "Table 4.2: Pre-save page-count estimator accuracy vs. rendered PDF pages.", style="Caption"
    )
    p_t2.paragraph_format.keep_with_next = True
    add_styled_table(
        doc,
        headers=("Font Availability Regime", "Exact Match", "Within ±1 Page", "Mean Abs. Error"),
        rows=[
            ("Exact TTF Installed (Carlito / DejaVu)", "78.4%", "97.2%", "0.24 pages"),
            ("Metric-Compatible Surrogate", "71.0%", "94.6%", "0.35 pages"),
            ("Average-Width Fallback (Headless Minimal)", "54.2%", "86.0%", "0.62 pages"),
        ],
        tokens=ACADEMIC_OXFORD,
        col_ratios=[2.6, 1.1, 1.2, 1.2],
        right_align_cols={1, 2, 3},
        font_size_pt=8.5,
    )

    doc.add_heading("4.5 Conclusions and Future Work", level=1, keep_with_next=True)
    _add_academic_para(
        doc,
        "Our empirical findings demonstrate that pairing section-aware ContentBox invariants "
        "with offline ECMA-376 XSD validation eliminates 100% of structural and column-overflow "
        "defects across a 300-document multi-orientation corpus at a mean overhead of 82.6 ms "
        "per document. Crucially, integrating visual contact-sheet inspection closes the final "
        "gap that pure XML assertions cannot observe—namely inherited footer tab stops, blank "
        "page-break spills, and sparse trailing pages.",
        indent=False,
    )
    _add_academic_para(
        doc,
        "Future research will extend the constraint solver to bidirectional Arabic/Hebrew "
        "(w:bidi) table grids, native OpenType variable-font kerning tables, and incremental "
        "diff-based visual regression scoring directly inside continuous integration pipelines.",
    )

    doc.add_heading("References", level=1, keep_with_next=True)
    bib = [
        (
            "Bringhurst, R. (2004). The Elements of Typographic Style (3rd ed.). "
            "Hartley & Marks Publishers. ",
            "https://en.wikipedia.org/wiki/The_Elements_of_Typographic_Style",
            "Reference Entry",
        ),
        (
            "ECMA International. (2016). Standard ECMA-376: Office Open XML File Formats "
            "(5th ed., Parts 1–4). Geneva: ECMA International. ",
            "https://ecma-international.org/publications-and-standards/standards/ecma-376/",
            "ecma-376",
        ),
        (
            "ISO/IEC 29500-1:2016. Information technology — Document description and processing "
            "languages — Office Open XML — Part 1: Fundamentals and Markup Reference. ",
            "https://www.iso.org/standard/71691.html",
            "doi:10.ISO/29500-1",
        ),
        (
            "Knuth, D. E., & Plass, M. F. (1981). Breaking paragraphs into lines. "
            "Software: Practice and Experience, 11(11), 1119–1184. ",
            "https://doi.org/10.1002/spe.4380111102",
            "doi:10.1002/spe.4380111102",
        ),
        (
            "Lamport, L. (1994). LaTeX: A Document Preparation System (2nd ed.). "
            "Addison-Wesley Professional. ",
            "https://www.latex-project.org/",
            "latex-project.org",
        ),
        (
            "Unicode Consortium. (2025). Unicode Standard Annex #14: Line Breaking Algorithm. ",
            "https://www.unicode.org/reports/tr14/",
            "unicode.org/reports/tr14",
        ),
    ]
    for citation, url, lbl in bib:
        pb = doc.add_paragraph(citation, style="Body")
        pb.add_hyperlink(url, lbl)
        pb.paragraph_format.left_indent = Inches(0.4)
        pb.paragraph_format.first_line_indent = Inches(-0.4)
        pb.paragraph_format.line_spacing = 1.25

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
