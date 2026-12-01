"""30 — Full Capability Compendium (7-page definitive showcase hitting every power-docx feature)."""

from __future__ import annotations

import io

from _brands import BOARD_NAVY
from _common import (
    add_callout_box,
    add_divider,
    add_footer_with_page_numbers,
    add_kpi_strip,
    add_signature_block,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    make_architecture_diagram_png,
    make_bar_chart_png,
    make_dual_line_chart_png,
    make_horizontal_bar_chart_png,
    make_product_card_png,
    make_risk_heatmap_png,
    pick_rgb,
    save_standalone,
)

ensure_repo_on_path()

from power_docx import Document, PageSize, audit, validate_document  # noqa: E402
from power_docx.design.style import (  # noqa: E402
    set_cell_shading,
    set_table_borders,
    style_table,
)
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.dml import MSO_THEME_COLOR  # noqa: E402
from power_docx.enum.section import WD_ORIENT  # noqa: E402
from power_docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT  # noqa: E402
from power_docx.shared import Inches, Pt, RGBColor  # noqa: E402
from power_docx.text.measurement import TextFitter  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "power-docx Full Capability Compendium (Edition 2.x)"
    doc.core_properties.author = "power-docx Engineering Team"
    doc.core_properties.subject = "Comprehensive Feature & Visual Quality Verification Book"
    doc.settings.odd_and_even_pages_header_footer = True

    # ------------------------------------------------------------------
    # Section 0: Letter Portrait — Cover, Typography, Callouts, Lists
    # ------------------------------------------------------------------
    s0 = doc.sections[0]
    s0.set_page_size(PageSize.LETTER).set_margins(all=Inches(0.8))
    BOARD_NAVY.apply_to(doc)

    assert doc.theme is not None
    assert doc.theme.colors[MSO_THEME_COLOR.ACCENT_1] == BOARD_NAVY.palette["primary"]

    primary = pick_rgb(BOARD_NAVY, "primary", fallback=RGBColor(0x1B, 0x36, 0x5D))
    accent = pick_rgb(BOARD_NAVY, "accent", fallback=RGBColor(0x0B, 0x7A, 0x57))
    border = pick_rgb(BOARD_NAVY, "border", fallback=RGBColor(0xCB, 0xD5, 0xE1))

    s0.different_first_page_header_footer = True
    # Running header table on odd & even pages of Section 0
    for is_even, hdr in ((False, s0.header), (True, s0.even_page_header)):
        hdr.paragraphs[0].text = ""
        ht = hdr.add_table(rows=1, cols=2, width=s0.content_width)
        ht.fit_to_width(s0.content_width, ratios=[1.5, 1.5])
        set_table_borders(ht, color=border, outer_val="none", bottom_val="single", sz=4)
        ht.set_cell_margins(top=Pt(1), bottom=Pt(3), left=Pt(0), right=Pt(0))
        ht.cell(0, 0).text = (
            "power-docx Full Capability Compendium"
            if not is_even
            else "ISO/IEC 29500 Verified Reference"
        )
        ht.cell(0, 1).text = "Section 1: Core Typography & Components"
        ht.cell(0, 1).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
        for c in ht.rows[0].cells:
            c.paragraphs[0].paragraph_format.space_before = Pt(0)
            c.paragraphs[0].paragraph_format.space_after = Pt(0)
            for r in c.paragraphs[0].runs:
                r.font.size = Pt(8.5)
                r.font.color.rgb = primary

    add_footer_with_page_numbers(
        s0,
        "power-docx Compendium — Letter Portrait (Section 1 of 5)",
        tokens=BOARD_NAVY,
        even_page=True,
    )

    # Masthead cover header
    doc.add_heading("power-docx: Full Capability Compendium", level=0)
    doc.add_paragraph(
        "End-to-End Verification Across 5 Page Geometries, 6 Chart Types, Multi-Page Tables, "
        "Hyperlinks, Restarted Lists, CJK Typography, Comments & Offline ECMA-376 XSD Gates",
        style="Subtitle",
    )
    add_divider(doc, tokens=BOARD_NAVY, thickness_pt=1.5, space_before=Pt(2), space_after=Pt(8))

    add_kpi_strip(
        doc,
        [
            ("Sections / Formats", "5 Mixed", "Letter/A4/Legal/Tabloid"),
            ("Bundled XSDs", "30 Schemas", "WML + DML + OPC"),
            ("Visual Artifacts", "6 Graphics", "Charts + Cell Cards"),
            ("Quality Gates", "100% Pass", "0 XSD / 0 RT / 0 Lint"),
        ],
        tokens=BOARD_NAVY,
    )

    doc.add_heading(
        "1. Semantic Callout Tones, Inline Code & Hyperlinks", level=1, keep_with_next=True
    )
    p_mix = doc.add_paragraph("Every component in this compendium is built with ", style="Body")
    r_pkg = p_mix.add_run("import power_docx")
    r_pkg.style = "Code Char"
    p_mix.add_run(" using zero raw EMU integers. Explore the repository at ")
    p_mix.add_hyperlink(
        "https://github.com/CodeHalwell/power-docx", "github.com/CodeHalwell/power-docx", bold=True
    )
    p_mix.add_run(" or jump directly to the ")
    p_mix.add_hyperlink("#closing_signoff", "Closing Verification Sign-Off", color=accent)
    p_mix.add_run(" bookmark.")
    doc.add_comment(
        r_pkg,
        text="Single-run comment verified against word/comments.xml XSD schema.",
        author="QA Lead",
        initials="QA",
    )

    for tone, title, text in (
        (
            "info",
            "Info Callout",
            "Used for architecture context, methodology notes, and onboarding guidance.",
        ),
        (
            "success",
            "Success Callout",
            "Highlights verified gates, approved decisions, and target achievements.",
        ),
        (
            "warning",
            "Warning Callout",
            "Flags migration caveats, maintenance windows, and operational guardrails.",
        ),
        (
            "danger",
            "Danger Callout",
            "Marks irreversible actions, security advisories, and split-brain hazards.",
        ),
    ):
        add_callout_box(doc, title, text, tokens=BOARD_NAVY, tone=tone)

    # Page 2: Restarted Lists, Nested Table, Cell-Embedded Graphics, Architecture Diagram
    doc.add_heading(
        "2. Independent Restarted Numbered Lists & Nested Structures",
        level=1,
        keep_with_next=True,
        page_break_before=True,
    )
    doc.add_paragraph("Procedure A (fresh numbering 1..3):", style="Body")
    doc.add_numbered_list(
        [
            "Define immutable DesignTokens and synchronize word/theme/theme1.xml.",
            "Compose blocks with ContentBox-fitted tables, margins, and typography.",
            "Validate with offline ECMA-376 XSD and save->open->save round-trip gates.",
        ]
    )
    doc.add_paragraph(
        "Procedure B (restarts cleanly at 1..3 via distinct <w:numId>):", style="Body"
    )
    doc.add_numbered_list(
        [
            "Render multi-page PDF and 140 DPI PNGs via headless LibreOffice + Poppler.",
            "Assemble landscape-aware contact sheets via power-docx review.",
            "Inspect rendered PNG pages visually to verify alignment and balance.",
        ]
    )

    doc.add_heading(
        "3. Nested Table + Embedded Image Inside Table Cell", level=1, keep_with_next=True
    )
    outer = doc.add_table(rows=2, cols=2, width=s0.content_width, col_ratios=[2.1, 4.8])
    outer.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(
        outer, color=border, outer_val="single", inner_h_val="single", inner_v_val="single"
    )
    outer.set_cell_margins(top=Pt(5), bottom=Pt(5), left=Pt(6), right=Pt(6))
    outer.rows[0].is_header = True
    for r in outer.rows:
        r.cant_split = True

    for i, lbl in enumerate(("Visual Card (Cell Image)", "Nested Specification Matrix")):
        c = outer.cell(0, i)
        set_cell_shading(c, primary)
        c.paragraphs[0].paragraph_format.space_before = Pt(1)
        c.paragraphs[0].paragraph_format.space_after = Pt(1)
        r = c.paragraphs[0].add_run(lbl)
        r.bold = True
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    card = make_product_card_png(
        "COMP-30", "power-docx 2.x", "Zero-Repair OOXML Engine", accent, width=400, height=240
    )
    c_img = outer.cell(1, 0)
    c_img.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    c_img.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    c_img.paragraphs[0].add_run().add_picture(io.BytesIO(card), width=Inches(1.85))

    host = outer.cell(1, 1)
    host.paragraphs[0].text = "Nested table fitted inside parent cell with cell margins:"
    host.paragraphs[0].paragraph_format.space_after = Pt(4)
    nt = host.add_table(rows=4, cols=2)
    nt.fit_to_width(Inches(4.35), ratios=[1.5, 2.85])
    for ri, (k, v) in enumerate(
        [
            ("Subsystem", "Verification Status"),
            ("Layout & ContentBox", "Portrait, Landscape, A4, Legal, Tabloid"),
            ("Declarative Compose", "from_spec / from_json / from_yaml (safe=True)"),
            ("Validation Gate", "30 offline XSDs + semantic round-trip"),
        ]
    ):
        nt.cell(ri, 0).text = k
        nt.cell(ri, 1).text = v
    style_table(nt, tokens=BOARD_NAVY, cell_padding_v=Pt(2.5), cell_padding_h=Pt(4))
    for r in nt.rows:
        for c in r.cells:
            for p_n in c.paragraphs:
                for run in p_n.runs:
                    run.font.size = Pt(8.5)

    diag = make_architecture_diagram_png(
        [
            ("Author", "Imperative API or\nYAML / JSON spec"),
            ("Measure", "Pillow TrueType\nline & page budget"),
            ("Lint & Tidy", "SARIF report +\nauto-remediation"),
            ("XSD Gate", "30 offline schemas\n+ round-trip"),
            ("Review", "PDF, PNG & smart\ncontact sheets"),
        ],
        tokens=BOARD_NAVY,
        title="Figure 1: End-to-End Page-Aware Authoring & Visual Verification Pipeline",
        width=1120,
        height=275,
    )
    doc.add_picture(io.BytesIO(diag), fit_to_width=True, max_height=Inches(1.85))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

    # ------------------------------------------------------------------
    # Section 1: A4 Landscape — Charts Gallery (Bar + Horizontal + Dual-Line + Heatmap)
    # ------------------------------------------------------------------
    s1 = doc.add_landscape_section(link_headers_and_footers=False)
    s1.set_page_size(PageSize.A4, orientation=WD_ORIENT.LANDSCAPE).set_margins(all=Inches(0.7))
    s1.different_first_page_header_footer = False
    for hdr in (s1.header, s1.even_page_header):
        hdr.paragraphs[0].text = "Section 2 — Visual Analytics Showcase (A4 Landscape)"
        hdr.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_footer_with_page_numbers(
        s1,
        "power-docx Compendium — A4 Landscape (Section 2 of 5)",
        tokens=BOARD_NAVY,
        even_page=True,
    )

    doc.add_heading(
        "4. TrueType-Labeled Data Visualization Gallery (A4 Landscape)",
        level=1,
        keep_with_next=True,
    )
    # 2x2 borderless chart grid fitted cleanly to A4 Landscape width!
    grid = doc.add_table(rows=2, cols=2, width=s1.content_width, col_ratios=[1.0, 1.0])
    grid.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(grid, color=border, outer_val="none", inner_h_val="none", inner_v_val="none")
    grid.set_cell_margins(top=Pt(4), bottom=Pt(4), left=Pt(4), right=Pt(4))
    for r in grid.rows:
        r.cant_split = True

    charts = [
        (
            0,
            0,
            make_bar_chart_png(
                [("Q1", 42.0), ("Q2", 56.5), ("Q3", 68.0), ("Q4", 84.5)],
                tokens=BOARD_NAVY,
                title="Quarterly Adoption ($M)",
                value_fmt="${:.1f}",
                width=760,
                height=360,
            ),
            "Figure 2a: Column bar chart with value labels.",
        ),
        (
            0,
            1,
            make_horizontal_bar_chart_png(
                [("Finance", 94.0), ("Clinical", 88.0), ("Legal", 81.0), ("SaaS", 76.0)],
                tokens=BOARD_NAVY,
                title="Vertical Adoption Index (%)",
                max_val=100.0,
                width=760,
                height=360,
            ),
            "Figure 2b: Horizontal bar ranking chart.",
        ),
        (
            1,
            0,
            make_dual_line_chart_png(
                [24.0, 14.0, 5.0, 0.8, 0.0],
                [52.0, 74.0, 89.0, 97.0, 100.0],
                tokens=BOARD_NAVY,
                x_labels=["V1", "V2", "V3", "V4", "V5"],
                label_a="Defects (%)",
                label_b="Pass Rate (%)",
                title="Quality Convergence Trend",
                width=760,
                height=360,
            ),
            "Figure 2c: Dual-series trend chart with legend.",
        ),
        (
            1,
            1,
            make_risk_heatmap_png(
                [[2, 3, 4], [1, 2, 3], [0, 1, 2]],
                tokens=BOARD_NAVY,
                row_labels=["High", "Med", "Low"],
                col_labels=["Minor", "Major", "Severe"],
                cell_labels=[["1", "0", "0"], ["2", "1", "0"], ["5", "3", "1"]],
                title="Control Domain Risk Matrix",
                width=760,
                height=360,
            ),
            "Figure 2d: Labeled risk heatmap with legend.",
        ),
    ]
    for r_i, c_i, png_b, cap_t in charts:
        cell = grid.cell(r_i, c_i)
        p_c = cell.paragraphs[0]
        p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_c.paragraph_format.space_after = Pt(2)
        p_c.add_run().add_picture(io.BytesIO(png_b), width=Inches(4.75))
        p_cap = cell.add_paragraph(cap_t, style="Caption")
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.paragraph_format.space_before = Pt(1)
        p_cap.paragraph_format.space_after = Pt(2)

    # ------------------------------------------------------------------
    # Section 2: US Legal Portrait — 48-Row Multi-Page Repeating Header Table
    # ------------------------------------------------------------------
    s2 = doc.add_portrait_section(link_headers_and_footers=False)
    s2.set_page_size(PageSize.LEGAL).set_margins(all=Inches(0.8))
    s2.different_first_page_header_footer = False
    for hdr in (s2.header, s2.even_page_header):
        hdr.paragraphs[0].text = 'Section 3 — Repeating Table Schedule (US Legal 8.5"×14")'
        hdr.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_footer_with_page_numbers(
        s2,
        "power-docx Compendium — US Legal Portrait (Section 3 of 5)",
        tokens=BOARD_NAVY,
        even_page=True,
    )

    doc.add_heading(
        "5. Multi-Page Feature Verification Ledger (48 Test Controls)", level=1, keep_with_next=True
    )
    controls = [
        (f"CTRL-{idx:02d}", cat, desc, gate, "Pass")
        for idx, (cat, desc, gate) in enumerate(
            [
                ("Geometry", "PageSize.LETTER / A4 / LEGAL / TABLOID / EXECUTIVE", "XSD + Render"),
                (
                    "Geometry",
                    "Section.content_box width & height minus margins + gutter",
                    "Unit + Lint",
                ),
                (
                    "Geometry",
                    "Mixed portrait <-> landscape + continuous section breaks",
                    "Visual PNG",
                ),
                (
                    "Geometry",
                    "CT_Body.add_section_break() preserves prior Section proxy",
                    "Unit + Regress",
                ),
                (
                    "Geometry",
                    "Unlinked odd/even headers isolated across section breaks",
                    "Visual + Unit",
                ),
                (
                    "Tables",
                    "fit_to_width() exact column ratios summing to ContentBox",
                    "Lint + Visual",
                ),
                (
                    "Tables",
                    "Table.set_cell_margins() schema-ordered <w:tblCellMar>",
                    "XSD + Visual",
                ),
                ("Tables", "Repeating multi-page header (<w:tblHeader/>)", "Multi-Page PNG"),
                ("Tables", "Row split protection (<w:cantSplit/>)", "Multi-Page PNG"),
                (
                    "Tables",
                    "Horizontal & vertical cell merges (col_span / row_span)",
                    "XSD + Visual",
                ),
                (
                    "Tables",
                    "_Row.unique_cells deduplicates spans without id() reuse",
                    "Unit + Visual",
                ),
                ("Tables", "Nested table styled inside parent cell", "XSD + Visual"),
                ("Tables", "High-DPI PNG image embedded inside table cell", "XSD + Visual"),
                ("Tables", "Per-side border rules (outer/inner/header/bottom)", "XSD + Visual"),
                ("Typography", "DesignTokens palette + typography -> styles.xml", "Unit + Visual"),
                ("Typography", "theme1.xml <a:clrScheme> & <a:fontScheme> sync", "XSD + Unit"),
                (
                    "Typography",
                    "Paragraph.add_right_tab_stop() clears inherited Footer stops",
                    "XSD + Visual",
                ),
                ("Typography", "Paragraph.add_hyperlink() external URL + #bookmark", "XSD + Unit"),
                (
                    "Typography",
                    "Paragraph.add_page_number() PAGE & NUMPAGES fields",
                    "XSD + Visual",
                ),
                (
                    "Typography",
                    "Document.add_numbered_list() restarted <w:startOverride>",
                    "XSD + Visual",
                ),
                ("Typography", "Unicode Latin accents + Japanese/Chinese/Korean CJK", "Visual PNG"),
                ("Typography", "Paragraph bottom-border rules for signature lines", "Visual PNG"),
                (
                    "Typography",
                    "page_break_before=True prevents blank trailing pages",
                    "Visual PNG",
                ),
                ("Design", "add_callout() info / success / warning / danger tones", "Visual PNG"),
                ("Design", "add_divider() horizontal paragraph bottom border", "Visual PNG"),
                ("Design", "style_table() one-call publication table formatting", "XSD + Visual"),
                (
                    "Design",
                    "Document recipes: report(), memo(), letter(), article()",
                    "Integration",
                ),
                ("Design", "DesignTokens.with_overrides() immutable derivation", "Unit"),
                ("Compose", "from_spec() / from_json() / from_yaml() with {{vars}}", "Unit + XSD"),
                ("Compose", "safe=True path confinement & YAML alias rejection", "Security Test"),
                ("Compose", "Section 1+ titlePg reset so landscape headers render", "Regression"),
                ("Compose", "Declarative callout, divider, url runs & styled tables", "Unit + XSD"),
                ("Compose", "Declarative header/footer page_numbers right tab", "XSD + Visual"),
                ("Compose", "Declarative restarted ordered list blocks", "Unit + XSD"),
                ("Comments", "Single-run & multi-run review comments (comments.xml)", "XSD + RT"),
                ("Comments", "Comment author, initials & timestamp persistence", "Round-Trip"),
                ("Metrics", "measure_text(), estimate_lines(), estimate_pages()", "Unit + Metric"),
                ("Metrics", "TextFitter.wrap_lines() and truncate_text()", "Unit"),
                ("Metrics", "Font metric surrogate table (Calibri->Carlito, etc.)", "Unit"),
                ("Quality", "Document.lint() rules & SARIF / JSON export", "CLI + Unit"),
                ("Quality", "Document.tidy() safe auto-remediation", "Unit + XSD"),
                ("Quality", "audit() read-only whole-document health summary", "Unit"),
                ("Validation", "30 offline ECMA-376 WML / DML / OPC XSD schemas", "Release Gate"),
                ("Validation", "Semantic save->open->save round-trip diff gate", "Release Gate"),
                ("Validation", "Package zip integrity & dangling rId detection", "Unit"),
                (
                    "Review",
                    "Headless LibreOffice + Poppler + landscape contact sheets",
                    "Visual QA",
                ),
                ("Skill", "Bundled agent skill + byte-identical .claude mirror", "CI Gate"),
                ("Packaging", "Python 3.10–3.15 strict pyright & ruff compliance", "CI Matrix"),
            ],
            start=1,
        )
    ]
    add_styled_table(
        doc,
        headers=("Control", "Subsystem", "Verified Capability", "Gate Layer", "Status"),
        rows=controls,
        tokens=BOARD_NAVY,
        width=s2.content_width,
        col_ratios=[0.85, 1.0, 3.05, 1.05, 0.75],
        status_col=4,
        font_size_pt=8.5,
        compact=False,
    )

    # ------------------------------------------------------------------
    # Section 3: Tabloid Landscape — Ultra-Wide Cross-Region Matrix
    # ------------------------------------------------------------------
    s3 = doc.add_landscape_section(link_headers_and_footers=False)
    s3.set_page_size(PageSize.TABLOID, orientation=WD_ORIENT.LANDSCAPE).set_margins(
        all=Inches(0.75)
    )
    s3.different_first_page_header_footer = False
    for hdr in (s3.header, s3.even_page_header):
        hdr.paragraphs[0].text = 'Section 4 — Wide Tabloid 11"×17" Landscape Matrix'
        hdr.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_footer_with_page_numbers(
        s3,
        "power-docx Compendium — Tabloid Landscape (Section 4 of 5)",
        tokens=BOARD_NAVY,
        even_page=True,
    )

    doc.add_heading(
        "6. Ultra-Wide 10-Column Cross-Region Benchmark (Tabloid Landscape)",
        level=1,
        keep_with_next=True,
    )
    add_styled_table(
        doc,
        headers=(
            "Region",
            "Q1 Docs",
            "Q2 Docs",
            "Q3 Docs",
            "Q4 Docs",
            "p50 Build",
            "p99 Build",
            "XSD Pass",
            "Round-Trip",
            "SLA Health",
        ),
        rows=[
            (
                "US-East (Virginia)",
                "420k",
                "510k",
                "640k",
                "810k",
                "38 ms",
                "184 ms",
                "100.0%",
                "100.0%",
                "Exceeded",
            ),
            (
                "US-West (Oregon)",
                "290k",
                "345k",
                "415k",
                "520k",
                "41 ms",
                "192 ms",
                "100.0%",
                "100.0%",
                "Exceeded",
            ),
            (
                "EU-Central (Frankfurt)",
                "310k",
                "390k",
                "480k",
                "615k",
                "44 ms",
                "205 ms",
                "100.0%",
                "100.0%",
                "Exceeded",
            ),
            (
                "UK-South (London)",
                "185k",
                "225k",
                "270k",
                "340k",
                "42 ms",
                "198 ms",
                "100.0%",
                "100.0%",
                "Healthy",
            ),
            (
                "AP-Northeast (Tokyo)",
                "140k",
                "178k",
                "224k",
                "295k",
                "47 ms",
                "218 ms",
                "100.0%",
                "100.0%",
                "Healthy",
            ),
            (
                "Global Total / Weighted",
                "1.35M",
                "1.65M",
                "2.03M",
                "2.58M",
                "42 ms",
                "197 ms",
                "100.0%",
                "100.0%",
                "Exceeded",
            ),
        ],
        tokens=BOARD_NAVY,
        width=s3.content_width,
        col_ratios=[2.2, 1.0, 1.0, 1.0, 1.0, 1.0, 1.0, 1.0, 1.05, 1.15],
        right_align_cols={1, 2, 3, 4, 5, 6, 7, 8},
        status_col=9,
        font_size_pt=9.5,
        bold_last_row=True,
    )

    add_callout_box(
        doc,
        "Regional SLA & Multi-Region Architecture Summary",
        "All five production clusters sustain sub-220ms p99 build + offline ECMA-376 XSD "
        "verification at 2.58M quarterly documents with 100.0% zero-repair Word compatibility. "
        "Tabloid 11\"×17\" landscape geometry provides 15.5\" of printable ContentBox width so "
        "10-column financial and operational scorecards render without cramped line wrapping.",
        tokens=BOARD_NAVY,
        tone="success",
    )

    # ------------------------------------------------------------------
    # Section 4: Letter Portrait + Continuous Break — Multilingual CJK & Sign-Off
    # ------------------------------------------------------------------
    s4 = doc.add_portrait_section(link_headers_and_footers=False)
    s4.set_page_size(PageSize.LETTER).set_margins(all=Inches(0.85))
    s4.different_first_page_header_footer = False
    for hdr in (s4.header, s4.even_page_header):
        hdr.paragraphs[0].text = "Section 5 — Global Multilingual & Final QA Sign-Off"
        hdr.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_footer_with_page_numbers(
        s4,
        "power-docx Compendium — Final Verification (Section 5 of 5)",
        tokens=BOARD_NAVY,
        even_page=True,
    )

    doc.add_heading(
        "7. Global Multilingual Unicode & CJK Verification", level=1, keep_with_next=True
    )
    fitter = TextFitter(s4.content_width)
    for lang, sample in (
        (
            "English",
            "Deterministic page-aware authoring eliminates formatting surprises across teams.",
        ),
        ("Français", "La validation XSD hors ligne garantit une ouverture sans erreur dans Word."),
        (
            "Deutsch",
            "Einheitliche Design-Tokens synchronisieren Farben und Schriftarten automatisch.",
        ),
        ("日本語", "オフラインECMA-376検証により、すべての文書が確実に正常表示されます。"),
        ("中文", "页面感知布局与离线XSD校验确保多语言企业文档零错误交付。"),
        ("한국어", "페이지 인식 레이아웃과 자동 시각 검토로 문서 품질을 보장합니다."),
    ):
        assert len(fitter.wrap_lines(sample, 10.5)) >= 1
        p = doc.add_paragraph(style="Body")
        r_l = p.add_run(f"{lang}:\t")
        r_l.bold = True
        p.paragraph_format.tab_stops.add_tab_stop(  # type: ignore[reportUnknownMemberType]
            Inches(1.1), WD_TAB_ALIGNMENT.LEFT
        )
        p.add_run(sample)

    # Continuous section break before final sign-off
    s5 = doc.add_continuous_section(link_headers_and_footers=True)
    assert s5.content_width == s4.content_width

    doc.add_heading("8. Closing Verification & Sign-Off", level=1, keep_with_next=True)
    p_end = doc.add_paragraph("Multi-run sign-off attestation: ", style="Body")
    ra = p_end.add_run("All 48 capability controls passed")
    ra.bold = True
    rb = p_end.add_run(" offline XSD, round-trip, lint, and visual review checks.")
    doc.add_comment(
        [ra, rb],
        text="Multi-run review comment verified across save->open->save cycle.",
        author="Release Engineering",
        initials="RE",
    )

    add_signature_block(
        doc,
        [
            ("Document Architecture Lead", "Verified Schema & Typography"),
            ("Quality Assurance Lead", "Verified Visual PNG Contact Sheets"),
        ],
        tokens=BOARD_NAVY,
    )

    # Whole-document programmatic assertions
    doc.tidy()
    assert len(doc.sections) == 6
    assert len(list(doc.iter_inner_content())) >= 25
    assert not audit(doc).has_errors
    assert doc.estimate_pages(warn=False).page_count >= 5
    assert validate_document(doc).is_valid
    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
