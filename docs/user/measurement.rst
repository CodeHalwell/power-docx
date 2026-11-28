.. _measurement:

Text measurement and pagination
===============================

``power-docx`` provides a Pillow-backed font registry, text-wrapping
measurement engine, and read-only flow pagination estimator so scripts and
coding agents can reason about line counts and page breaks before saving a
``.docx`` file.

.. note::

   Estimates are always flagged with ``estimated=True``. ``power-docx`` uses
   Pillow font metrics for fast, deterministic pre-save estimation rather than
   attempting to replicate Microsoft Word's proprietary layout engine pixel for
   pixel.

Font registry
-------------

Font lookup searches registered font families first, then registered folders
and ``POWER_DOCX_FONT_DIRS`` (``os.pathsep``-separated), and finally the
operating system's standard font directories::

    from power_docx import font_is_installed, register_font_dir, register_font_family
    from power_docx.text.fonts import installed_font_families

    # Register a project-local font folder (bundled next to your code)
    register_font_dir("assets/fonts")

    # Or map an explicit family alias / weight table to font files
    register_font_family(
        "Brand Sans",
        regular="assets/fonts/Inter-Regular.ttf",
        bold="assets/fonts/Inter-Bold.ttf",
        weights={"medium": "assets/fonts/Inter-Medium.ttf"},
    )

    if font_is_installed("Brand Sans", bold=True):
        print("Ready for exact font-metric measurement")

Measuring text directly
-----------------------

Use :func:`power_docx.measure_text` (or :class:`~power_docx.text.measurement.TextFitter`)
to measure wrapped lines, width, and height inside any column width without
creating a document::

    from power_docx import measure_text
    from power_docx.shared import Inches, Pt

    m = measure_text(
        "Quarterly revenue increased 24% year-over-year across all regions.",
        Inches(6.0),
        size_pt=Pt(11),
        font_family="DejaVu Sans",
    )
    print(m.line_count, m.height.pt, m.used_fallback)

When a requested font family is not installed locally:

- By default (``strict=False``), measurement falls back to Pillow's bundled
  default font, emits :class:`~power_docx.exceptions.FontMetricsWarning`, and
  sets ``used_fallback=True`` (and ``estimated=True``).
- Pass ``strict=True`` to raise :class:`~power_docx.exceptions.FontNotFoundError`
  instead of guessing.

Estimating paragraph lines and document pages
---------------------------------------------

Both :meth:`~power_docx.text.paragraph.Paragraph.estimate_lines` and
:meth:`~power_docx.document.Document.estimate_pages` are strictly read-only
(they never mutate XML or materialize missing package parts)::

    from power_docx import Document

    doc = Document()
    h = doc.add_heading("Executive Summary", level=1)
    p = doc.add_paragraph("Long body text " * 30)

    line_est = p.estimate_lines()         # auto-uses section or table-cell width
    print(line_est.line_count, line_est.estimated, line_est.used_fallback)

    page_est = doc.estimate_pages()       # simulates sections, tables, breaks, keep_with_next
    print(page_est.summary())
    print(page_est.to_json())

Pagination controls
-------------------

Use the estimator's feedback with Word's native OOXML pagination controls:

- **Headings**: ``doc.add_heading("Chapter 2", level=1, keep_with_next=True, page_break_before=True)``
- **Deliberate page breaks**: ``doc.add_page_break(before=paragraph)`` sets
  ``<w:pageBreakBefore/>`` without inserting a stray blank paragraph;
  ``doc.add_page_break()`` appends a standalone ``<w:br w:type="page"/>``
  paragraph.
- **Per-paragraph fluent setter**:
  ``p.set_pagination(widow_control=True, keep_together=True, keep_with_next=False)``
- **Table rows**: ``row.cant_split = True`` (``<w:cantSplit/>``) and
  ``row.is_header = True`` (``<w:tblHeader/>`` repeating header row).
- **Document-wide defaults**:
  ``doc.apply_pagination_defaults(widow_control=True, keep_headings_with_next=True, keep_table_rows_together=True)``

``Document.lint()`` also uses the Phase 4 page estimator under the hood to
annotate ``OrphanHeading`` and ``WidowLine`` issues with ``estimated_page``
when an unprotected heading or paragraph actually lands across a page boundary.
