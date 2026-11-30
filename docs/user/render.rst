.. _render:

Rendering and visual review
===========================

``power_docx.render`` and ``power_docx.review`` close the visual verification
loop so developers and coding agents can inspect generated Word documents as
rendered page images and structured audit bundles.

Prerequisites (optional)
------------------------

Rendering uses **LibreOffice Writer** (headless ``soffice``) to export
``.docx`` → PDF, and **Poppler** (``pdftoppm``) — or optional Python package
``pypdfium2`` — to rasterize PDF pages to PNG. Neither tool is required for
regular ``power-docx`` usage. If missing,
:class:`~power_docx.exceptions.RendererUnavailable` is raised with install
instructions:

- **Ubuntu / Debian**::

    sudo apt-get install libreoffice poppler-utils

- **macOS (Homebrew)**::

    brew install --cask libreoffice
    brew install poppler

- **Custom LibreOffice path**: set ``POWER_DOCX_SOFFICE=/path/to/soffice`` (or
  pass ``soffice_bin=...``).

Rendering pages from Python
---------------------------

::

    from power_docx import Document, RendererUnavailable
    from power_docx.render import (
        make_contact_sheets,
        render_page,
        render_pages,
        render_to_pdf,
        renderer_available,
    )

    doc = Document("report.docx")

    if renderer_available():
        pdf_path = doc.render_pdf(out_path="build/report.pdf")
        page_pngs = doc.render_pages(out_dir="build/pages", dpi=150)
        sheets = make_contact_sheets(page_pngs, "build/sheets")

        # Or render a single page to PNG bytes in memory (temp files cleaned up):
        page1_bytes = render_page(doc, page_index=0, return_bytes=True)

Custom font directories registered via
:func:`~power_docx.text.fonts.register_font_dir`,
:func:`~power_docx.text.fonts.register_font_family`, ``POWER_DOCX_FONT_DIRS``,
or ``font_dirs=[...]`` are forwarded to LibreOffice via a temporary
``FONTCONFIG_FILE``. Each LibreOffice invocation runs with an isolated
hardened user profile (macros disabled, external file-link loading blocked)
and terminates its process group on timeout.

Review bundles and ``power-docx review`` CLI
--------------------------------------------

``power-docx review`` mirrors ``power-pptx review``, producing a self-contained
review folder containing page images, labeled contact sheets, whole-document
audit Markdown, lint JSON + SARIF 2.1.0, save/reopen round-trip verification,
a machine-readable ``manifest.json``, ``REVIEW.md``, and an ``index.html``
gallery::

    # Single document (writes ./report-review/ by default)
    power-docx review report.docx

    # Explicit output folder, custom DPI, and page subset
    power-docx review report.docx --out-dir ./review-out --dpi 150 --pages 1-4

    # Review a declarative JSON/YAML spec directly (safe=True by default)
    power-docx review brief.yaml --out-dir ./brief-review

    # Static validation only (no LibreOffice/Poppler required)
    power-docx review report.docx --out-dir ./ci-review --no-render

    # Batch review multiple files (writes batch.json + top-level index.html)
    power-docx review q3.docx q4.docx --out-dir ./batch-review

From Python::

    from power_docx import Document

    doc = Document("report.docx")
    report = doc.review(out_dir="review-out", dpi=150)
    print(report.passed, report.pages, report.contact_sheets, report.audit_path)

Exit codes: ``0`` when all inputs pass automated checks, ``1`` when any input
fails lint/audit/round-trip/rendering checks, ``2`` for CLI usage errors.
