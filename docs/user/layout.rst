.. _layout:

Page and Geometry Model
=======================

Word documents use flow layout where every section's usable drawing area is its
**text column**: the page dimensions minus margins and binding gutter.
``power-docx`` provides first-class page-geometry objects and helpers so both
humans and coding agents can size tables, images, and multi-section layouts
directly from real document dimensions.

Content box and text column dimensions
--------------------------------------

Inspect the active section's text column with ``Document.content_box``,
``Document.content_width``, and ``Document.content_height`` (or per section via
``Section.content_box`` / ``Section.content_width`` / ``Section.content_height``).
All getters are pure reads and never mutate XML::

    from power_docx import Document

    doc = Document()
    box = doc.content_box          # ContentBox for the last (active) section
    print(box.width.inches)        # 6.0 in default.docx (8.5" - 2 * 1.25")
    print(box.height.inches)       # 9.0 in default.docx (11.0" - 2 * 1.0")
    print(doc.content_width.inches)

``ContentBox`` also provides layout helpers::

    half = box.fraction(0.5)
    col_widths = box.column_widths([1, 2, 1], align_twips=True)
    inner = box.inset(x=Inches(0.25))
    fits = box.fits_width(Inches(5.5))
    clamped_w, clamped_h = box.clamp_size(Inches(10), Inches(5))

Page size presets and margins
-----------------------------

Use ``PageSize`` presets (``LETTER``, ``LEGAL``, ``TABLOID``, ``EXECUTIVE``,
``A3``, ``A4``, ``A5``) and ``Section.set_page_size`` / ``Section.set_margins``
/ ``Section.set_orientation``::

    from power_docx import Document, PageSize
    from power_docx.enum.section import WD_ORIENT
    from power_docx.shared import Inches

    doc = Document()
    sec = doc.sections[0]
    sec.set_page_size(PageSize.A4).set_margins(all=Inches(1.0), gutter=Inches(0.25))

    # Idempotent orientation flip (swaps page_width / page_height when needed)
    sec.set_orientation(WD_ORIENT.LANDSCAPE)

Column-safe pictures
--------------------

Pass ``fit_to_width=True`` to ``Document.add_picture()`` to clamp oversized
images proportionally to ``doc.content_width`` (images that already fit are not
upscaled), or pass explicit ``max_width`` / ``max_height`` bounds on either
``Document.add_picture()``, ``Run.add_picture()``, or ``InlineShape.fit_to()``::

    from power_docx import Document
    from power_docx.shared import Inches

    doc = Document()
    shape = doc.add_picture("chart.png", fit_to_width=True)
    bounded = doc.add_picture("diagram.png", max_width=Inches(5.0), max_height=Inches(4.0))

Column-fitted tables
--------------------

Pass ``col_ratios`` (or ``col_widths`` / ``width``) to ``Document.add_table()``,
or call ``table.fit_to_width(...)`` / ``table.set_column_widths(...)`` on an
existing table. These helpers set fixed layout (``table.autofit = False``),
update ``<w:tblGrid>``, update every cell's ``<w:tcW>`` (including horizontally
merged spans), and update ``<w:tblW>`` using exact twip apportionment so widths
round-trip with zero drift::

    from power_docx import Document
    from power_docx.shared import Inches

    doc = Document()
    doc.sections[0].set_margins(all=Inches(1.0))  # 6.5" text column
    table = doc.add_table(rows=2, cols=3, style="Table Grid", col_ratios=[1, 2, 1])

    # Shrink an overflowing table back into the text column while keeping proportions
    table.fit_to_width(doc.content_width)

Section management helpers
--------------------------

Create landscape, portrait, or continuous sections and control header/footer
inheritance in a single call::

    from power_docx import Document

    doc = Document()
    doc.sections[0].header.paragraphs[0].text = "Main Report"

    wide = doc.add_landscape_section(link_headers_and_footers=False)
    wide.header.paragraphs[0].text = "Wide Appendix"

    cont = doc.add_continuous_section()
    back = doc.add_portrait_section(link_headers_and_footers=False)
    back.link_headers_and_footers()   # restore inheritance from previous section
