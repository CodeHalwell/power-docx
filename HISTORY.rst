.. :changelog:

Release History
---------------

Unreleased
++++++++++

- Add a project website in ``site/`` (Astro + TypeScript), published to
  GitHub Pages at ``https://codehalwell.github.io/power-docx/`` with a
  gallery of all 30 ``examples/real_world`` documents rendered by
  ``power_docx.render``. The Sphinx docs now live under ``/power-docx/docs/``,
  and the ``pyproject.toml`` project URLs point at the new locations. The
  Python snippets shown on the site are executed by
  ``tests/test_site_snippets.py``, and CI gains a ``site`` job
  (``astro check`` + ``astro build``).


2.0.0 (2026-12-10)
++++++++++++++++++

- Rename the distribution to ``power-docx`` and the top-level package to
  ``power_docx`` (2.0.0), so the fork installs side-by-side with upstream
  ``python-docx``. Replace ``docx`` with ``power_docx`` in imports.
- Add ``ROADMAP.md``, agent guidance (``AGENTS.md``/``CLAUDE.md``), a
  contribution guide, a pull-request template, and GitHub Actions CI;
  remove the legacy ``.travis.yml``.
- Ship a bundled coding-agent skill under ``src/power_docx/skill/``
  (``SKILL.md`` + 14 topic guides under ``references/``), mirrored at
  ``.claude/skills/power-docx/``, with ``power_docx.skill.install_skill()`` /
  ``skill_root()``, ``python -m power_docx.skill`` / ``power-docx-skill`` CLI
  (with refuse-to-clobber guards), and a ``Coding agents`` user guide.
- Drop Python 3.9 support; require Python 3.10+ and verify compatibility across
  Python 3.10–3.15 (fixing pyparsing 3.3+ and pytest 9+ deprecation warnings in
  the test suite).
- Add Phase 2 page and geometry model: ``power_docx.layout`` (``PageSize``
  presets, ``ContentBox``, ``content_box()``, ``distribute_widths()``,
  ``clamp_dimensions()``, orientation/page-size/margin helpers),
  ``Document.content_box`` / ``content_width`` / ``content_height`` and
  ``Section.content_box`` / ``content_width`` / ``content_height``,
  column-safe ``Document.add_picture(..., fit_to_width=True, max_width=...,
  max_height=...)`` / ``Run.add_picture(...)`` / ``InlineShape.fit_to(...)``,
  column-fitted tables (``Document.add_table(..., col_ratios=...,
  col_widths=..., width=...)``, ``Table.set_column_widths()``,
  ``Table.fit_to_width()``, ``Table.width`` / ``column_widths`` /
  ``total_width``), and section management helpers (``add_landscape_section()``,
  ``add_portrait_section()``, ``add_continuous_section()``,
  ``Section.set_orientation()`` / ``set_page_size()`` / ``set_margins()`` /
  ``unlink_headers_and_footers()`` / ``link_headers_and_footers()``).
- Add Phase 3 lint, audit, tidy, and CLI: ``Document.lint()`` returning
  ``DocumentLintReport`` with ``TableTooWide``, ``ImageTooWide``,
  ``EmptyHeading``, ``UndefinedStyle``, ``OrphanHeading``, ``WidowLine``, and
  ``InconsistentBaseStyle`` issues; ``summary()``, ``to_json()``, and SARIF
  2.1.0 ``to_sarif()`` outputs; ``Document.tidy()`` / ``report.auto_fix()``
  safe auto-fixes; read-only whole-document ``audit()`` / ``Document.audit()``;
  ``Document.lint_on_save`` (``"off"``/``"warn"``/``"raise"`` + ``LintError``);
  and ``power-docx lint`` CLI (exit 0 clean / 1 issues / 2 unreadable).
- Add Phase 4 measurement engine and pagination controls (``Pillow>=10.3.0``
  runtime dependency): font registry in ``power_docx.text.fonts``
  (``register_font_dir()``, ``register_font_family()``,
  ``POWER_DOCX_FONT_DIRS``, ``font_is_installed()``, ``find_font_file()``,
  ``installed_font_families()``); UAX #14 text wrapping, ``measure_text()``,
  ``truncate_text()``, and ``TextFitter``; read-only
  ``Paragraph.estimate_lines()`` and ``Document.estimate_pages()`` (always
  flagged ``estimated=True``, emitting ``FontMetricsWarning`` on fallback or
  raising ``FontNotFoundError`` under ``strict=True``); pagination controls
  (``Paragraph.set_pagination()``, ``Document.add_heading(...,
  keep_with_next=..., page_break_before=...)``,
  ``Document.add_page_break(before=...)``,
  ``Document.apply_pagination_defaults()``, ``_Row.cant_split``,
  ``_Row.is_header``); and measurement-backed ``estimated_page`` enrichment on
  ``OrphanHeading`` and ``WidowLine`` lint issues.
- Add Phase 5 declarative authoring (``power_docx.compose``):
  ``from_spec(spec, safe=True, base_dir=...)``, ``from_json(...)``, and
  ``from_yaml(...)`` (optional ``power-docx[yaml]`` / ``PyYAML`` extra)
  supporting templates, core properties, custom/modified styles, single- and
  multi-section page setup, headers/footers (primary, first-page, even-page),
  headings, paragraphs and inline run marks, nested bullet/numbered lists,
  column-fitted tables with spans and repeating headers, column-safe images
  with captions, page breaks, comments, ``{{var}}`` interpolation, and
  optional post-build ``pagination_defaults`` / ``tidy`` / ``lint`` gates;
  ``SpecError.path`` with did-you-mean hints and ``safe=True`` path
  confinement and YAML alias rejection.
- Add Phase 6 design layer (``power_docx.design`` and ``power_docx.theme``):
  ``DesignTokens`` and ``TypographyToken`` from dict/JSON/YAML/presets/existing
  documents or deterministic HSL seed harmonies (``complementary``,
  ``analogous``, ``triadic``, ``monochromatic``), color-blindness
  (``validate_color_blindness``) and WCAG contrast (``validate_contrast``)
  validation, ``apply_tokens()`` / ``DesignTokens.apply_to()`` mapping tokens
  onto ``Normal`` / ``Body`` / ``Title`` / ``Subtitle`` / ``Heading 1–3`` /
  ``Caption`` / ``Quote`` / ``Code`` / ``Code Char`` styles and
  ``word/theme/theme1.xml``, ``Document.theme`` / ``get_or_add_theme()``
  reader/writer for ``theme1.xml`` colors and major/minor fonts, lint-clean
  document recipes (``report``, ``memo``, ``letter``, ``article``), and
  top-level ``"design"`` integration in ``power_docx.compose.from_spec()``.
- Add Phase 7 headless rendering and review bundles (``power_docx.render``,
  ``power_docx.review``, and ``power-docx review`` CLI): ``render_to_pdf()``,
  ``render_pages()``, ``render_page()``, ``make_contact_sheets()``,
  ``renderer_available()``, ``Document.render_pdf()`` / ``render_pages()`` /
  ``review()``, ``POWER_DOCX_SOFFICE`` discovery, hardened LibreOffice profile
  and process-tree timeout cleanup, fontconfig propagation, clear
  ``RendererUnavailable`` / ``RendererError`` exceptions, and
  ``power-docx review FILE`` emitting page PNGs, labeled Pillow contact sheets,
  ``audit.md``, ``lint.json``, ``lint.sarif``, ``manifest.json``, ``REVIEW.md``,
  and an ``index.html`` gallery (plus ``--no-render`` static validation mode
  and batch review support).
- Add Phase 8 OOXML schema validation, round-trip integration gates, and
  scoped ``pyright`` strict CI gate: bundle ISO/IEC 29500 (ECMA-376)
  WML/DML/OPC XSD schemas under ``power_docx/schemas/`` (byte-identical to
  ``ref/xsd/``); add ``power_docx.validation`` (``validate_document()``,
  ``ValidationReport``, ``Document.validate()``, ``assert_schema_valid()``,
  ``iter_schema_violations()``, ``roundtrip_changes()``, ``document_bytes()``,
  ``schema_validation_available()``) with offline hardened ``lxml`` parsing,
  ISO/IEC 29500-3 MCE preprocessing, and Word repair-trigger package checks;
  wire schema validation into ``power_docx.review.review_document()``; add the
  release-blocking ``tests/integration/test_roundtrip_and_schema.py`` suite;
  and enforce ``pyright -p pyright-ci.json`` in GitHub Actions CI.
- Add Phase 9 examples, docs modernization, and GitHub Pages hosting:
  add ``examples/starter_pack/`` (3 curated ``DesignTokens`` sets plus
  ``memo``/``report``/``letter`` builders and preview validator),
  ``examples/from_spec_report/`` (declarative YAML quarterly report generator),
  and ``examples/stress_test/`` (8-script Phase 2–8 torture suite with
  5-gate ``_harness.py``), all regression-tested in ``tests/test_examples.py``;
  add ``docs/user/examples.rst``, modernize Sphinx configuration (``sphinx>=7.4``
  + ``furo`` theme) for Python 3.10–3.15, refresh ``README.md``, and deploy
  Sphinx HTML docs to GitHub Pages via ``.github/workflows/pages.yml``.
- Expand the real-world showcase bank under ``examples/real_world/`` from 10 to
  30 visually-reviewed documents (backed by 20 curated ``DesignTokens`` brand
  identities in ``_brands.py`` and TrueType-labeled visual charts/cards in
  ``_common.py``) spanning 1-page briefs/CVs/POs to a 7-page, 6-section
  compendium across Letter, A4, Executive, US Legal, and Tabloid 11"×17"
  geometries, verified continuously in ``tests/test_examples.py``.
- Add high-impact authoring usability helpers surfaced by visual QA:
  ``Table.set_cell_margins()`` (schema-ordered ``<w:tblCellMar>``),
  ``_Row.unique_cells`` (safe deduplication of merged cell spans),
  ``Paragraph.add_hyperlink()`` (external URLs and internal ``#bookmark``
  anchors), ``Paragraph.add_field()`` and ``Paragraph.add_page_number()``,
  ``Paragraph.add_right_tab_stop()`` (automatically clearing inherited
  ``Footer``/``Header`` style tab stops), ``Paragraph.set_list_numbering()``,
  ``Document.new_list_numbering()`` and ``Document.add_numbered_list()``
  (restarting numbering cleanly via ``<w:startOverride>``), plus
  ``add_callout()``, ``add_divider()``, ``style_table()``, and
  ``set_table_cell_margins()`` in ``power_docx.design`` (and matching
  ``callout``, ``divider``, ``url`` runs, ``page_numbers`` footers, restarted
  ordered ``list``, and ``styled: true`` table support in
  ``power_docx.compose.from_spec()``).
- Fix five subtle layout and XML bugs uncovered via rendered image review:
  (1) ``CT_Body.add_section_break()`` now moves the prior ``<w:sectPr>`` into
  the section-break paragraph instead of reusing it as the new sentinel, so
  existing ``Section`` proxies stay bound to their original section;
  (2) ``Document.add_section(..., link_headers_and_footers=False)`` now unlinks
  even-page and first-page headers/footers when enabled;
  (3) ``style_table()`` and ``_Row.unique_cells`` track ``<w:tc>`` elements
  directly instead of ephemeral ``id()`` integers, preventing unshaded merged
  header cells;
  (4) ``compose.from_spec()`` resets inherited ``different_first_page_header_footer``
  on unlinked subsequent sections unless explicitly configured; and
  (5) ``make_contact_sheets()`` tightly frames landscape page thumbnails instead
  of letterboxing them inside portrait slots.
- Tighten packaging for the first PyPI release: raise the ``lxml`` floor to
  ``>=4.6.4`` (the first release with Python 3.10 wheels; the previous
  ``>=3.1.0`` floor could not be installed) and exclude ``lxml`` 5.0.0, 5.0.1,
  and 5.1.0, which fail to parse ``str`` XML carrying an XML declaration; switch
  to an SPDX ``license = "MIT"`` expression (``setuptools>=77``); make the sdist
  self-contained (``examples/``, ``ref/xsd/``, ``typings/``, and the skill
  mirror, so its test suite runs from an unpacked tarball); and use absolute
  links in ``README.md`` so the banner and links render on PyPI.
- Add ``power-docx --version`` (``-V``).
- Add API reference pages for ``power_docx.layout``, ``lint``, ``audit``,
  ``text.fonts``, ``text.measurement``, ``compose``, ``design``, ``theme``,
  ``render``, ``review``, ``validation``, and ``skill``; rewrite the
  installation guide for Python 3.10+; fix all Sphinx build warnings; and build
  docs with ``-W`` (warnings as errors) in CI.
- Add CI jobs that run the suite against the oldest supported dependency
  versions and that build, ``twine check``, and smoke-test the wheel; add a
  ``release.yml`` workflow publishing to PyPI via trusted publishing when a
  GitHub Release is created.


1.2.0 (2025-06-16)
++++++++++++++++++

- Add support for comments
- Drop support for Python 3.8, add testing for Python 3.13


1.1.2 (2024-05-01)
++++++++++++++++++

- Fix #1383 Revert lxml<=4.9.2 pin that breaks Python 3.12 install
- Fix #1385 Support use of Part._rels by python-docx-template
- Add support and testing for Python 3.12


1.1.1 (2024-04-29)
++++++++++++++++++

- Fix #531, #1146 Index error on table with misaligned borders
- Fix #1335 Tolerate invalid float value in bottom-margin
- Fix #1337 Do not require typing-extensions at runtime


1.1.0 (2023-11-03)
++++++++++++++++++

- Add BlockItemContainer.iter_inner_content()


1.0.1 (2023-10-12)
++++++++++++++++++

- Fix #1256: parse_xml() and OxmlElement moved.
- Add Hyperlink.fragment and .url


1.0.0 (2023-10-01)
+++++++++++++++++++

- Remove Python 2 support. Supported versions are 3.7+
- Fix #85:   Paragraph.text includes hyperlink text
- Add #1113: Hyperlink.address
- Add Hyperlink.contains_page_break
- Add Hyperlink.runs
- Add Hyperlink.text
- Add Paragraph.contains_page_break
- Add Paragraph.hyperlinks
- Add Paragraph.iter_inner_content()
- Add Paragraph.rendered_page_breaks
- Add RenderedPageBreak.following_paragraph_fragment
- Add RenderedPageBreak.preceding_paragraph_fragment
- Add Run.contains_page_break
- Add Run.iter_inner_content()
- Add Section.iter_inner_content()


0.8.11 (2021-05-15)
+++++++++++++++++++

- Small build changes and Python 3.8 version changes like collections.abc location.


0.8.10 (2019-01-08)
+++++++++++++++++++

- Revert use of expanded package directory for default.docx to work around setup.py
  problem with filenames containing square brackets.


0.8.9 (2019-01-08)
++++++++++++++++++

- Fix gap in MANIFEST.in that excluded default document template directory


0.8.8 (2019-01-07)
++++++++++++++++++

- Add support for headers and footers


0.8.7 (2018-08-18)
++++++++++++++++++

- Add _Row.height_rule
- Add _Row.height
- Add _Cell.vertical_alignment
- Fix #455: increment next_id, don't fill gaps
- Add #375: import docx failure on --OO optimization
- Add #254: remove default zoom percentage
- Add #266: miscellaneous documentation fixes
- Add #175: refine MANIFEST.ini
- Add #168: Unicode error on core-props in Python 2


0.8.6 (2016-06-22)
++++++++++++++++++

- Add #257: add Font.highlight_color
- Add #261: add ParagraphFormat.tab_stops
- Add #303: disallow XML entity expansion


0.8.5 (2015-02-21)
++++++++++++++++++

- Fix #149: KeyError on Document.add_table()
- Fix #78: feature: add_table() sets cell widths
- Add #106: feature: Table.direction (i.e. right-to-left)
- Add #102: feature: add CT_Row.trPr


0.8.4 (2015-02-20)
++++++++++++++++++

- Fix #151: tests won't run on PyPI distribution
- Fix #124: default to inches on no TIFF resolution unit


0.8.3 (2015-02-19)
++++++++++++++++++

- Add #121, #135, #139: feature: Font.color


0.8.2 (2015-02-16)
++++++++++++++++++

- Fix #94: picture prints at wrong size when scaled
- Extract `docx.document.Document` object from `DocumentPart`

  Refactor `docx.Document` from an object into a factory function for new
  `docx.document.Document object`. Extract methods from prior `docx.Document`
  and `docx.parts.document.DocumentPart` to form the new API class and retire
  `docx.Document` class.

- Migrate `Document.numbering_part` to `DocumentPart.numbering_part`. The
  `numbering_part` property is not part of the published API and is an
  interim internal feature to be replaced in a future release, perhaps with
  something like `Document.numbering_definitions`. In the meantime, it can
  now be accessed using ``Document.part.numbering_part``.


0.8.1 (2015-02-10)
++++++++++++++++++

- Fix #140: Warning triggered on Document.add_heading/table()


0.8.0 (2015-02-08)
++++++++++++++++++

- Add styles. Provides general capability to access and manipulate paragraph,
  character, and table styles.

- Add ParagraphFormat object, accessible on Paragraph.paragraph_format, and
  providing the following paragraph formatting properties:

  + paragraph alignment (justfification)
  + space before and after paragraph
  + line spacing
  + indentation
  + keep together, keep with next, page break before, and widow control

- Add Font object, accessible on Run.font, providing character-level
  formatting including:

  + typeface (e.g. 'Arial')
  + point size
  + underline
  + italic
  + bold
  + superscript and subscript

The following issues were retired:

- Add feature #56: superscript/subscript
- Add feature #67: lookup style by UI name
- Add feature #98: Paragraph indentation
- Add feature #120: Document.styles

**Backward incompatibilities**

Paragraph.style now returns a Style object. Previously it returned the style
name as a string. The name can now be retrieved using the Style.name
property, for example, `paragraph.style.name`.


0.7.6 (2014-12-14)
++++++++++++++++++

- Add feature #69: Table.alignment
- Add feature #29: Document.core_properties


0.7.5 (2014-11-29)
++++++++++++++++++

- Add feature #65: _Cell.merge()


0.7.4 (2014-07-18)
++++++++++++++++++

- Add feature #45: _Cell.add_table()
- Add feature #76: _Cell.add_paragraph()
- Add _Cell.tables property (read-only)


0.7.3 (2014-07-14)
++++++++++++++++++

- Add Table.autofit
- Add feature #46: _Cell.width


0.7.2 (2014-07-13)
++++++++++++++++++

- Fix: Word does not interpret <w:cr/> as line feed


0.7.1 (2014-07-11)
++++++++++++++++++

- Add feature #14: Run.add_picture()


0.7.0 (2014-06-27)
++++++++++++++++++

- Add feature #68: Paragraph.insert_paragraph_before()
- Add feature #51: Paragraph.alignment (read/write)
- Add feature #61: Paragraph.text setter
- Add feature #58: Run.add_tab()
- Add feature #70: Run.clear()
- Add feature #60: Run.text setter
- Add feature #39: Run.text and Paragraph.text interpret '\n' and '\t' chars


0.6.0 (2014-06-22)
++++++++++++++++++

- Add feature #15: section page size
- Add feature #66: add section
- Add page margins and page orientation properties on Section
- Major refactoring of oxml layer


0.5.3 (2014-05-10)
++++++++++++++++++

- Add feature #19: Run.underline property


0.5.2 (2014-05-06)
++++++++++++++++++

- Add feature #17: character style


0.5.1 (2014-04-02)
++++++++++++++++++

- Fix issue #23, `Document.add_picture()` raises ValueError when document
  contains VML drawing.


0.5.0 (2014-03-02)
++++++++++++++++++

- Add 20 tri-state properties on Run, including all-caps, double-strike,
  hidden, shadow, small-caps, and 15 others.


0.4.0 (2014-03-01)
++++++++++++++++++

- Advance from alpha to beta status.
- Add pure-python image header parsing; drop Pillow dependency


0.3.0a5 (2014-01-10)
++++++++++++++++++++++

- Hotfix: issue #4, Document.add_picture() fails on second and subsequent
  images.


0.3.0a4 (2014-01-07)
++++++++++++++++++++++

- Complete Python 3 support, tested on Python 3.3


0.3.0a3 (2014-01-06)
++++++++++++++++++++++

- Fix setup.py error on some Windows installs


0.3.0a1 (2014-01-05)
++++++++++++++++++++++

- Full object-oriented rewrite
- Feature-parity with prior version
- text: add paragraph, run, text, bold, italic
- table: add table, add row, add column
- styles: specify style for paragraph, table
- picture: add inline picture, auto-scaling
- breaks: add page break
- tests: full pytest and behave-based 2-layer test suite


0.3.0dev1 (2013-12-14)
++++++++++++++++++++++

- Round-trip .docx file, preserving all parts and relationships
- Load default "template" .docx on open with no filename
- Open from stream and save to stream (file-like object)
- Add paragraph at and of document
