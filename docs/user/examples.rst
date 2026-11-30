.. _examples:

Examples and stress-test suite
==============================

The repository ships runnable, self-contained examples under ``examples/``
covering every ``power-docx`` workflow from a 10-document real-world showcase
bank to curated starter builders, declarative YAML reports, and a full Phase 2–8
torture suite. Every example is executed continuously in ``pytest``
(``tests/test_examples.py``) so it stays verified against every release.

Real-world showcase bank (``examples/real_world/``)
---------------------------------------------------

Ten complete, domain-authentic Word documents with ten distinct
:class:`~power_docx.design.DesignTokens` brand identities demonstrating the
entire ``power-docx`` feature surface end-to-end:

1. ``01_quarterly_board_report.py`` — ``report`` recipe, KPI card strip, Pillow
   bar chart, ``theme1.xml``, unlinked A4 landscape P&L appendix, and comments.
2. ``02_engineering_rfc.py`` — ``DesignTokens.from_seed(..., harmony="analogous")``,
   tab-stop metadata, architecture block diagram, merged alternatives matrix,
   and ``Code`` / ``Code Char`` styles.
3. ``03_commercial_invoice_and_sow.py`` — odd/even headers, tab-stop letterhead,
   nested milestone table inside a cell, merged subtotal/total rows, and
   signature block.
4. ``04_security_audit_briefing.py`` — CISO risk briefing with 4×4 Pillow risk
   heatmap, severity-shaded findings register, ``audit()``, and static
   ``doc.review(..., render=False)`` verification.
5. ``05_research_whitepaper.py`` — ``article`` recipe, editorial serif styling,
   continuous section break, dual-line chart, hanging-indent bibliography, and
   ``measure_text()`` / ``estimate_pages()``.
6. ``06_product_launch_playbook.py`` — 100% declarative
   :func:`power_docx.compose.from_spec` (``safe=True``), ``{{var}}``
   interpolation, custom styles, nested lists, spanned tables, and landscape
   battlecard.
7. ``07_clinical_trial_protocol.py`` — ISO A4 + 0.25in binding gutter, running
   header tables, multi-level merged Schedule of Assessments matrix, SAE
   workflow diagram, and ``lint_on_save = "raise"``.
8. ``08_executive_offer_letter.py`` — ``letter`` recipe on ``PageSize.EXECUTIVE``
   stationery, compensation & equity schedule table, and dual signatures.
9. ``09_incident_postmortem_memo.py`` — ``memo`` recipe, latency-spike chart,
   exact ``col_widths`` UTC timeline, multi-run comment, and ``doc.tidy()``.
10. ``10_multilingual_global_handbook.py`` — Unicode/CJK/accented text
    (EN/FR/DE/ES/JA/ZH/KO), ``TextFitter`` / ``truncate_text``, three mixed
    orientations (Portrait → A4 Landscape → Portrait), and
    ``iter_inner_content()``.

Build and validate all 10 documents::

    python examples/real_world/build_all.py                # write to _out/
    python examples/real_world/build_all.py 01 06 10       # build subset
    python examples/real_world/build_all.py --review       # also emit review bundles

Starter pack (``examples/starter_pack/``)
-----------------------------------------

Ready-to-copy builders for common business documents paired with three curated
:class:`~power_docx.design.DesignTokens` sets (``MODERN_TOKENS``,
``CLASSIC_TOKENS``, and ``EDITORIAL_TOKENS``):

- ``examples/starter_pack/memo.py`` — internal memorandum with metadata grid,
  callout summary, sections, and action items.
- ``examples/starter_pack/report.py`` — multi-section operations report with
  KPI table, column-safe chart figure, review comment, and unlinked landscape
  appendix.
- ``examples/starter_pack/letter.py`` — formal business letter with letterhead,
  inside address, body, and signature block.
- ``examples/starter_pack/build_preview.py`` — generates all 9 combinations
  (3 document types × 3 token sets) into ``examples/starter_pack/_out/`` and
  verifies every file with :func:`~power_docx.validate_document`.

Run from a repository checkout::

    python examples/starter_pack/build_preview.py

Declarative ``from_spec`` report (``examples/from_spec_report/``)
-----------------------------------------------------------------

Demonstrates data-driven document generation from a YAML specification
(``report_spec.yaml``) using :func:`power_docx.compose.from_yaml` with
``safe=True`` path confinement, ``{{var}}`` template substitution, design
tokens, portrait + landscape sections, repeating-header tables, embedded
figures, and built-in lint + XSD validation::

    python examples/from_spec_report/generate_report.py
    python examples/from_spec_report/generate_report.py --quarter "Q1 2027" --revenue "$52.4M"

Stress-test suite (``examples/stress_test/``)
---------------------------------------------

Mirrors ``examples/stress_test/`` in ``power-pptx``: eight standalone scripts
(``01_layout_and_sections_torture.py`` through ``99_kitchen_sink.py``)
exercising every Phase 2–8 API surface, orchestrated by ``_harness.py`` across
five independent checks:

1. **build** — script constructs its :class:`~power_docx.document.Document`
   without error.
2. **lint** — :meth:`Document.lint` reports zero error-severity issues.
3. **round-trip** — save → reopen → save produces zero semantic diffs via
   :func:`~power_docx.validation.roundtrip_changes`.
4. **reopen** — the serialized ``.docx`` reopens cleanly.
5. **schema** — every XML part and relationship validates against the bundled
   ISO/IEC 29500 (ECMA-376) XSDs via
   :func:`~power_docx.validation.iter_schema_violations`.

Run all or selected stress scripts::

    python examples/stress_test/_harness.py            # run all 8 scripts
    python examples/stress_test/_harness.py 02 06      # run matching prefixes
    python examples/stress_test/_harness.py --render   # also render page 1 via LibreOffice

Building and hosting the documentation
--------------------------------------

The documentation is built with Sphinx (using the ``furo`` theme, with
automatic fallback to ``alabaster``) and published to **GitHub Pages**
(``https://codehalwell.github.io/power-docx/``) via
``.github/workflows/pages.yml``. To build locally::

    pip install -e . sphinx furo
    sphinx-build -b html docs docs/.build/html
