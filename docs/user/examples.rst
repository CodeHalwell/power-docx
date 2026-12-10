.. _examples:

Examples and stress-test suite
==============================

The repository ships runnable, self-contained examples under ``examples/``
covering every ``power-docx`` workflow from a 30-document real-world showcase
bank to curated starter builders, declarative YAML reports, and a full Phase 2–8
torture suite. Every example is executed continuously in ``pytest``
(``tests/test_examples.py``) so it stays verified against every release.

Real-world showcase bank (``examples/real_world/``)
---------------------------------------------------

Thirty complete, domain-authentic Word documents backed by 20 distinct
:class:`~power_docx.design.DesignTokens` brand identities demonstrating the
entire ``power-docx`` feature surface — from crisp 1-page executive briefs and
resumes to a 65-account multi-page financial ledger, a US Legal contract, a
Tabloid 11"×17" landscape benchmark, declarative YAML specs, and a 7-page,
6-section full-capability compendium:

1. ``01_quarterly_board_report.py`` — ``report`` recipe, KPI card strip, TrueType
   bar chart, ``theme1.xml``, unlinked A4 landscape P&L appendix, and comments.
2. ``02_engineering_rfc.py`` — ``DesignTokens.from_seed(..., harmony="analogous")``,
   tab-stop metadata, architecture block diagram, merged alternatives matrix
   (``_Row.unique_cells``), and ``Code`` / ``Code Char`` styles.
3. ``03_commercial_invoice_and_sow.py`` — odd/even headers, tab-stop letterhead,
   nested milestone table inside a cell, merged subtotal/total rows, and
   border-based signature block.
4. ``04_security_audit_briefing.py`` — compact 1-page CISO risk briefing with 4×4
   risk heatmap, severity-shaded findings register, ``audit()``, and static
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
11. ``11_executive_one_pager.py`` — dense 1-page executive brief with KPI strip,
    horizontal bar chart, strategic milestones, and clickable hyperlinks.
12. ``12_modern_resume_cv.py`` — crisp 1-page modern technical CV with
    right-aligned date tab stops, section dividers, and clickable links.
13. ``13_press_release.py`` — formal 1-page newsroom wire press release with
    pull quote, media contact block, and ``###`` end mark.
14. ``14_purchase_order.py`` — 1-page commercial Purchase Order with 3-column
    Vendor/Ship-To/Bill-To grid, 10-SKU BOM table, and dual approval signatures.
15. ``15_saas_customer_qbr.py`` — 3-page SaaS QBR with dual-line adoption chart,
    RAG scorecard, review comment, and mutual action plan.
16. ``16_rfp_vendor_evaluation.py`` — Portrait summary + Letter Landscape
    weighted RFP scoring matrix, 3-year TCO comparison, and pros/cons cards.
17. ``17_api_developer_guide.py`` — 3-page REST API guide with architecture
    diagram, curl/JSON ``Code`` blocks, and 3 restarted numbered lists.
18. ``18_marketing_case_study.py`` — customer case study with metric banner,
    before/after table, testimonial pull quote, and impact bar chart.
19. ``19_quarterly_newsletter.py`` — magazine masthead banner, borderless 2-col
    feature layout with embedded visual card, and events schedule.
20. ``20_onboarding_checklist.py`` — 30/60/90-day engineering workbook with
    restarted setup steps, code commands, checklists, and 3-party sign-off.
21. ``21_master_services_agreement.py`` — **US Legal (8.5"×14")** contract with
    odd/even headers, Articles 1–8 + Exhibit A fee schedule, and 3 legal comments.
22. ``22_multi_page_financial_ledger.py`` — 3-page general ledger with 65
    departmental accounts and repeating ``<w:tblHeader/>`` rows across pages.
23. ``23_architecture_runbook.py`` — multi-region DR failover runbook exercising
    all four callout tones (``info``/``success``/``warning``/``danger``).
24. ``24_yaml_board_deck_brief.py`` — 100% declarative
    :func:`power_docx.compose.from_yaml` (``safe=True``) with ``callout``,
    ``divider``, ``url`` hyperlinks, ``styled: true`` tables, and landscape appendix.
25. ``25_product_catalog_sheet.py`` — visual hardware catalog embedding 6
    high-DPI PNG product cards inside table cells + volume pricing matrix.
26. ``26_annual_sustainability_report.py`` — ESG report combining 3 chart types
    and an unlinked A4 Landscape global facility ledger.
27. ``27_academic_thesis_chapter.py`` — A4 dissertation chapter with binding
    gutter, 1.45 spacing, first-line indents, pseudocode, figures, and citations.
28. ``28_merger_due_diligence_report.py`` — M&A Investment Committee report with
    synergy chart, Tabloid 11"×17" Landscape DCF spread, comments, and sign-off.
29. ``29_enterprise_training_manual.py`` — 5-page workshop manual with syllabus,
    3 modules, code labs, preset matrix, self-assessment quiz, and answer key.
30. ``30_full_capability_compendium.py`` — 7-page, 6-section compendium mixing
    Letter Portrait, A4 Landscape, US Legal Portrait (48-row multi-page table),
    Tabloid 11"×17" Landscape, and Continuous section breaks with live validation.

Build and validate all 30 documents::

    python examples/real_world/build_all.py                # write to _out/
    python examples/real_world/build_all.py 01 17 24 30    # build subset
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
(``https://codehalwell.github.io/power-docx/docs/``) via
``.github/workflows/pages.yml``, underneath the Astro landing site in
``site/`` (``https://codehalwell.github.io/power-docx/``). To build locally::

    pip install -e . sphinx furo
    sphinx-build -b html docs docs/.build/html
