.. _examples:

Examples and stress-test suite
==============================

The repository ships runnable, self-contained examples under ``examples/``
covering every ``power-docx`` workflow from curated starter documents to
declarative YAML reports and a full Phase 2–8 torture suite. Every example is
executed continuously in ``pytest`` (``tests/test_examples.py``) so it stays
verified against every release.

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
