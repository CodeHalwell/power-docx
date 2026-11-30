# Stress-test suite

An aggressive set of `.docx` generators built to **surface library bugs** by
exercising the entire Phase 2–8 API surface — page sizes and multi-section
orientation switches, complex tables with spans/nesting/repeating headers,
column-safe images, linter auto-fix & audit, font metrics and multilingual
line/page estimation, declarative `from_spec` / `from_yaml`, design tokens and
`theme1.xml` editing, visual/static review bundles, and an end-to-end kitchen
sink document.

Mirrors `examples/stress_test/` in [`power-pptx`](https://github.com/CodeHalwell/power-pptx).

## Running

```bash
python examples/stress_test/_harness.py            # build + check every document
python examples/stress_test/_harness.py 02 06      # only matching scripts
python examples/stress_test/_harness.py --render   # also render page 1 via LibreOffice
```

Each script also runs standalone (`python examples/stress_test/01_*.py`) and
writes its `.docx` into `examples/stress_test/_out/`.

## What the harness checks

Every script exposes `build() -> Document` and is run through five independent
checks (failures are recorded rather than short-circuited so one run surfaces
every issue):

1. **build** — `build()` runs without raising.
2. **lint** — `doc.lint()` reports zero error-severity issues.
3. **round-trip** — save → reopen → save yields zero semantic diffs via
   `power_docx.validation.roundtrip_changes()`.
4. **reopen** — the saved `.docx` reopens cleanly in `power_docx.Document`.
5. **schema** — every XML part and package relationship validates against the
   bundled ISO/IEC 29500 (ECMA-376) XSDs via
   `power_docx.validation.iter_schema_violations()`.

## Scripts

| Script | Phase(s) covered |
|---|---|
| `01_layout_and_sections_torture.py` | Phase 2 — `PageSize` presets, margins, gutter, portrait/landscape/continuous sections, unlinked headers & footers |
| `02_tables_and_images_torture.py` | Phases 2 & 4 — `col_ratios`, `col_widths`, `fit_to_width`, horizontal/vertical cell merges, nested tables, `is_header`/`cant_split`, column-safe PNG/JPEG images & `InlineShape.fit_to()` |
| `03_lint_tidy_audit_torture.py` | Phase 3 — deliberate layout/heading/pagination defects caught by `lint()`, cleaned by `tidy()`, serialized to JSON/SARIF & `audit()` |
| `04_measurement_and_pagination_torture.py` | Phase 4 — `measure_text`, `TextFitter`, `estimate_lines`, `estimate_pages`, multilingual/CJK/URL wrapping, pagination controls |
| `05_compose_from_spec_torture.py` | Phase 5 — `from_spec` + `from_yaml`, `{{var}}` interpolation, `safe=True`, custom styles, nested lists, spanned tables, images, comments |
| `06_design_tokens_and_themes_torture.py` | Phase 6 — presets, all 4 seed harmonies, WCAG contrast & CVD checks, `theme1.xml`, and all 4 document recipes |
| `07_review_and_validation_torture.py` | Phases 7 & 8 — `doc.validate()`, `assert_schema_valid()`, `roundtrip_changes()`, and `doc.review(..., render=False)` bundle verification |
| `99_kitchen_sink.py` | Phases 2–8 combined — single end-to-end showcase combining every feature surface |
