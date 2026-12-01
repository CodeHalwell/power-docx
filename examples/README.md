# power-docx examples

Runnable, self-contained examples demonstrating `power-docx`'s page-aware
authoring, declarative specs, design tokens, linting, headless rendering, and
OOXML XSD validation workflows. Every example runs directly from a source
checkout or installed package and is verified continuously by `pytest`
(`tests/test_examples.py`).

## Directory overview

| Directory | What it demonstrates | Quick run |
|---|---|---|
| [`real_world/`](real_world/) | **30-document showcase bank** (`01`–`30`) spanning 1-page briefs to 8-page compendia across finance, engineering RFCs, legal MSAs, cybersecurity, clinical protocols, declarative JSON/YAML specs, product catalogs, academic theses, M&A due diligence, training manuals, and multilingual handbooks — with 20 distinct `DesignTokens` brand identities and full XSD + round-trip + visual PNG QA. | `python examples/real_world/build_all.py` |
| [`starter_pack/`](starter_pack/) | Three curated `DesignTokens` sets (`modern`, `classic`, `editorial`) plus ready-to-copy `memo`, `report`, and `letter` builders and a preview generator. | `python examples/starter_pack/build_preview.py` |
| [`from_spec_report/`](from_spec_report/) | Data-driven quarterly report generated declaratively from a YAML specification (`report_spec.yaml`) with `{{var}}` interpolation, portrait + landscape sections, repeating-header tables, embedded images, and `safe=True`. | `python examples/from_spec_report/generate_report.py` |
| [`stress_test/`](stress_test/) | Bug-surfacing torture suite exercising every Phase 2–8 API surface through a 5-check harness (`build`, `lint`, `round-trip`, `reopen`, and ISO/IEC 29500 XSD `schema`). | `python examples/stress_test/_harness.py` |

## Requirements

- Core examples need only `power-docx` (`lxml`, `Pillow`, `typing_extensions`).
- `from_spec_report/` uses YAML (`pip install "power-docx[yaml]"` / `PyYAML`).
- Optional visual rendering (`--render` in `stress_test/_harness.py`) uses
  LibreOffice (`soffice`) and Poppler (`pdftoppm`) or `pypdfium2`.
