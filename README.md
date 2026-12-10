![power-docx — Page-Aware Word Documents from Python](https://raw.githubusercontent.com/CodeHalwell/power-docx/master/docs/_static/img/power-docx-banner.jpg)

# power-docx

**Word documents from Python — a native agentic library.**

*power-docx* is the actively-maintained fork of
[`python-docx`](https://github.com/python-openxml/python-docx) by Steve Canny.
It is a pure-Python library for creating, reading, and updating Microsoft Word
2007+ (`.docx`) files without needing Microsoft Word installed.

- Distributed on PyPI as **`power-docx`** and imported as **`import power_docx`**
  (installs side-by-side with upstream `python-docx`; when migrating code,
  replace `docx` with `power_docx` in imports).
- Supports **Python 3.10–3.15**. Runtime dependencies: `lxml`, `Pillow`,
  `typing_extensions` (optional `PyYAML` extra `power-docx[yaml]` for YAML specs
  and tokens).
- Built for **page-aware authoring** — the [`power-pptx`](https://github.com/CodeHalwell/power-pptx)
  agentic workflow applied to Word flow layout (see [ROADMAP.md](https://github.com/CodeHalwell/power-docx/blob/master/ROADMAP.md)).

## What's included

- **Page-aware geometry (`power_docx.layout`)** — `PageSize` presets,
  `ContentBox`, `doc.content_width`, column-safe `add_picture(..., fit_to_width=True)`,
  column-fitted tables (`col_ratios`, `col_widths`, `fit_to_width`), and
  orientation/header-footer section helpers.
- **Lint, tidy, and audit (`power_docx.lint`, `power_docx.audit`)** —
  `doc.lint()` (human summary, JSON, SARIF 2.1.0), `doc.tidy()` safe auto-fixes,
  `doc.audit()`, `doc.lint_on_save`, and the `power-docx lint` CLI.
- **Font metrics & pagination (`power_docx.text.fonts`, `power_docx.text.measurement`)** —
  font registry (`register_font_dir`, `POWER_DOCX_FONT_DIRS`), `measure_text()`,
  `TextFitter`, read-only `estimate_lines()` / `estimate_pages()`, and
  pagination defaults (`keep_with_next`, `widow_control`, `cant_split`, `is_header`).
- **Declarative authoring (`power_docx.compose`)** — `from_spec()`,
  `from_json()`, and `from_yaml()` with `SpecError.path` + did-you-mean hints,
  `{{var}}` interpolation, and `safe=True` path confinement.
- **Design layer & themes (`power_docx.design`, `power_docx.theme`)** —
  `DesignTokens` (presets, dict/JSON/YAML, seed color harmonies, WCAG contrast
  and color-blindness checks), token-to-style mapping, `word/theme/theme1.xml`
  reader/writer, and lint-clean `report`, `memo`, `letter`, and `article` recipes.
- **Headless rendering & review bundles (`power_docx.render`, `power_docx.review`)** —
  optional LibreOffice + Poppler/`pypdfium2` page rendering, Pillow contact
  sheets, and `power-docx review` visual/static audit bundles.
- **Offline OOXML XSD validation (`power_docx.validation`)** — bundled
  ISO/IEC 29500 WML/DML/OPC schemas, Word repair-trigger package checks, and
  save → reopen → save round-trip fidelity via `doc.validate()`.
- **Bundled coding-agent skill (`power_docx.skill`)** — `SKILL.md` + 14 topic
  guides shipped inside the wheel (`power-docx-skill install`).

## Installation

```bash
pip install power-docx
# Optional YAML support for compose.from_yaml / DesignTokens.from_yaml:
pip install "power-docx[yaml]"
```

Install the bundled coding-agent skill (Claude Code / Agent Skills) into
`~/.claude/skills/power-docx`:

```bash
power-docx-skill install
# or: python -m power_docx.skill install
```

## Quick example

```python
from power_docx import Document, PageSize
from power_docx.shared import Inches

doc = Document()
doc.sections[0].set_page_size(PageSize.LETTER).set_margins(all=Inches(1.0))

doc.add_heading("Quarterly Summary", level=1, keep_with_next=True)
doc.add_paragraph("It was a dark and stormy night.")

tbl = doc.add_table(rows=2, cols=2, style="Table Grid", col_ratios=[1, 2])
tbl.cell(0, 0).text = "Metric"
tbl.cell(0, 1).text = "Notes"
tbl.cell(1, 0).text = "Uptime"
tbl.cell(1, 1).text = "99.98% across all regions"

assert doc.validate().is_valid          # offline XSD + round-trip + lint
doc.save("quarterly-summary.docx")
```

## CLI & Examples

```bash
power-docx lint report.docx --format sarif       # lint in CI (0 clean / 1 issues / 2 error)
power-docx review report.docx --out-dir ./out    # render pages + contact sheets + audit bundle
python examples/real_world/build_all.py          # build & validate all 30 real-world showcases
python examples/starter_pack/build_preview.py    # build memo/report/letter starter previews
python examples/from_spec_report/generate_report.py  # YAML spec -> validated .docx report
python examples/stress_test/_harness.py          # run the Phase 2–8 stress-test suite
```

See [`examples/`](https://github.com/CodeHalwell/power-docx/tree/master/examples) for complete runnable scripts and the
[power-docx documentation](https://codehalwell.github.io/power-docx/docs/) (hosted on
GitHub Pages, alongside the [project site](https://codehalwell.github.io/power-docx/)
and its gallery of rendered examples) for full user guides and API reference.
