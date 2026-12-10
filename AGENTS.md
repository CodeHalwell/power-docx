# AGENTS.md

Guidance for AI coding agents (Claude Code, Codex, and other harnesses that
read `AGENTS.md`) working in this repository. `CLAUDE.md` imports this file.

## What this project is

**power-docx** is the actively-maintained fork of
[`python-docx`](https://github.com/python-openxml/python-docx) by Steve Canny.
It is a pure-Python library for creating, reading, and updating Word 2007+
(`.docx`) files without needing Microsoft Word installed.

- Distributed on PyPI as **`power-docx`** but imported as **`import power_docx`**
  (the 2.0 release renamed the top-level package from `docx` to `power_docx` so
  it can be installed side-by-side with upstream `python-docx`). When migrating
  code, replace `docx` with `power_docx` in imports.
- Current version is defined in `src/power_docx/__init__.py` (`__version__`).
- Python 3.10+ supported (tested on 3.10–3.15). Runtime deps: `lxml`,
  `Pillow`, `typing_extensions`. The minimum versions in `pyproject.toml` are
  the oldest the suite passes on.

### Why the fork exists: a native agentic library

The goal (see `ROADMAP.md`) is that coding agents can **understand document
layout** — page geometry, the text column, styles, tables, pagination — and
therefore design and output better documents. The learnings come from
[`power-pptx`](https://github.com/CodeHalwell/power-pptx), whose headline was
space-aware authoring for slides. Because Word documents are flow layout, not
an absolute canvas, the docx equivalent is **page-aware authoring**, layered
the same way:

1. Measure text with font metrics before save (Phase 4) and estimate
   lines/pages.
2. Lint and auto-fix what slipped through — tables/images wider than the text
   column, broken style references, orphan headings (Phase 3).
3. Ship a bundled agent skill inside the package so `pip install power-docx`
   is enough for an agent to find the canonical guide (Phase 1), and support
   declarative JSON/YAML document specs (Phase 5).

## Repository layout

```
src/power_docx/        # the library (importable package)
  __init__.py          # public exports + __version__ + content-type -> Part map
  __main__.py          # top-level `power-docx` CLI dispatcher (`lint`, `review`, `skill`)
  api.py               # Document() factory entry point
  package.py           # OpcPackage graph
  document.py          # Document object
  layout.py            # PageSize, ContentBox, and page-aware geometry helpers
  lint.py              # Document linter (Document.lint/tidy) and SARIF/JSON output
  lint_cli.py          # `power-docx lint` CLI implementation
  audit.py             # Whole-document read-only audit() health check
  render.py            # Headless docx -> PDF -> PNG rendering & contact sheets
  review.py            # Review bundle builder & `power-docx review` CLI
  validation.py        # Public OOXML schema + round-trip validation API
  _schema.py           # Offline ECMA-376 WML/DML/OPC XSD & package integrity engine
  schemas/             # Bundled ECMA-376 XSDs (byte-identical to ref/xsd/)
  compose/             # Declarative authoring (from_spec, from_json, from_yaml)
  design/              # DesignTokens, token-to-style mapping, document recipes
  theme.py             # Reader/writer for word/theme/theme1.xml (colors + fonts)
  blkcntnr.py          # BlockItemContainer (paragraphs + tables in a story)
  section.py           # Section/Sections: page size, margins, headers/footers
  table.py             # Table, rows, columns, cells, merge, row pagination
  shape.py             # InlineShape
  comments.py          # Comments / Comment (post-fork additions)
  settings.py          # Settings
  styles/              # Styles, style objects, latent styles
  text/                # Paragraph, Run, Font, Hyperlink, breaks, tabs, fonts.py, measurement.py
  drawing/ dml/        # DrawingML (inline shapes, color, fills, lines)
  oxml/                # lxml-backed OOXML element classes (the XML layer)
  opc/                 # Open Packaging Conventions (zip/part/relationship plumbing)
  parts/               # package parts (document, styles, numbering, image, ...)
  enum/                # WD_* enumerations
  image/               # image characterization (PNG/JPEG/GIF/BMP/TIFF)
  skill/               # bundled coding-agent skill (SKILL.md + references/ + CLI)
  templates/           # default.docx used by Document()

examples/              # real_world/ (30-doc bank), starter_pack/, from_spec_report/, stress_test/
site/                  # Astro + TypeScript landing site (GitHub Pages root; docs/ nests under /docs/)
  src/snippets/        # Python shown on the site, executed by tests/test_site_snippets.py
  scripts/             # render_gallery.py: renders examples/real_world thumbnails
tests/                 # pytest unit & integration tests (tests/integration/ release gate)
features/              # Gherkin acceptance tests (run via behave)
docs/                  # Sphinx documentation (user/, dev/, api/) deployed under /docs/ on Pages
ref/                   # ISO/IEC 29500 spec PDFs + XSD schemas (reference material)
typings/               # type stubs (behave), used by pyright strict mode
pyright-ci.json        # scoped strict pyright config enforced in CI
```

`ref/` is reference material only — never imported. Packaged XSDs live under
`src/power_docx/schemas/` and must stay byte-identical to `ref/xsd/` (enforced
by `tests/test_validation.py`).

## Development workflows

Standard Python tooling — no exotic build steps. The repo uses `uv` (see the
`Makefile` and `uv.lock`), but plain `pip` works too.

```bash
# setup (editable install + test deps)
uv sync                 # or: pip install -e . && pip install -r requirements-test.txt

# tests — two layers
uv run pytest -q tests          # unit + integration + examples/stress_test gate
uv run behave --stop            # Gherkin acceptance tests under features/

# lint + type-check + docs
uv run ruff check src tests features examples site
uv run pyright -p pyright-ci.json  # CI-gated strict mode (all clean src/ + Phase 1-9 tests)
uv run sphinx-build -W --keep-going -b html docs docs/.build/html

# landing site (Node 22.12+)
cd site && npm ci && npm run build   # astro check + astro build -> site/dist
```

- pytest discovers test classes named `Test`/`Describe` and functions prefixed
  `it_`/`its_`/`they_`/`and_`/`but_` (see `[tool.pytest.ini_options]` in
  `pyproject.toml`). `filterwarnings = ["error"]` — warnings fail the suite.
- `behave` runs from the repo root; scratch output goes to `features/_scratch/`.

## CI gates (`.github/workflows/ci.yml`)

A PR must keep all of these green:

1. **test** — `pytest` (including `tests/integration/test_roundtrip_and_schema.py`
   and `tests/test_examples.py`) and `behave` across Python 3.10–3.15.
2. **quality** — `ruff check` over `src`, `tests`, `features`, `examples`, and `site`.
3. **typecheck** — `pyright -p pyright-ci.json` in strict mode (auto-includes
   every new module under `src/power_docx/` while tracking legacy upstream
   exclusions to burn down).
4. **docs** — `sphinx-build -W --keep-going -b html docs docs/.build/html`.
5. **site** — `npm run build` in `site/` (`astro check` in strict TypeScript, then
   `astro build`).
6. **minimum-deps** — `pytest` and `behave` on Python 3.10 against the oldest
   dependency versions declared in `pyproject.toml`. If you raise a floor
   there, raise the pins in this job (and `requirements.txt`) to match.
7. **package** — builds the sdist and wheel, runs `twine check --strict`, and
   smoke-tests the installed wheel.

`.github/workflows/pages.yml` publishes on pushes to `master`: the Astro site
at `https://codehalwell.github.io/power-docx/` and the Sphinx docs at
`https://codehalwell.github.io/power-docx/docs/`. If you change the public API
the site shows, update `site/src/snippets/` (executed by
`tests/test_site_snippets.py`) and the feature copy in `site/src/data/`. To
refresh gallery thumbnails after editing `examples/real_world`, run
`uv run python site/scripts/render_gallery.py [prefix ...]` (needs LibreOffice
and Poppler).

Releases are cut by `.github/workflows/release.yml` (PyPI trusted publishing on
a GitHub Release tagged `vX.Y.Z`); see "Releasing" in `CONTRIBUTING.md`.

## Conventions

- **Line length 100** (ruff config in `pyproject.toml`).
- **`known-first-party = ["power_docx"]`** for isort import ordering.
- **No raw EMU integers in API usage** — use `Inches(...)`, `Pt(...)`, `Cm(...)`,
  `Emu(...)` from `power_docx.shared`.
- **Commit message prefixes** (imperative summary, body wrapped at 72 chars):
  `fix:`, `feat:`, `rfctr:`, `docs:`, `build:`/`dev:`, `test:`. Reference issues
  with `refs #123` / `fixes #123`.
- **Every PR carries** its code, unit tests (mirroring the source module layout),
  behave features when user-visible, a `HISTORY.rst` entry under the
  `Unreleased` section, and doc updates if user-visible.

## When making changes

- Public API additions: add unit tests mirroring the source module layout, and
  an acceptance feature if the behavior is user-facing.
- Update `HISTORY.rst` (unreleased section) for any user-visible change.
- If you change the library's public usage surface, update the bundled skill
  under `src/power_docx/skill/` **and** refresh the mirror under
  `.claude/skills/power-docx/` (run
  `uv run power-docx-skill install .claude/skills/power-docx`). Both copies
  must stay byte-identical (enforced by `tests/test_skill.py`), and every
  Python code block in the skill is checked by `tests/test_skill_examples.py`.
- The version is the `__version__` string in `src/power_docx/__init__.py`
  (setuptools reads it dynamically).

## Useful references in-tree

- `README.md` — overview, install, example.
- `ROADMAP.md` — the phased plan (north star, out-of-scope list, Phase 0–9).
- `CONTRIBUTING.md` — dev environment, test layout, PR expectations, commit style.
- `HISTORY.rst` — changelog (`Unreleased` section on top).
- `docs/dev/analysis/` — per-feature OOXML analysis of the document model.
- `ref/` — the ISO/IEC 29500 specification and XSD schemas.
