# Declarative Authoring (`power_docx.compose`)

Build complete, page-aware `.docx` documents from a JSON/YAML spec dict using
`from_spec()`, `from_json()`, or `from_yaml()` — with `SpecError.path`
pinpointing mistakes, did-you-mean hints for typos, and `safe=True` confining
file paths to `base_dir` by default.

## 1. Build a document from a dict (`from_spec`)

```python
from power_docx import SpecError
from power_docx.compose import from_spec

spec = {
    "properties": {"title": "Quarterly Report — {{quarter}}", "author": "Analytics"},
    "page_setup": {"page_size": "letter", "margins": "1in"},
    "header": {"text": "Confidential", "alignment": "right"},
    "footer": {"text": "Internal Use Only", "page_numbers": True},
    "blocks": [
        {"type": "heading", "level": 1, "text": "Executive Summary"},
        {"type": "divider", "thickness_pt": 1.0},
        {
            "type": "callout",
            "title": "Headline",
            "tone": "success",
            "text": "ARR grew 24% YoY in {{quarter}}.",
        },
        {
            "type": "paragraph",
            "runs": [
                "Revenue grew ",
                {
                    "text": "24% YoY",
                    "bold": True,
                    "color": "#1B4F72",
                    "comment": {"text": "Verify Q4 ledger.", "author": "QA", "initials": "QA"},
                },
                " — see ",
                {"text": "Data Room", "url": "https://example.com/q4", "bold": True},
                ".",
            ],
        },
        {
            "type": "list",
            "ordered": True,
            "restart": True,
            "items": [
                "North America exceeded target",
                {"text": "EMEA highlights", "items": ["UK +18%", "DACH +22%"]},
            ],
        },
        {
            "type": "table",
            "styled": True,
            "headers": ["Region", "Growth", "Notes"],
            "rows": [["NA", "24%", "Above plan"], ["EMEA", "19%", "On plan"]],
            "col_ratios": [1, 1, 2],
            "col_alignments": ["left", "right", "left"],
            "cell_padding": {"x": "6pt", "y": "4pt"},
            "cant_split": True,
            "repeat_header": True,
        },
        {"type": "heading", "level": 1, "page_break_before": True, "text": "Appendix"},
        {"type": "paragraph", "text": "Appendix notes."},
    ],
    "pagination_defaults": True,
    "lint": "raise",
}

doc = from_spec(spec, vars={"quarter": "Q4 2026"}, safe=True, base_dir=".")
```

## 2. Multi-section documents and images

Replace top-level `blocks`/`page_setup` with `sections` for multi-section
layouts (portrait + landscape, continuous breaks, per-section headers):

```python
from power_docx.compose import from_spec

doc = from_spec(
    {
        "sections": [
            {
                "page_size": "letter",
                "margins": {"all": "1in"},
                "header": "Main Report",
                "blocks": [
                    {"type": "heading", "level": 1, "text": "Overview"},
                    {"type": "image", "path": "chart.png", "caption": "Figure 1"},
                ],
            },
            {
                "start_type": "new_page",
                "page_size": "a4",
                "orientation": "landscape",
                "header": "Wide Appendix",
                "blocks": [
                    {
                        "type": "table",
                        "headers": ["Metric", "Q1", "Q2", "Q3", "Q4"],
                        "rows": [["Revenue", "1.0M", "1.2M", "1.5M", "1.8M"]],
                        "col_ratios": [2, 1, 1, 1, 1],
                    }
                ],
            },
        ]
    },
    base_dir="assets",
    safe=True,
)
```

## 3. Load JSON or YAML specs (`from_json`, `from_yaml`)

`from_yaml` requires optional `PyYAML` (`pip install power-docx[yaml]`):

```python
from power_docx.compose import from_json, from_yaml

doc_from_json = from_json("report.json", vars={"quarter": "Q4"}, safe=True)
doc_from_yaml = from_yaml("report.yaml", vars={"quarter": "Q4"}, safe=True)
```

## 4. Safety and error recovery

- **`safe=True` (default)**: every `template` and image `path` is resolved
  (including symlinks) and rejected if it escapes `base_dir`. `from_yaml` also
  rejects YAML aliases (`*name`) in safe mode.
- **`SpecError.path`**: every validation error raises `SpecError` (a
  `ValueError` subclass) with `.path` naming the exact key (for example
  `"sections[1].blocks[0].col_ratios"`) and `did you mean '...'?` hints for
  misspelled keys, block types, enum names, and template variables.
- **Built-in quality gates**: add `"tidy": true` and `"lint": "raise"` (or
  `"warn"`) to auto-fix safe layout issues and block error-severity specs.
