"""Stress test 05 (Phase 5): declarative from_spec and from_yaml with safe=True confinement."""

from __future__ import annotations

import tempfile
from pathlib import Path

from _util import ensure_repo_on_path, make_png_bytes, save_standalone

ensure_repo_on_path()

from power_docx.compose import from_spec, from_yaml  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402


def build() -> DocumentObject:
    with tempfile.TemporaryDirectory(prefix="power_docx_stress05_") as td:
        work = Path(td)
        (work / "figure.png").write_bytes(make_png_bytes(900, 340))

        # 1. Verify YAML loading with safe=True and variable interpolation
        yaml_path = work / "mini.yaml"
        yaml_path.write_text(
            "\n".join(
                [
                    "properties:",
                    "  title: 'YAML Smoke {{tag}}'",
                    "pagination_defaults: true",
                    "lint: raise",
                    "blocks:",
                    "  - type: heading",
                    "    level: 1",
                    "    text: 'YAML Section {{tag}}'",
                    "  - type: paragraph",
                    "    text: 'Loaded cleanly via from_yaml(safe=True).'",
                ]
            ),
            encoding="utf-8",
        )
        yaml_doc = from_yaml(yaml_path, safe=True, base_dir=work, vars={"tag": "v2"})
        assert yaml_doc.core_properties.title == "YAML Smoke v2"

        # 2. Build full multi-section declarative document via from_spec
        doc = from_spec(
            {
                "properties": {
                    "title": "Stress 05 — Declarative Spec ({{env}})",
                    "author": "Compose Stress Harness",
                },
                "design": {
                    "preset": "modern_light",
                    "overrides": {"palette.primary": "#1D4ED8"},
                },
                "styles": {
                    "CalloutNote": {
                        "base_style": "Normal",
                        "size": "10.5pt",
                        "italic": True,
                        "color": "#334155",
                        "space_after": "6pt",
                    }
                },
                "pagination_defaults": True,
                "lint": "raise",
                "sections": [
                    {
                        "page_setup": {"page_size": "letter", "margins": "1in"},
                        "header": {"text": "Stress 05 — {{env}}", "alignment": "right"},
                        "footer": {"text": "Declarative Spec Harness"},
                        "blocks": [
                            {"type": "heading", "level": 0, "text": "Declarative Spec Torture"},
                            {"type": "heading", "level": 1, "text": "1. Runs, Comments & Styles"},
                            {
                                "type": "paragraph",
                                "style": "Body",
                                "runs": [
                                    "Inline formatting with ",
                                    {"text": "bold", "bold": True},
                                    ", ",
                                    {"text": "italic", "italic": True},
                                    ", ",
                                    {
                                        "text": "{{metric}}",
                                        "bold": True,
                                        "color": "#0F766E",
                                        "comment": {
                                            "text": "Verified against source data.",
                                            "author": "Spec QA",
                                            "initials": "SQ",
                                        },
                                    },
                                    ".",
                                ],
                            },
                            {
                                "type": "paragraph",
                                "style": "CalloutNote",
                                "text": "Custom style created inline by from_spec().",
                            },
                            {"type": "paragraph", "style": "Quote", "text": "Pull quote sample."},
                            {
                                "type": "paragraph",
                                "style": "Code",
                                "text": "power-docx lint a.docx",
                            },
                            {
                                "type": "list",
                                "ordered": True,
                                "items": [
                                    "Top-level numbered item",
                                    {
                                        "text": "Parent item with nested children",
                                        "items": ["Child A", "Child B"],
                                    },
                                ],
                            },
                            {
                                "type": "table",
                                "style": "Table Grid",
                                "headers": ["Region", "Metric", "Status"],
                                "rows": [
                                    ["US-East", "{{metric}}", "Green"],
                                    [
                                        {"text": "Merged note across 2 cols", "col_span": 2},
                                        "OK",
                                    ],
                                ],
                                "col_ratios": [1.5, 1.5, 1.0],
                                "repeat_header": True,
                                "cant_split": True,
                            },
                            {
                                "type": "image",
                                "path": "figure.png",
                                "fit_to_width": True,
                                "max_height": "2.8in",
                                "caption": "Figure 1: Confined safe=True image.",
                            },
                        ],
                    },
                    {
                        "start_type": "new_page",
                        "page_setup": {
                            "page_size": "a4",
                            "orientation": "landscape",
                            "margins": "0.8in",
                        },
                        "link_headers_and_footers": False,
                        "header": {"text": "Landscape Appendix"},
                        "blocks": [
                            {"type": "heading", "level": 1, "text": "2. Landscape Appendix"},
                            {
                                "type": "paragraph",
                                "style": "Body",
                                "text": "Unlinked landscape section emitted from spec.",
                            },
                        ],
                    },
                ],
            },
            safe=True,
            base_dir=work,
            vars={"env": "CI", "metric": "99.98%"},
        )
    return doc


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
