"""Declarative document authoring from JSON/YAML specs.

Build complete, page-aware Word documents from plain Python dicts, JSON files,
or YAML files without writing imperative assembly loops::

    from power_docx.compose import from_spec, from_yaml, SpecError

    doc = from_spec({
        "properties": {"title": "Q4 Report", "author": "Analytics"},
        "page_setup": {"page_size": "letter", "margins": "1in"},
        "blocks": [
            {"type": "heading", "level": 1, "text": "Executive Summary"},
            {"type": "paragraph", "runs": ["Revenue grew ", {"text": "24%", "bold": True}, "."]},
            {"type": "table", "headers": ["Region", "Growth"], "rows": [["NA", "24%"]]},
        ],
    })
"""

from __future__ import annotations

from power_docx.compose.from_spec import from_json, from_spec, from_yaml
from power_docx.exceptions import SpecError

__all__ = [
    "SpecError",
    "from_json",
    "from_spec",
    "from_yaml",
]
