"""06 — Product Launch Playbook (100% declarative compose.from_spec + safe=True + {{vars}})."""

from __future__ import annotations

import tempfile
from pathlib import Path

from _brands import LAUNCH_COBALT
from _common import (
    ensure_repo_on_path,
    finalize_and_validate,
    make_architecture_diagram_png,
    save_standalone,
)

ensure_repo_on_path()

from power_docx.compose import from_spec  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402


def build() -> DocumentObject:
    with tempfile.TemporaryDirectory(prefix="power_docx_launch_") as td:
        work = Path(td)
        banner_bytes = make_architecture_diagram_png(
            ["Preview Beta", "Partner Enablement", "GA Launch Day", "Enterprise Expansion"],
            tokens=LAUNCH_COBALT,
            width=1100,
            height=280,
        )
        (work / "launch_roadmap.png").write_bytes(banner_bytes)

        doc = from_spec(
            {
                "properties": {
                    "title": "{{product}} {{version}} — Go-To-Market Launch Playbook",
                    "author": "Product Marketing & Field Enablement",
                    "subject": "Tier-1 Launch Readiness",
                },
                "design": {
                    "preset": "modern_light",
                    "overrides": {
                        "palette.primary": "#1D4ED8",
                        "palette.secondary": "#0F766E",
                        "palette.accent": "#0284C7",
                    },
                },
                "styles": {
                    "FieldTip": {
                        "base_style": "Normal",
                        "size": "10pt",
                        "italic": True,
                        "color": "#0F766E",
                        "space_before": "4pt",
                        "space_after": "8pt",
                    }
                },
                "pagination_defaults": True,
                "lint": "raise",
                "sections": [
                    {
                        "page_setup": {"page_size": "letter", "margins": "0.95in"},
                        "different_first_page_header_footer": True,
                        "header": {
                            "text": "{{product}} {{version}} — Field Launch Playbook",
                            "alignment": "right",
                        },
                        "footer": {"text": "Confidential — Sales & Partner Enablement"},
                        "blocks": [
                            {"type": "heading", "level": 0, "text": "{{product}} {{version}}"},
                            {
                                "type": "paragraph",
                                "style": "Subtitle",
                                "text": (
                                    "Tier-1 Global Go-To-Market Playbook — Launch Date: {{date}}"
                                ),
                            },
                            {
                                "type": "heading",
                                "level": 1,
                                "text": "1. Positioning & Core Message",
                            },
                            {
                                "type": "paragraph",
                                "style": "Body",
                                "runs": [
                                    "{{product}} {{version}} empowers enterprise engineering teams "
                                    "to automate regulated Word deliverables with ",
                                    {
                                        "text": "zero manual formatting cleanup",
                                        "bold": True,
                                        "color": "#1D4ED8",
                                        "comment": {
                                            "text": "Approved by Brand & Legal on Nov 25.",
                                            "author": "PMM Lead",
                                            "initials": "PM",
                                        },
                                    },
                                    " and built-in ISO/IEC 29500 XSD validation.",
                                ],
                            },
                            {
                                "type": "paragraph",
                                "style": "Quote",
                                "text": "One declarative spec produces board-ready Word reports, "
                                "visual review bundles, and CI quality gates in seconds.",
                            },
                            {
                                "type": "paragraph",
                                "style": "FieldTip",
                                "text": "Field Tip: Lead customer demos with the 30-second YAML "
                                "spec → validated .docx workflow before diving into low-level XML.",
                            },
                            {
                                "type": "heading",
                                "level": 1,
                                "text": "2. Launch Phases & Milestones",
                            },
                            {
                                "type": "image",
                                "path": "launch_roadmap.png",
                                "fit_to_width": True,
                                "max_height": "2.2in",
                                "caption": "Figure 1: Four-stage global launch sequence.",
                            },
                            {
                                "type": "table",
                                "style": "Table Grid",
                                "headers": ["Workstream", "Deliverable", "Owner", "Target"],
                                "rows": [
                                    [
                                        "Product",
                                        "GA package & bundled agent skill",
                                        "Core Eng",
                                        "T-7d",
                                    ],
                                    [
                                        "Enablement",
                                        "Starter pack & live demo scripts",
                                        "PMM",
                                        "T-5d",
                                    ],
                                    [
                                        {
                                            "text": "Joint Launch Readiness Gate (Exec Sign-Off)",
                                            "col_span": 2,
                                        },
                                        "Launch Council",
                                        "T-2d",
                                    ],
                                    [
                                        "Field",
                                        "Global customer webinar & press kit",
                                        "Comms",
                                        "{{date}}",
                                    ],
                                ],
                                "col_ratios": [1.2, 2.4, 1.3, 0.9],
                                "repeat_header": True,
                                "cant_split": True,
                            },
                            {
                                "type": "heading",
                                "level": 1,
                                "text": "3. Field Enablement Checklist",
                            },
                            {
                                "type": "list",
                                "ordered": True,
                                "items": [
                                    "Install latest release and bundled coding-agent skill.",
                                    {
                                        "text": "Run automated verification on every customer POC:",
                                        "items": [
                                            "Execute power-docx lint --format sarif.",
                                            (
                                                "Generate visual sign-off folder via "
                                                "power-docx review."
                                            ),
                                        ],
                                    },
                                    (
                                        "Capture win stories in the GTM knowledge base "
                                        "within 48 hours."
                                    ),
                                ],
                            },
                            {
                                "type": "paragraph",
                                "style": "Code",
                                "text": (
                                    "power-docx review customer_poc.yaml --out-dir ./poc-review"
                                ),
                            },
                        ],
                    },
                    {
                        "start_type": "new_page",
                        "page_setup": {
                            "page_size": "letter",
                            "orientation": "landscape",
                            "margins": "0.85in",
                        },
                        "link_headers_and_footers": False,
                        "header": {
                            "text": "{{product}} {{version}} — Competitive Battlecard (Landscape)",
                            "alignment": "right",
                        },
                        "footer": {
                            "text": "Internal Sales Use Only — Do Not Distribute Externally"
                        },
                        "blocks": [
                            {
                                "type": "heading",
                                "level": 1,
                                "text": "Appendix: Competitive Capability Matrix",
                            },
                            {
                                "type": "table",
                                "style": "Table Grid",
                                "headers": [
                                    "Capability",
                                    "{{product}} {{version}}",
                                    "Legacy Wrapper",
                                    "Manual Template Copy",
                                    "Customer Impact",
                                ],
                                "rows": [
                                    [
                                        "Page-Aware Geometry",
                                        "Built-in ContentBox",
                                        "Manual EMUs",
                                        "Manual",
                                        "Zero column overflow",
                                    ],
                                    [
                                        "Declarative Specs",
                                        "JSON/YAML safe=True",
                                        "None",
                                        "None",
                                        "5x faster report iteration",
                                    ],
                                    [
                                        "Offline OOXML XSD Gate",
                                        "30 bundled schemas",
                                        "None",
                                        "None",
                                        "Eliminates Word repair prompts",
                                    ],
                                    [
                                        "Visual Review Loop",
                                        "CLI contact sheets + audit",
                                        "None",
                                        "Manual PDF",
                                        "Automated QA sign-off",
                                    ],
                                ],
                                "col_ratios": [1.5, 1.6, 1.2, 1.3, 1.8],
                                "repeat_header": True,
                                "cant_split": True,
                            },
                        ],
                    },
                ],
            },
            safe=True,
            base_dir=work,
            vars={"product": "Atlas DocEngine", "version": "v2.8", "date": "2026-12-15"},
        )

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
