"""06 — Product Launch Playbook (100% declarative compose.from_spec + styled tables + callouts)."""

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
            [
                ("Preview Beta", "30 design partners\nTelemetry active"),
                ("Partner Enablement", "Starter pack & SE\ncertification labs"),
                ("GA Launch Day", "Global press release\n& live webinar"),
                ("Enterprise Scale", "Dedicated SSO & CI\ncompliance gates"),
            ],
            tokens=LAUNCH_COBALT,
            title="Atlas DocEngine v2.8 — Global Launch Sequence",
            width=1120,
            height=290,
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
                        "typography.title.size": "21pt",
                        "typography.heading_1.size": "14pt",
                        "typography.heading_1.space_before": "10pt",
                        "typography.heading_1.space_after": "4pt",
                        "typography.body.size": "9.5pt",
                        "typography.body.space_after": "4pt",
                    },
                },
                "pagination_defaults": True,
                "lint": "raise",
                "sections": [
                    {
                        "page_setup": {"page_size": "letter", "margins": "0.75in"},
                        "different_first_page_header_footer": True,
                        "header": {
                            "text": "{{product}} {{version}} — Field Launch Playbook",
                            "alignment": "right",
                        },
                        "first_page_footer": {
                            "text": "Confidential — Sales & Partner Enablement",
                            "page_numbers": True,
                        },
                        "footer": {
                            "text": "Confidential — Sales & Partner Enablement",
                            "page_numbers": True,
                        },
                        "blocks": [
                            {"type": "heading", "level": 0, "text": "{{product}} {{version}}"},
                            {
                                "type": "paragraph",
                                "style": "Subtitle",
                                "space_after": "4pt",
                                "text": (
                                    "Tier-1 Global Go-To-Market Playbook — Launch Date: {{date}}"
                                ),
                            },
                            {"type": "divider", "thickness_pt": 1.0, "space_after": "4pt"},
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
                                    " and built-in ISO/IEC 29500 XSD validation. Full assets live "
                                    "in the ",
                                    {
                                        "text": "GTM Launch Portal",
                                        "url": "https://gtm.atlas-docengine.example/v2.8",
                                        "bold": True,
                                    },
                                    ".",
                                ],
                            },
                            {
                                "type": "callout",
                                "title": "Field Demo Hook",
                                "tone": "info",
                                "font_size": "9.5pt",
                                "text": (
                                    "Lead customer demos with the 30-second YAML spec -> validated "
                                    ".docx -> visual review contact sheet workflow before diving "
                                    "into OOXML internals."
                                ),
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
                                "max_height": "1.85in",
                                "alignment": "center",
                                "caption": "Figure 1: Four-stage global launch sequence.",
                            },
                            {
                                "type": "table",
                                "styled": True,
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
                                "col_ratios": [1.1, 2.6, 1.2, 0.9],
                                "col_alignments": ["left", "left", "left", "right"],
                                "cell_padding": {"x": "5pt", "y": "3pt"},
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
                                            "Generate visual sign-off via power-docx review.",
                                        ],
                                    },
                                    "Capture win stories in the GTM wiki within 48 hours.",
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
                            "margins": "0.8in",
                        },
                        "link_headers_and_footers": False,
                        "header": {
                            "text": "{{product}} {{version}} — Competitive Battlecard (Landscape)",
                            "alignment": "right",
                        },
                        "footer": {
                            "text": "Internal Sales Use Only — Do Not Distribute Externally",
                            "page_numbers": True,
                        },
                        "blocks": [
                            {
                                "type": "heading",
                                "level": 1,
                                "text": "Appendix: Competitive Capability Battlecard",
                            },
                            {
                                "type": "paragraph",
                                "style": "Body",
                                "text": (
                                    "Use this matrix during technical discovery to contrast "
                                    "{{product}} {{version}} against legacy XML wrappers and "
                                    "manual document assembly workflows."
                                ),
                            },
                            {
                                "type": "table",
                                "styled": True,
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
                                    [
                                        "Design Tokens & Theme",
                                        "theme1.xml + 1-call styles",
                                        "Raw XML hacks",
                                        "Inconsistent",
                                        "Guaranteed brand fidelity",
                                    ],
                                ],
                                "col_ratios": [1.5, 1.6, 1.2, 1.3, 1.8],
                                "cell_padding": {"x": "6pt", "y": "4pt"},
                            },
                            {
                                "type": "heading",
                                "level": 2,
                                "text": "Top Discovery Objections & Responses",
                            },
                            {
                                "type": "callout",
                                "title": "Objection — 'Can we keep our existing Word templates?'",
                                "tone": "success",
                                "text": (
                                    "Yes. Pass template: 'corporate_letterhead.docx' in any "
                                    "JSON/YAML spec to preserve corporate macros, headers, and "
                                    "brand styles while automating tables, charts, and XSD checks."
                                ),
                            },
                            {
                                "type": "callout",
                                "title": "Objection — 'Does validation require internet access?'",
                                "tone": "info",
                                "text": (
                                    "No. All 30 ECMA-376 WML, DrawingML, and OPC XSD schemas ship "
                                    "offline inside the wheel—ideal for air-gapped financial and "
                                    "healthcare environments."
                                ),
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
