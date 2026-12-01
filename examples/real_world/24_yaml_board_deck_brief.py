"""24 — Declarative YAML Board Brief (from_yaml + safe=True + styled tables + callouts)."""

from __future__ import annotations

import tempfile
from pathlib import Path

from _brands import BOARD_NAVY
from _common import (
    ensure_repo_on_path,
    finalize_and_validate,
    make_bar_chart_png,
    make_dual_line_chart_png,
    save_standalone,
)

ensure_repo_on_path()

from power_docx.compose import from_yaml  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402

YAML_SPEC = """\
properties:
  title: "{{company}} — FY2027 Annual Operating Plan Brief"
  author: "Office of Strategic Finance"
  subject: "Board of Directors Annual Plan"

design:
  preset: corporate_navy
  overrides:
    palette.primary: "#1B365D"
    palette.accent: "#0B7A57"

pagination_defaults: true
tidy: true
lint: raise

sections:
  - page_setup:
      page_size: letter
      margins: "0.85in"
      different_first_page_header_footer: true
    header:
      text: "{{company}} — FY2027 Annual Operating Plan"
      alignment: right
    first_page_footer:
      text: "{{company}} — Confidential Board Brief"
      page_numbers: true
    footer:
      text: "{{company}} — Confidential Board Brief"
      page_numbers: true
    blocks:
      - type: heading
        level: 0
        text: "{{company}} — FY2027 Operating Plan"
      - type: paragraph
        style: Subtitle
        text: "Board Strategy Brief  |  Prepared {{date}}  |  Target ARR: {{target_arr}}"
      - type: divider
        thickness_pt: 1.25
      - type: callout
        title: "Board Headline"
        tone: success
        text: >-
          FY2027 plan targets {{target_arr}} ARR (+28% YoY) at 26.5% operating margin,
          fully self-funded from operating cash flow with zero incremental debt.
      - type: heading
        level: 1
        text: "1. Strategic Context & Capital Priorities"
      - type: paragraph
        style: Body
        runs:
          - "Building on FY2026's record enterprise retention, management proposes allocating "
          - text: "$28.4M in incremental R&D and GTM investment"
            bold: true
            color: "#1B365D"
            comment:
              text: "Reconciled with Compensation Committee headcount envelope on Nov 26."
              author: "FP&A Lead"
              initials: "FP"
          - " across three high-ROIC pillars. Supporting board workbooks are published in the "
          - text: "FY2027 Financial Data Room"
            url: "https://board.kestrel-cloud.example/fy2027-aop"
            bold: true
          - "."
      - type: image
        path: "arr_growth.png"
        fit_to_width: true
        max_height: "2.4in"
        alignment: center
        caption: "Figure 1: Historical and projected annual recurring revenue ($M)."
      - type: heading
        level: 1
        text: "2. Top Three FY2027 Execution Pillars"
      - type: list
        ordered: true
        items:
          - >-
            Accelerate Regulated Enterprise Expansion: double Financial Services &
            Life Sciences ARR to $145M.
          - >-
            Scale Partner-Led Delivery: lift GSI-sourced pipeline from 31% to 42%
            of net-new bookings.
          - >-
            Expand Gross Margin by 220 bps through sandboxed async rendering and
            multi-region autoscaling.
      - type: heading
        level: 1
        page_break_before: true
        text: "3. Quarterly Plan Summary"
      - type: paragraph
        style: Body
        text: >-
          The consolidated financial trajectory below pairs 28% top-line expansion with
          310 bps of operating leverage and 37.8% free-cash-flow growth. Every incremental
          hiring tranche is gated against quarterly net-new ARR milestones.
      - type: table
        styled: true
        headers: ["Metric", "FY25 Actual", "FY26 Est.", "FY27 Plan", "YoY Delta"]
        rows:
          - ["Ending ARR ($M)", "$168.0", "$214.0", "{{target_arr}}", "+28.0%"]
          - ["GAAP Revenue ($M)", "$151.4", "$194.2", "$248.6", "+28.0%"]
          - ["Non-GAAP Gross Margin", "78.1%", "80.2%", "82.4%", "+220 bps"]
          - ["Operating Margin", "19.2%", "23.4%", "26.5%", "+310 bps"]
          - ["Free Cash Flow ($M)", "$34.8", "$52.1", "$71.8", "+37.8%"]
        col_ratios: [2.2, 1.0, 1.0, 1.0, 1.0]
        col_alignments: ["left", "right", "right", "right", "right"]
        cell_padding:
          x: "6pt"
          y: "4pt"
      - type: heading
        level: 1
        text: "4. Key Risk Mitigations"
      - type: list
        ordered: true
        items:
          - >-
            FX Volatility: hedge 70% of EUR and GBP revenue exposure via rolling
            12-month forwards.
          - >-
            Enterprise Sales Cycle Elongation: introduce 30-day pilot-to-production
            templates with fixed pricing.
          - >-
            Compute Concentration: qualify dual-cloud standby render clusters across
            AWS and GCP.

  - start_type: new_page
    link_headers_and_footers: false
    page_setup:
      page_size: letter
      orientation: landscape
      margins: "0.75in"
    header:
      text: "{{company}} — FY2027 Departmental Budget & Margin Bridge (Landscape)"
      alignment: right
    footer:
      text: "{{company}} — Board Appendix (Declarative YAML Build)"
      page_numbers: "Page {page} of {numpages}"
    blocks:
      - type: heading
        level: 1
        text: "Appendix: FY2027 Quarterly Margin Bridge & Departmental Envelope"
      - type: image
        path: "margin_bridge.png"
        fit_to_width: true
        max_height: "2.35in"
        alignment: center
        caption: "Figure 2: Quarterly operating margin vs. free cash flow margin trajectory (%)."
      - type: table
        styled: true
        headers:
          - "Function"
          - "FY26 Headcount"
          - "FY27 Headcount"
          - "FY26 Spend ($M)"
          - "FY27 Plan ($M)"
          - "% of Revenue"
          - "Hiring Gate"
        rows:
          - ["R&D & Platform", "148", "174", "$44.2", "$52.8", "21.2%", "Q1 / Q2"]
          - ["Sales & Field SE", "112", "134", "$41.8", "$51.4", "20.7%", "Quota-gated"]
          - ["Customer Success", "56", "66", "$14.6", "$17.2", "6.9%", "ARR-gated"]
          - ["Marketing & Brand", "34", "39", "$18.4", "$21.1", "8.5%", "Pipeline-gated"]
          - ["G&A / Legal / Sec", "42", "46", "$15.1", "$16.8", "6.8%", "Fixed"]
          - ["Total Operating Plan", "392", "459", "$134.1", "$159.3", "64.1%", "Board Approved"]
        col_ratios: [1.8, 1.0, 1.0, 1.1, 1.1, 1.0, 1.2]
        col_alignments: ["left", "right", "right", "right", "right", "right", "left"]
        cell_padding:
          x: "5pt"
          y: "3.5pt"
      - type: callout
        title: "Board Resolution Requested"
        tone: info
        text: >-
          Approve the FY2027 Operating Plan ($248.6M revenue, $159.3M OpEx, 459 ending FTE)
          and delegate quarterly hiring gate releases to the Audit & Finance Committee.
"""


def build() -> DocumentObject:
    with tempfile.TemporaryDirectory(prefix="power_docx_yaml_board_") as td:
        work = Path(td)
        (work / "arr_growth.png").write_bytes(
            make_bar_chart_png(
                [
                    ("FY23", 98.0),
                    ("FY24", 131.5),
                    ("FY25", 168.0),
                    ("FY26E", 214.0),
                    ("FY27P", 274.0),
                ],
                tokens=BOARD_NAVY,
                title="Annual Recurring Revenue Progression ($M)",
                y_unit="USD ($M)",
                value_fmt="${:.0f}M",
                width=1060,
                height=390,
            )
        )
        (work / "margin_bridge.png").write_bytes(
            make_dual_line_chart_png(
                series_a=[21.2, 22.8, 24.1, 25.0, 25.6, 26.2, 26.9, 27.4],
                series_b=[24.0, 25.4, 26.8, 27.5, 28.0, 28.6, 29.2, 29.8],
                tokens=BOARD_NAVY,
                x_labels=["Q1 26", "Q2 26", "Q3 26", "Q4 26", "Q1 27", "Q2 27", "Q3 27", "Q4 27"],
                label_a="Operating Margin (%)",
                label_b="FCF Margin (%)",
                title="Operating Margin & Free Cash Flow Conversion Trajectory (%)",
                y_unit="% of Revenue",
                width=1120,
                height=360,
            )
        )
        yaml_path = work / "fy2027_board_brief.yaml"
        yaml_path.write_text(YAML_SPEC, encoding="utf-8")

        doc = from_yaml(
            yaml_path,
            safe=True,
            vars={
                "company": "Kestrel Cloud Corp.",
                "date": "November 30, 2026",
                "target_arr": "$274.0M",
            },
        )

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
