"""17 — REST API Developer Guide (4-page tech ref, JSON code blocks, 3 restarted numbered lists)."""

from __future__ import annotations

import io

from _brands import DEVELOPER_CYAN
from _common import (
    add_callout_box,
    add_footer_with_page_numbers,
    add_styled_table,
    ensure_repo_on_path,
    finalize_and_validate,
    make_architecture_diagram_png,
    save_standalone,
)

ensure_repo_on_path()

from power_docx import Document, PageSize  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from power_docx.shared import Inches  # noqa: E402


def build() -> DocumentObject:
    doc = Document()
    doc.core_properties.title = "Atlas Document API v2 — Developer Reference Guide"
    doc.core_properties.author = "Developer Experience Engineering"

    sec = doc.sections[0]
    sec.set_page_size(PageSize.LETTER).set_margins(
        top=Inches(0.72), bottom=Inches(0.72), left=Inches(0.8), right=Inches(0.8)
    )
    DEVELOPER_CYAN.apply_to(doc)
    sec.different_first_page_header_footer = True
    sec.header.paragraphs[0].text = "Atlas Document API v2 — Developer Reference Guide"
    sec.header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_footer_with_page_numbers(
        sec, "Atlas Developer Platform — API v2.8 Documentation", tokens=DEVELOPER_CYAN
    )

    doc.add_heading("Atlas Document Compilation API v2", level=0)
    doc.add_paragraph(
        "REST Endpoints, Authentication, Webhook Signatures, and Error Semantics",
        style="Subtitle",
    )

    p_intro = doc.add_paragraph(
        "The Atlas Document API compiles declarative JSON/YAML specifications into "
        "ECMA-376 validated ",
        style="Body",
    )
    r_ext = p_intro.add_run(".docx")
    r_ext.style = "Code Char"
    p_intro.add_run(
        " packages and optional PDF/PNG review bundles. Interactive OpenAPI 3.1 "
        "schemas are published at "
    )
    p_intro.add_hyperlink(
        "https://docs.atlas-api.example/v2/openapi", "docs.atlas-api.example/v2", bold=True
    )
    p_intro.add_run(".")

    flow = make_architecture_diagram_png(
        [
            ("HTTPS Request", "Bearer JWT +\nIdempotency-Key"),
            ("Schema Lint", "SpecError check\n< 15ms p99"),
            ("OOXML Compile", "DesignTokens +\nXSD gate"),
            ("Signed Webhook", "HMAC-SHA256\ndelivery"),
        ],
        tokens=DEVELOPER_CYAN,
        title="API v2 Request Lifecycle & Asynchronous Webhook Flow",
        width=1100,
        height=270,
    )
    doc.add_picture(io.BytesIO(flow), fit_to_width=True, max_height=Inches(1.85))
    cap = doc.add_paragraph(
        "Figure 1: Synchronous validation with asynchronous artifact delivery.", style="Caption"
    )
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Restarted Numbered List #1: Quickstart
    doc.add_heading("1. Five-Minute Quickstart", level=1, keep_with_next=True)
    doc.add_numbered_list(
        [
            "Provision a scoped API key with documents:write permission in the Developer Console.",
            "Export ATLAS_API_KEY in your environment and include an Idempotency-Key UUID header.",
            "POST a validated JSON spec to /v2/documents/compile and inspect the returned job_id.",
            "Download the verified .docx package from the signed artifact_url on completion.",
        ]
    )

    doc.add_heading("2. Authentication & Rate Limits", level=1, keep_with_next=True)
    add_callout_box(
        doc,
        "Security Requirement",
        "All endpoints enforce TLS 1.3 and Bearer token authentication. Never embed production "
        "API keys in browser bundles; rotate keys every 90 days via /v2/tokens/rotate.",
        tokens=DEVELOPER_CYAN,
        tone="warning",
    )
    add_styled_table(
        doc,
        headers=(
            "Plan Tier",
            "Sustained RPS",
            "Burst Window",
            "Max Payload",
            "Async Render Concurrency",
        ),
        rows=[
            ("Developer Sandbox", "5 req/s", "20 req / 10s", "5 MB", "2 workers"),
            ("Business Cloud", "40 req/s", "150 req / 10s", "25 MB", "16 workers"),
            ("Enterprise Dedicated", "250 req/s", "1,000 req / 10s", "100 MB", "128 workers"),
        ],
        tokens=DEVELOPER_CYAN,
        col_ratios=[1.6, 1.0, 1.2, 1.0, 1.4],
        right_align_cols={1, 3},
    )

    # Page 2: Core Endpoints & Request/Response Payloads
    doc.add_heading(
        "3. Core REST Endpoints", level=1, keep_with_next=True, page_break_before=True
    )
    add_styled_table(
        doc,
        headers=("Method", "Path", "Description", "Idempotent"),
        rows=[
            (
                "POST",
                "/v2/documents/compile",
                "Compile declarative spec into validated .docx",
                "Yes (Header)",
            ),
            (
                "GET",
                "/v2/documents/{id}",
                "Retrieve job status, lint summary, and signed URL",
                "Yes",
            ),
            (
                "POST",
                "/v2/documents/{id}/review",
                "Render PDF, PNG pages, and contact sheets",
                "Yes",
            ),
            ("POST", "/v2/documents/validate", "Run offline ECMA-376 XSD + round-trip gate", "Yes"),
            (
                "DELETE",
                "/v2/documents/{id}",
                "Purge stored .docx and render artifacts immediately",
                "Yes",
            ),
        ],
        tokens=DEVELOPER_CYAN,
        col_ratios=[0.75, 2.0, 2.75, 0.95],
        font_size_pt=8.5,
        compact=True,
    )

    doc.add_heading(
        "3.1 POST /v2/documents/compile — Request Parameters", level=2, keep_with_next=True
    )
    add_styled_table(
        doc,
        headers=("Field", "Type", "Required", "Description"),
        rows=[
            ("spec", "object", "Yes", "Declarative power-docx specification mapping"),
            ("vars", "object", "No", "Key-value interpolation map for {{var}} placeholders"),
            ("lint_mode", "string", "No", "'off' | 'warn' | 'raise' (default: 'raise')"),
            ("render_review", "boolean", "No", "Queue headless PDF + PNG contact sheet bundle"),
            ("webhook_url", "string", "No", "HTTPS callback endpoint for completion event"),
        ],
        tokens=DEVELOPER_CYAN,
        col_ratios=[1.2, 0.85, 0.75, 3.6],
        font_size_pt=8.5,
        compact=True,
    )

    doc.add_heading("3.2 Example Request (curl + JSON)", level=2, keep_with_next=True)
    doc.add_paragraph(
        "curl -X POST https://api.atlas-api.example/v2/documents/compile \\\n"
        '  -H "Authorization: Bearer $ATLAS_API_KEY" \\\n'
        '  -H "Idempotency-Key: 7d9c4b2e-91c2-4d30-a1f8-0c2b338a19ef" \\\n'
        '  -H "Content-Type: application/json" \\\n'
        "  -d '{\"spec\": {\"design\": \"corporate_navy\", \"blocks\": [\n"
        '          {"type": "heading", "level": 1, "text": "Q4 Brief for {{client}}"},\n'
        '          {"type": "callout", "tone": "info", "text": "XSD verified."}]},\n'
        '        "vars": {"client": "Northstar Bank"}, "lint_mode": "raise"}\'',
        style="Code",
    )

    doc.add_heading("3.3 Example 201 Created Response", level=2, keep_with_next=True)
    doc.add_paragraph(
        "{\n"
        '  "id": "doc_01JDR84K9Q2W6V1M",\n'
        '  "status": "validated",\n'
        '  "schema_violations": 0,\n'
        '  "roundtrip_diffs": 0,\n'
        '  "estimated_pages": 2,\n'
        '  "artifact_url": "https://cdn.atlas-api.example/signed/doc_01JDR84K9Q2W6V1M.docx"\n'
        "}",
        style="Code",
    )

    # Page 3: Webhooks (Restarted Numbered List #2!) + Error Reference + Go-Live Checklist (#3!)
    doc.add_heading(
        "4. Verifying Webhook Signatures", level=1, keep_with_next=True, page_break_before=True
    )
    p_wh = doc.add_paragraph("Every webhook delivery includes an ", style="Body")
    r_sig = p_wh.add_run("X-Atlas-Signature")
    r_sig.style = "Code Char"
    p_wh.add_run(" header formatted as ")
    r_fmt = p_wh.add_run("t=<unix_ts>,v1=<hex_hmac>")
    r_fmt.style = "Code Char"
    p_wh.add_run(". Follow these exact verification steps (note clean restart at 1.):")

    # Restarted Numbered List #2!
    doc.add_numbered_list(
        [
            "Parse the timestamp t and signature v1 from the X-Atlas-Signature HTTP header.",
            "Reject requests where |now - t| > 300 seconds to prevent replay attacks.",
            "Compute HMAC-SHA256 over f'{t}.{raw_body}' using your webhook signing secret.",
            "Compare the computed digest against v1 with hmac.compare_digest in constant time.",
        ]
    )

    doc.add_heading("5. HTTP Error Codes & Remediation", level=1, keep_with_next=True)
    add_styled_table(
        doc,
        headers=("HTTP", "Error Code", "Meaning", "Recommended Client Action"),
        rows=[
            (
                "400",
                "SPEC_INVALID",
                "Unknown spec key or type error",
                "Inspect error.path & fix spec",
            ),
            (
                "401",
                "AUTH_EXPIRED",
                "Missing or expired Bearer token",
                "Refresh OAuth / rotate API key",
            ),
            (
                "403",
                "PATH_ESCAPE",
                "safe=True blocked external asset path",
                "Keep assets under base_dir",
            ),
            (
                "422",
                "LINT_FAILED",
                "Document failed lint_mode='raise'",
                "Fix overflow or run tidy=true",
            ),
            ("429", "RATE_LIMITED", "Tenant quota exceeded", "Honor Retry-After with jitter"),
            (
                "503",
                "RENDER_BUSY",
                "Headless worker queue saturated",
                "Exponential backoff (max 5x)",
            ),
        ],
        tokens=DEVELOPER_CYAN,
        col_ratios=[0.6, 1.35, 2.2, 2.3],
        font_size_pt=8.5,
    )

    # Restarted Numbered List #3!
    doc.add_heading("6. Production Go-Live Checklist", level=1, keep_with_next=True)
    doc.add_numbered_list(
        [
            "Enable lint_mode='raise' and offline XSD checks across all production templates.",
            "Configure dead-letter webhook alerting to PagerDuty or Slack for 422 / 5xx spikes.",
            "Run a 10x shadow load test using realistic multi-page tables and embedded images.",
        ]
    )

    add_callout_box(
        doc,
        "SDK & CLI Tooling",
        "Install the official Python library with `pip install power-docx` to validate specs "
        "locally in CI before calling the hosted API.",
        tokens=DEVELOPER_CYAN,
        tone="info",
    )

    return finalize_and_validate(doc)


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
