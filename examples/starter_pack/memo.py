"""Starter pack: internal memorandum builder."""

from __future__ import annotations

import sys
from collections.abc import Sequence
from pathlib import Path

_REPO_ROOT = Path(__file__).resolve().parents[2]
for _p in (str(_REPO_ROOT), str(_REPO_ROOT / "src")):
    if _p not in sys.path:
        sys.path.insert(0, _p)

from examples.starter_pack.tokens import CLASSIC_TOKENS  # noqa: E402
from power_docx.design import DesignTokens, memo  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.layout import PageSize  # noqa: E402


def build_memo(
    *,
    to: str | Sequence[str] = "Engineering Leadership",
    from_: str = "Platform Reliability Group",
    date: str = "2026-11-30",
    subject: str = "Q4 Deployment Readiness & Schema Validation Gate",
    cc: str | Sequence[str] | None = ("Product Operations", "Release Engineering"),
    summary: str = (
        "All service artifacts now pass automated OOXML XSD validation, "
        "save-reopen-save round-trip verification, and layout linting prior "
        "to release promotion."
    ),
    sections: Sequence[tuple[str, str | Sequence[str]]] | None = None,
    action_items: Sequence[str] | None = None,
    tokens: DesignTokens | str = CLASSIC_TOKENS,
    page_size: str | PageSize = "letter",
) -> DocumentObject:
    """Build a polished, lint-clean internal memorandum."""
    default_sections: list[tuple[str, str | Sequence[str]]] = [
        (
            "Background",
            "Programmatically generated reports previously required manual review "
            "in Microsoft Word to catch overflowing tables, orphan headings, and "
            "malformed XML element ordering.",
        ),
        (
            "Key Changes",
            [
                "Enabled Document.lint() and Document.tidy() on every nightly build.",
                "Added offline ECMA-376 XSD validation and round-trip checks in CI.",
                "Standardized on shared DesignTokens presets for consistent branding.",
            ],
        ),
    ]
    default_actions = [
        "Confirm team templates inherit from starter_pack.tokens by Friday.",
        "Enable power-docx review --no-render in release pipelines.",
        "Archive legacy ad-hoc Word generator scripts after Q4 close.",
    ]

    doc = memo(
        to=to,
        from_=from_,
        date=date,
        subject=subject,
        cc=cc,
        summary=summary,
        sections=default_sections if sections is None else sections,
        action_items=default_actions if action_items is None else action_items,
        tokens=tokens,
        page_size=page_size,
    )
    doc.apply_pagination_defaults(keep_table_rows_together=True)
    return doc


if __name__ == "__main__":
    out_dir = Path(__file__).parent / "_out"
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / "memo.docx"
    document = build_memo()
    document.save(str(out_path))
    report = document.validate()
    print(f"Wrote {out_path} (valid={report.is_valid})")
