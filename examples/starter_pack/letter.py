"""Starter pack: formal business letter builder."""

from __future__ import annotations

import sys
from collections.abc import Sequence
from pathlib import Path

_REPO_ROOT = Path(__file__).resolve().parents[2]
for _p in (str(_REPO_ROOT), str(_REPO_ROOT / "src")):
    if _p not in sys.path:
        sys.path.insert(0, _p)

from examples.starter_pack.tokens import EDITORIAL_TOKENS  # noqa: E402
from power_docx.design import DesignTokens, letter  # noqa: E402
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.layout import PageSize  # noqa: E402


def build_letter(
    *,
    sender_name: str = "Jordan Alvarez",
    sender_address: Sequence[str] = (
        "Northstar Systems Inc.",
        "420 Market Street, Suite 900",
        "San Francisco, CA 94105",
    ),
    date: str = "November 30, 2026",
    recipient_name: str = "Dr. Priya Nair",
    recipient_address: Sequence[str] = (
        "VP of Operations, Meridian Logistics",
        "1800 Harbor Way",
        "Seattle, WA 98101",
    ),
    subject: str = "Renewal of Enterprise Platform Agreement (2027)",
    salutation: str = "Dear Dr. Nair,",
    body: Sequence[str] | None = None,
    closing: str = "Sincerely,",
    signature_title: str = "VP of Engineering, Northstar Systems",
    tokens: DesignTokens | str = EDITORIAL_TOKENS,
    page_size: str | PageSize = "letter",
) -> DocumentObject:
    """Build a polished, lint-clean formal business letter."""
    default_body = [
        "Thank you for your partnership throughout 2026. Over the past four quarters "
        "our teams expanded regional automation across twelve distribution hubs while "
        "maintaining 99.98% platform uptime.",
        "Enclosed with this correspondence is the updated 2027 service schedule, "
        "reflecting the 12% unit compute efficiency gains achieved in Q4 and adding "
        "dedicated EU-Central failover capacity at no additional base fee.",
        "Please let us know if you would like to walk through any section of the "
        "schedule with your procurement and legal teams ahead of our December review.",
    ]

    doc = letter(
        sender_name=sender_name,
        sender_address=sender_address,
        date=date,
        recipient_name=recipient_name,
        recipient_address=recipient_address,
        subject=subject,
        salutation=salutation,
        body=default_body if body is None else body,
        closing=closing,
        signature_title=signature_title,
        tokens=tokens,
        page_size=page_size,
    )
    doc.apply_pagination_defaults()
    return doc


if __name__ == "__main__":
    out_dir = Path(__file__).parent / "_out"
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / "letter.docx"
    document = build_letter()
    document.save(str(out_path))
    val = document.validate()
    print(f"Wrote {out_path} (valid={val.is_valid})")
