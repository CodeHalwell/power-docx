"""Starter pack: curated DesignTokens sets and memo/report/letter document builders."""

from __future__ import annotations

from examples.starter_pack.letter import build_letter
from examples.starter_pack.memo import build_memo
from examples.starter_pack.report import build_report
from examples.starter_pack.tokens import (
    CLASSIC_SPEC,
    CLASSIC_TOKENS,
    EDITORIAL_SPEC,
    EDITORIAL_TOKENS,
    MODERN_SPEC,
    MODERN_TOKENS,
    STARTER_TOKENS,
)

__all__ = [
    "CLASSIC_SPEC",
    "CLASSIC_TOKENS",
    "EDITORIAL_SPEC",
    "EDITORIAL_TOKENS",
    "MODERN_SPEC",
    "MODERN_TOKENS",
    "STARTER_TOKENS",
    "build_letter",
    "build_memo",
    "build_report",
]
