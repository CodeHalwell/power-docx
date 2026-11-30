"""Three curated DesignTokens sets (Modern, Classic, Editorial) with raw SPEC dicts."""

from __future__ import annotations

from typing import Any

from power_docx.design import DesignTokens


def _typography_spec(
    heading_family: str,
    body_family: str,
    code_family: str,
    *,
    title_pt: float = 24.0,
    body_pt: float = 11.0,
    line_spacing: float = 1.15,
) -> dict[str, dict[str, Any]]:
    return {
        "title": {
            "family": heading_family,
            "size": f"{title_pt}pt",
            "bold": True,
            "space_after": "6pt",
        },
        "subtitle": {
            "family": body_family,
            "size": "13pt",
            "italic": False,
            "space_after": "12pt",
        },
        "heading_1": {
            "family": heading_family,
            "size": "17pt",
            "bold": True,
            "space_before": "16pt",
            "space_after": "6pt",
        },
        "heading_2": {
            "family": heading_family,
            "size": "13.5pt",
            "bold": True,
            "space_before": "12pt",
            "space_after": "4pt",
        },
        "heading_3": {
            "family": heading_family,
            "size": "11.5pt",
            "bold": True,
            "space_before": "8pt",
            "space_after": "2pt",
        },
        "body": {
            "family": body_family,
            "size": f"{body_pt}pt",
            "space_after": "6pt",
            "line_spacing": line_spacing,
        },
        "caption": {
            "family": body_family,
            "size": "9pt",
            "italic": True,
            "bold": False,
            "space_before": "4pt",
            "space_after": "8pt",
        },
        "quote": {
            "family": body_family,
            "size": "10.5pt",
            "italic": True,
            "space_before": "6pt",
            "space_after": "6pt",
            "line_spacing": line_spacing,
        },
        "code": {
            "family": code_family,
            "size": "9.5pt",
            "space_before": "4pt",
            "space_after": "6pt",
            "line_spacing": 1.15,
        },
    }


MODERN_SPEC: dict[str, Any] = {
    "palette": {
        "primary": "#1D4ED8",
        "secondary": "#0F766E",
        "accent": "#2563EB",
        "neutral": "#0F172A",
        "text": "#0F172A",
        "muted": "#475569",
        "background": "#FFFFFF",
        "surface": "#F1F5F9",
        "on_primary": "#FFFFFF",
        "border": "#CBD5E1",
        "code_bg": "#F1F5F9",
    },
    "typography": _typography_spec("Calibri", "Calibri", "Consolas", title_pt=24.0, body_pt=10.5),
    "spacings": {
        "paragraph_after": "6pt",
        "section_gap": "16pt",
    },
}

CLASSIC_SPEC: dict[str, Any] = {
    "palette": {
        "primary": "#1B365D",
        "secondary": "#4A6FA5",
        "accent": "#8C6D1F",
        "neutral": "#1F2933",
        "text": "#1F2933",
        "muted": "#52606D",
        "background": "#FFFFFF",
        "surface": "#F5F7FA",
        "on_primary": "#FFFFFF",
        "border": "#CBD2D9",
        "code_bg": "#F5F7FA",
    },
    "typography": _typography_spec("Georgia", "Calibri", "Consolas", title_pt=22.0, body_pt=11.0),
    "spacings": {
        "paragraph_after": "6pt",
        "section_gap": "16pt",
    },
}

EDITORIAL_SPEC: dict[str, Any] = {
    "palette": {
        "primary": "#1C1917",
        "secondary": "#7F1D1D",
        "accent": "#991B1B",
        "neutral": "#1C1917",
        "text": "#1C1917",
        "muted": "#57534E",
        "background": "#FFFFFF",
        "surface": "#FAFAF9",
        "on_primary": "#FFFFFF",
        "border": "#D6D3D1",
        "code_bg": "#F5F5F4",
    },
    "typography": _typography_spec(
        "Georgia", "Cambria", "Courier New", title_pt=26.0, body_pt=11.0, line_spacing=1.22
    ),
    "spacings": {
        "paragraph_after": "7pt",
        "section_gap": "18pt",
    },
}

MODERN_TOKENS: DesignTokens = DesignTokens.from_dict(MODERN_SPEC)
CLASSIC_TOKENS: DesignTokens = DesignTokens.from_dict(CLASSIC_SPEC)
EDITORIAL_TOKENS: DesignTokens = DesignTokens.from_dict(EDITORIAL_SPEC)

STARTER_TOKENS: dict[str, DesignTokens] = {
    "modern": MODERN_TOKENS,
    "classic": CLASSIC_TOKENS,
    "editorial": EDITORIAL_TOKENS,
}
