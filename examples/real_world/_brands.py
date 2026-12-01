"""Ten distinct DesignTokens brand identities for the real-world showcase bank.

Each brand defines a WCAG-friendly palette, coordinated heading/body/code
typography, and consistent vertical rhythm so every example document shows how
one DesignTokens definition drives styles, tables, callouts, charts, and
``word/theme/theme1.xml``.
"""

from __future__ import annotations

from typing import Any

from power_docx.design import DesignTokens


def _make_brand(
    *,
    primary: str,
    secondary: str,
    accent: str,
    text: str = "#1E293B",
    muted: str = "#475569",
    surface: str = "#F8FAFC",
    border: str = "#CBD5E1",
    heading_font: str = "Calibri",
    body_font: str = "Calibri",
    code_font: str = "Consolas",
    title_pt: float = 24.0,
    body_pt: float = 10.5,
    line_spacing: float = 1.18,
) -> DesignTokens:
    spec: dict[str, Any] = {
        "palette": {
            "primary": primary,
            "secondary": secondary,
            "accent": accent,
            "neutral": text,
            "text": text,
            "muted": muted,
            "background": "#FFFFFF",
            "surface": surface,
            "on_primary": "#FFFFFF",
            "border": border,
            "code_bg": surface,
            "positive": "#0B7A57",
            "negative": "#B91C1C",
            "success": "#0B7A57",
            "danger": "#B91C1C",
        },
        "typography": {
            "title": {
                "family": heading_font,
                "size": f"{title_pt}pt",
                "bold": True,
                "space_after": "6pt",
            },
            "subtitle": {
                "family": body_font,
                "size": "12.5pt",
                "italic": False,
                "space_after": "10pt",
            },
            "heading_1": {
                "family": heading_font,
                "size": "16.5pt",
                "bold": True,
                "space_before": "16pt",
                "space_after": "6pt",
            },
            "heading_2": {
                "family": heading_font,
                "size": "13pt",
                "bold": True,
                "space_before": "12pt",
                "space_after": "4pt",
            },
            "heading_3": {
                "family": heading_font,
                "size": "11.5pt",
                "bold": True,
                "space_before": "8pt",
                "space_after": "2pt",
            },
            "body": {
                "family": body_font,
                "size": f"{body_pt}pt",
                "space_after": "6pt",
                "line_spacing": line_spacing,
            },
            "caption": {
                "family": body_font,
                "size": "9pt",
                "italic": True,
                "bold": False,
                "space_before": "4pt",
                "space_after": "8pt",
            },
            "quote": {
                "family": body_font,
                "size": "10.5pt",
                "italic": True,
                "space_before": "6pt",
                "space_after": "6pt",
                "line_spacing": line_spacing,
            },
            "code": {
                "family": code_font,
                "size": "9pt",
                "space_before": "4pt",
                "space_after": "6pt",
                "line_spacing": 1.15,
            },
        },
        "spacings": {
            "paragraph_after": "6pt",
            "section_gap": "16pt",
        },
    }
    return DesignTokens.from_dict(spec)


# 01 — Quarterly Board Report: classic Wall Street navy + emerald accent
BOARD_NAVY: DesignTokens = _make_brand(
    primary="#1B365D",
    secondary="#2C5282",
    accent="#0B7A57",
    surface="#F4F7FA",
    heading_font="Georgia",
    body_font="Calibri",
)

# 02 — Engineering RFC: deterministic analogous harmony generated from indigo seed
ENGINEERING_RFC: DesignTokens = DesignTokens.from_seed(
    "#2563EB",
    harmony="analogous",
    heading_font="Calibri",
    body_font="Calibri",
    code_font="Consolas",
)

# 03 — Commercial Invoice & SOW: deep slate + warm bronze legal/finance aesthetic
LEGAL_SLATE: DesignTokens = _make_brand(
    primary="#1E293B",
    secondary="#334155",
    accent="#92400E",
    surface="#F8FAFC",
    heading_font="Cambria",
    body_font="Calibri",
)

# 04 — Security Audit Briefing: high-contrast charcoal + crimson risk indicator
CYBER_CRIMSON: DesignTokens = _make_brand(
    primary="#18181B",
    secondary="#3F3F46",
    accent="#B91C1C",
    surface="#F4F4F5",
    border="#D4D4D8",
    heading_font="Calibri",
    body_font="Calibri",
)

# 05 — Technical Research Whitepaper: academic editorial burgundy + serif body
RESEARCH_BURGUNDY: DesignTokens = _make_brand(
    primary="#5B1A2B",
    secondary="#7F1D1D",
    accent="#1D4ED8",
    text="#1C1917",
    muted="#57534E",
    surface="#FAF7F5",
    border="#D6D3D1",
    heading_font="Georgia",
    body_font="Cambria",
    code_font="Courier New",
    title_pt=25.0,
    body_pt=11.0,
    line_spacing=1.22,
)

# 06 — Product Launch Playbook: vibrant cobalt + teal GTM energy
LAUNCH_COBALT: DesignTokens = _make_brand(
    primary="#1D4ED8",
    secondary="#0F766E",
    accent="#0284C7",
    surface="#EFF6FF",
    border="#BFDBFE",
    heading_font="Calibri",
    body_font="Calibri",
)

# 07 — Clinical Trial Protocol: clinical teal + muted slate regulatory clarity
CLINICAL_TEAL: DesignTokens = _make_brand(
    primary="#0F5C6E",
    secondary="#155E75",
    accent="#0D9488",
    surface="#F0FDFA",
    border="#99F6E4",
    heading_font="Calibri",
    body_font="Calibri",
    body_pt=10.0,
)

# 08 — Executive Offer Letter: refined forest green + warm ivory executive stationery
TALENT_FOREST: DesignTokens = _make_brand(
    primary="#14532D",
    secondary="#166534",
    accent="#A16207",
    text="#1C1917",
    muted="#57534E",
    surface="#F7FEE7",
    border="#D6D3D1",
    heading_font="Georgia",
    body_font="Calibri",
    title_pt=22.0,
)

# 09 — Incident Postmortem Memo: operational steel blue + amber alert accent
SRE_AMBER: DesignTokens = _make_brand(
    primary="#1E3A5F",
    secondary="#334155",
    accent="#B45309",
    surface="#FFFBEB",
    border="#FDE68A",
    heading_font="Calibri",
    body_font="Calibri",
)

# 10 — Multilingual Global Handbook: cosmopolitan indigo + violet accent
GLOBAL_INDIGO: DesignTokens = _make_brand(
    primary="#312E81",
    secondary="#4338CA",
    accent="#0E7490",
    surface="#EEF2FF",
    border="#C7D2FE",
    heading_font="Calibri",
    body_font="Calibri",
)

# 11 — Executive One-Pager: crisp obsidian charcoal + teal executive accent
STRATEGY_CHARCOAL: DesignTokens = _make_brand(
    primary="#0F172A",
    secondary="#334155",
    accent="#0D9488",
    surface="#F8FAFC",
    border="#CBD5E1",
    heading_font="Calibri",
    body_font="Calibri",
    title_pt=20.0,
    body_pt=9.5,
    line_spacing=1.14,
)

# 12 — Modern CV / Resume: clean slate + cobalt highlights
CAREER_SLATE: DesignTokens = _make_brand(
    primary="#1E293B",
    secondary="#2563EB",
    accent="#1D4ED8",
    surface="#F8FAFC",
    border="#CBD5E1",
    heading_font="Calibri",
    body_font="Calibri",
    title_pt=22.0,
    body_pt=10.0,
    line_spacing=1.15,
)

# 13 — Corporate Press Release: authoritative ink + vermilion accent
NEWSWIRE_INK: DesignTokens = _make_brand(
    primary="#111827",
    secondary="#374151",
    accent="#C2410C",
    surface="#FFF7ED",
    border="#D1D5DB",
    heading_font="Georgia",
    body_font="Calibri",
    title_pt=20.0,
    body_pt=10.5,
)

# 14 — Procurement / Financial Ledger: industrial steel + bronze accent
PROCUREMENT_STEEL: DesignTokens = _make_brand(
    primary="#1E3A5F",
    secondary="#2B4C7E",
    accent="#B45309",
    surface="#F8FAFC",
    border="#CBD5E1",
    heading_font="Calibri",
    body_font="Calibri",
    title_pt=20.0,
    body_pt=9.5,
    line_spacing=1.14,
)

# 15 — SaaS QBR / Vendor RFP: deep royal violet + emerald growth indicator
SAAS_VIOLET: DesignTokens = _make_brand(
    primary="#4C1D95",
    secondary="#6D28D9",
    accent="#059669",
    surface="#F5F3FF",
    border="#DDD6FE",
    heading_font="Calibri",
    body_font="Calibri",
)

# 16 — Developer API Guide & SRE Runbook: midnight navy + cyan + Consolas code
DEVELOPER_CYAN: DesignTokens = _make_brand(
    primary="#0C4A6E",
    secondary="#0369A1",
    accent="#0891B2",
    surface="#F0F9FF",
    border="#BAE6FD",
    heading_font="Calibri",
    body_font="Calibri",
    code_font="Consolas",
    body_pt=10.0,
)

# 17 — Marketing Case Study & Newsletter: editorial plum + amber-gold
EDITORIAL_PLUM: DesignTokens = _make_brand(
    primary="#701A75",
    secondary="#86198F",
    accent="#B45309",
    surface="#FDF4FF",
    border="#E9D5FF",
    heading_font="Georgia",
    body_font="Calibri",
)

# 18 — Legal MSA & M&A Due Diligence: heritage British green + bronze + Cambria
LEGAL_EMERALD: DesignTokens = _make_brand(
    primary="#064E3B",
    secondary="#065F46",
    accent="#92400E",
    text="#1C1917",
    muted="#57534E",
    surface="#ECFDF5",
    border="#A7F3D0",
    heading_font="Georgia",
    body_font="Cambria",
    body_pt=10.5,
    line_spacing=1.18,
)

# 19 — Annual Sustainability / ESG Report: botanical forest + coastal teal
ESG_LEAF: DesignTokens = _make_brand(
    primary="#14532D",
    secondary="#15803D",
    accent="#0E7490",
    surface="#F0FDF4",
    border="#BBF7D0",
    heading_font="Georgia",
    body_font="Calibri",
)

# 20 — Academic Thesis & Training Manual: Oxford blue + crimson editorial accent
ACADEMIC_OXFORD: DesignTokens = _make_brand(
    primary="#0F2C59",
    secondary="#1E3A8A",
    accent="#9F1239",
    text="#1C1917",
    muted="#57534E",
    surface="#F8FAFC",
    border="#CBD5E1",
    heading_font="Georgia",
    body_font="Cambria",
    code_font="Consolas",
    body_pt=11.0,
    line_spacing=1.45,
)

BRANDS: dict[str, DesignTokens] = {
    "board_navy": BOARD_NAVY,
    "engineering_rfc": ENGINEERING_RFC,
    "legal_slate": LEGAL_SLATE,
    "cyber_crimson": CYBER_CRIMSON,
    "research_burgundy": RESEARCH_BURGUNDY,
    "launch_cobalt": LAUNCH_COBALT,
    "clinical_teal": CLINICAL_TEAL,
    "talent_forest": TALENT_FOREST,
    "sre_amber": SRE_AMBER,
    "global_indigo": GLOBAL_INDIGO,
    "strategy_charcoal": STRATEGY_CHARCOAL,
    "career_slate": CAREER_SLATE,
    "newswire_ink": NEWSWIRE_INK,
    "procurement_steel": PROCUREMENT_STEEL,
    "saas_violet": SAAS_VIOLET,
    "developer_cyan": DEVELOPER_CYAN,
    "editorial_plum": EDITORIAL_PLUM,
    "legal_emerald": LEGAL_EMERALD,
    "esg_leaf": ESG_LEAF,
    "academic_oxford": ACADEMIC_OXFORD,
}
