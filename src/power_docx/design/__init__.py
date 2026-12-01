"""Design layer for cohesive, brand-consistent Word documents.

Maps :class:`DesignTokens` (from dict, JSON, YAML, built-in presets, a single
brand seed color, or an existing ``.docx``) onto named Word styles
(``Heading 1–3``, ``Body``, ``Caption``, ``Quote``, ``Code``) and
``word/theme/theme1.xml``, and provides ready-to-fill document skeleton recipes
(:func:`report`, :func:`memo`, :func:`letter`, :func:`article`).

Example::

    from power_docx.design import DesignTokens, report

    tokens = DesignTokens.from_seed("#1E40AF", harmony="analogous")
    doc = report(title="Annual Review", tokens=tokens)
    doc.save("annual-review.docx")
"""

from __future__ import annotations

from power_docx.design.recipes import (
    RECIPES,
    article,
    available_recipes,
    build_recipe,
    letter,
    memo,
    report,
)
from power_docx.design.style import (
    add_callout,
    add_divider,
    apply_tokens,
    set_cell_shading,
    set_paragraph_border,
    set_paragraph_shading,
    set_table_borders,
    set_table_cell_margins,
    style_table,
)
from power_docx.design.tokens import (
    DesignTokens,
    TypographyToken,
    available_presets,
    contrast_ratio,
    relative_luminance,
)
from power_docx.theme import Theme, ThemeColors, ThemeFonts

__all__ = [
    "RECIPES",
    "DesignTokens",
    "Theme",
    "ThemeColors",
    "ThemeFonts",
    "TypographyToken",
    "add_callout",
    "add_divider",
    "apply_tokens",
    "article",
    "available_presets",
    "available_recipes",
    "build_recipe",
    "contrast_ratio",
    "letter",
    "memo",
    "relative_luminance",
    "report",
    "set_cell_shading",
    "set_paragraph_border",
    "set_paragraph_shading",
    "set_table_borders",
    "set_table_cell_margins",
    "style_table",
]
