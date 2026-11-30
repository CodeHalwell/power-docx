"""Stress test 06 (Phase 6): DesignTokens, seed harmonies, contrast/CVD, theme1.xml, and recipes."""

from __future__ import annotations

from _util import ensure_repo_on_path, save_standalone

ensure_repo_on_path()

from power_docx.design import (  # noqa: E402
    DesignTokens,
    article,
    available_presets,
    letter,
    memo,
    report,
)
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.dml import MSO_THEME_COLOR  # noqa: E402


def build() -> DocumentObject:
    # 1. Exercise all 4 deterministic seed harmonies + contrast & CVD checks
    for harmony in ("complementary", "analogous", "triadic", "monochromatic"):
        seeded = DesignTokens.from_seed("#1E40AF", harmony=harmony)
        assert seeded.palette["primary"] is not None
        assert isinstance(seeded.validate_contrast(min_contrast=4.5), list)
        for cvd in ("deuteranopia", "protanopia", "tritanopia"):
            assert isinstance(seeded.validate_color_blindness(cvd), list)

    # 2. Verify all presets work across memo, letter, and article recipes
    presets = available_presets()
    assert len(presets) >= 5
    for recipe_doc in (
        memo(subject="Preset Check", tokens=presets[0]),
        letter(subject="Preset Check", tokens=presets[1]),
        article(title="Preset Article", abstract="Abstract copy.", tokens=presets[2]),
    ):
        assert not recipe_doc.lint().has_errors

    # 3. Build main document with a seed-harmony token set and inspect/mutate word/theme/theme1.xml
    tokens = DesignTokens.from_seed(
        "#0F766E",
        harmony="analogous",
        heading_font="Georgia",
        body_font="Calibri",
    )
    doc = report(
        title="Stress 06 — Design Tokens & Theme",
        subtitle="Harmonies, Contrast, Styles, and theme1.xml",
        author="Design Harness",
        date="2026-11-30",
        organization="power-docx",
        executive_summary="Exercises token-to-style mapping and OOXML theme color/font updates.",
        key_metrics=[("Presets Tested", str(len(presets))), ("Harmonies", "4")],
        sections=[
            (
                "Named Style Hierarchy",
                [
                    "Body style paragraph mapped from DesignTokens.",
                    "Headings, captions, quotes, and code styles stay synchronized.",
                ],
            ),
        ],
        tokens=tokens,
    )

    # Add Quote, Code, and Caption styled paragraphs to exercise every token-mapped style
    doc.add_paragraph("Design tokens map cleanly to named Word styles.", style="Quote")
    doc.add_paragraph(
        "tokens = DesignTokens.from_seed('#0F766E', harmony='analogous')", style="Code"
    )
    doc.add_paragraph("Figure 1: Tokenized caption style.", style="Caption")

    # Verify theme1.xml reader/writer round-trip
    theme = doc.theme
    assert theme is not None
    assert theme.colors[MSO_THEME_COLOR.ACCENT_1] is not None
    assert theme.fonts.major == "Georgia"
    assert theme.fonts.minor == "Calibri"

    # Re-extract tokens from the document itself to confirm from_document() round-trip
    extracted = DesignTokens.from_document(doc)
    assert extracted.typography["body"].family == "Calibri"
    assert extracted.palette["primary"] == tokens.palette["primary"]

    doc.apply_pagination_defaults(keep_table_rows_together=True)
    return doc


if __name__ == "__main__":
    dest = save_standalone(build(), __file__)
    print(f"Wrote {dest}")
