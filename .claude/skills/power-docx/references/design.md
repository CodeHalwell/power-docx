# Design layer: tokens, themes, and document recipes

Use `power_docx.design` to establish a cohesive visual hierarchy via named
Word styles and `word/theme/theme1.xml`, and to start from lint-clean document
skeletons (`report`, `memo`, `letter`, `article`).

## DesignTokens: presets, seed harmony, overrides, and YAML/JSON

```python
from power_docx import Document
from power_docx.design import DesignTokens, available_presets

# Built-in Word-tuned presets:
# corporate_navy, editorial, minimal_mono, modern_light, vibrant
tokens = DesignTokens.from_preset("corporate_navy").with_overrides({
    "palette.primary": "#0F766E",
    "typography.body.size": 10.5,
})

# Or generate a deterministic palette from one brand hex color:
brand = DesignTokens.from_seed(
    "#1E40AF",
    harmony="analogous",        # complementary | analogous | triadic | monochromatic
    heading_font="Georgia",
    body_font="Calibri",
)

# Accessibility checks before saving:
cvd_pairs = brand.validate_color_blindness("deuteranopia")  # protanopia | tritanopia
contrast_fails = tokens.validate_contrast(min_contrast=4.5)

# Apply to styles (Heading 1-3, Body, Caption, Quote, Code, Code Char) + theme1.xml:
doc = Document()
updated_styles = tokens.apply_to(doc)
```

Other constructors:
- `DesignTokens.from_dict({...})` — sections: `palette`, `typography`, `spacings`
- `DesignTokens.from_json("brand.json")` — file path or stream
- `DesignTokens.from_yaml("brand.yaml")` — optional `PyYAML` (`power-docx[yaml]`);
  `safe=True` by default blocks YAML `*alias` expansion
- `DesignTokens.from_document("template.docx")` — extract colors + fonts from an
  existing `.docx`

## Reading and writing `word/theme/theme1.xml`

```python
from power_docx import Document
from power_docx.enum.dml import MSO_THEME_COLOR

doc = Document()
theme = doc.theme                       # Theme proxy (None if docx has no theme1.xml)
if theme is not None:
    accent = theme.colors[MSO_THEME_COLOR.ACCENT_1]
    major = theme.fonts.major           # heading typeface
    minor = theme.fonts.minor           # body typeface

    theme.colors[MSO_THEME_COLOR.ACCENT_1] = "#0F766E"
    theme.fonts.major = "Georgia"
    theme.fonts.minor = "Calibri"
    summary = theme.to_dict()
```

Use `doc.get_or_add_theme()` when mutating a minimal `.docx` that lacks
`word/theme/theme1.xml`. Theme color keys accept `MSO_THEME_COLOR` members or
string slot names (`"dk1"`, `"lt1"`, `"accent1"`–`"accent6"`, `"hlink"`,
`"folHlink"`, plus aliases `"bg1"`, `"tx1"`, `"hyperlink"`).

## Document recipes (`report`, `memo`, `letter`, `article`)

All four recipes apply design tokens, configure clean margins and running
headers/footers, fit tables to `content_width`, and pass `doc.lint()` cleanly:

```python
from power_docx.design import DesignTokens, article, letter, memo, report

rpt = report(
    title="Q4 Operations Review",
    subtitle="Throughput & Reliability",
    author="Platform Engineering",
    date="2026-11-30",
    executive_summary="Throughput grew 24% YoY while p99 latency fell 18%.",
    key_metrics=[("Throughput", "+24%"), ("p99 Latency", "-18%")],
    sections=[
        ("Highlights", "All regions stayed below 65% peak CPU."),
        ("Next Quarter", ["Automate failover", "Roll out v2.6"]),
    ],
    tokens=DesignTokens.from_preset("corporate_navy"),
)

mm = memo(
    to="Engineering Leads",
    from_="VP Engineering",
    subject="Design Tokens Rollout",
    summary="Standardize generated docs on named styles and presets.",
    action_items=["Adopt DesignTokens", "Run power-docx lint in CI"],
    tokens="minimal_mono",
)

ltr = letter(
    sender_name="Ada Lovelace",
    recipient_name="Charles Babbage",
    subject="Engine Notes",
    body="Please review the enclosed specification.",
)

art = article(
    title="Page-Aware Authoring in OOXML",
    authors=["Ada Lovelace", "Grace Hopper"],
    abstract="Deterministic Word document generation.",
    keywords=["OOXML", "typography"],
    references=["ISO/IEC 29500-1:2016"],
)
```

## Visual design helpers (`add_callout`, `add_divider`, `style_table`)

Build publication-grade visual blocks with zero raw XML:

```python
from power_docx import Document
from power_docx.design import (
    DesignTokens,
    add_callout,
    add_divider,
    set_table_cell_margins,
    style_table,
)
from power_docx.shared import Pt

doc = Document()
tokens = DesignTokens.from_preset("corporate_navy")
tokens.apply_to(doc)

add_divider(doc, tokens=tokens, thickness_pt=1.25)
add_callout(
    doc,
    "All 30 offline ECMA-376 XSD schemas passed with zero diffs.",
    title="Release Gate Passed",
    tone="success",  # info | success | warning | danger
    tokens=tokens,
)

tbl = doc.add_table(rows=3, cols=3, col_ratios=[2, 1, 1])
style_table(tbl, tokens=tokens, header_rows=1, cell_padding_v=Pt(4), cell_padding_h=Pt(6))
set_table_cell_margins(tbl, top=Pt(4), bottom=Pt(4), left=Pt(6), right=Pt(6))
```

## Integrating `design` with `power_docx.compose.from_spec()`

```python
from power_docx.compose import from_spec

doc = from_spec({
    "design": {
        "preset": "corporate_navy",
        "overrides": {"palette.primary": "#0F766E"},
    },
    "blocks": [
        {"type": "heading", "level": 1, "text": "Overview"},
        {"type": "divider", "thickness_pt": 1.0},
        {"type": "callout", "title": "Summary", "tone": "info", "text": "Styled via design tokens."},
        {"type": "paragraph", "style": "Body", "text": "Body text styled via tokens."},
        {"type": "paragraph", "style": "Code", "text": "power-docx lint report.docx"},
    ],
    "lint": "raise",
})
```
