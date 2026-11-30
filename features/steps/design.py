"""Step definitions for Phase 6 design layer (`features/dsn-design-layer.feature`)."""

from __future__ import annotations

import tempfile
from io import BytesIO
from pathlib import Path

from behave import given, then, when

from power_docx import Document
from power_docx.compose import from_spec
from power_docx.design import DesignTokens, article, letter, memo, report
from power_docx.enum.dml import MSO_THEME_COLOR
from power_docx.shared import Pt, RGBColor


def _round_trip(doc):
    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    return Document(buf)


@given(
    'a DesignTokens set generated from seed "{seed}" with harmony "{harmony}" '
    'and fonts "{heading_font}" and "{body_font}"'
)
def given_seed_tokens(context, seed, harmony, heading_font, body_font):
    context.design_tokens = DesignTokens.from_seed(
        seed,
        harmony=harmony,
        heading_font=heading_font,
        body_font=body_font,
    )
    context.seed_hex = seed
    context.heading_font = heading_font
    context.body_font = body_font


@given("a new Word document with the default Office theme")
def given_default_themed_document(context):
    context.themed_doc = Document()
    assert context.themed_doc.theme is not None
    assert context.themed_doc.theme.fonts.major == "Calibri"


@given('a "{preset}" design preset')
def given_design_preset(context, preset):
    context.design_tokens = DesignTokens.from_preset(preset)


@given("a brand tokens YAML file on disk")
def given_brand_yaml_file(context):
    tmp = tempfile.TemporaryDirectory()
    context.design_tmpdir = tmp
    yaml_path = Path(tmp.name) / "brand.yaml"
    yaml_path.write_text(
        "palette:\n"
        "  primary: '#0B2545'\n"
        "  text: '#1C2833'\n"
        "  background: '#FFFFFF'\n"
        "  surface: '#F2F5F8'\n"
        "  border: '#BCC8D4'\n"
        "typography:\n"
        "  heading_1:\n"
        "    family: Georgia\n"
        "    size: 18\n"
        "    bold: true\n"
        "  body:\n"
        "    family: Calibri\n"
        "    size: 11\n",
        encoding="utf-8",
    )
    context.brand_yaml_path = yaml_path


@when("I apply the design tokens to a fresh document and save and reload it")
def when_apply_design_tokens_and_round_trip(context):
    doc = Document()
    context.updated_styles = context.design_tokens.apply_to(doc)
    context.reloaded_design_doc = _round_trip(doc)


@when(
    'I update theme accent1 to "{hex_color}" and theme major and minor fonts '
    'to "{major}" and "{minor}"'
)
def when_update_theme_colors_and_fonts(context, hex_color, major, minor):
    theme = context.themed_doc.theme
    theme.colors[MSO_THEME_COLOR.ACCENT_1] = hex_color
    theme.fonts.major = major
    theme.fonts.minor = minor
    context.reloaded_themed_doc = _round_trip(context.themed_doc)
    context.expected_accent1 = RGBColor.from_string(hex_color.lstrip("#"))
    context.expected_major = major
    context.expected_minor = minor


@when("I generate the report, memo, letter, and article document recipes")
def when_generate_all_recipes(context):
    tokens = context.design_tokens
    context.recipe_docs = {
        "report": report(
            title="Q4 Review",
            author="Analytics",
            executive_summary="Growth reached 24%.",
            key_metrics=[("Growth", "+24%"), ("Uptime", "99.98%")],
            tokens=tokens,
        ),
        "memo": memo(
            to="Engineering",
            from_="Platform Lead",
            subject="Design Tokens Rollout",
            summary="Use presets or seed colors across generated documents.",
            action_items=["Adopt DesignTokens", "Run power-docx lint"],
            tokens=tokens,
        ),
        "letter": letter(
            sender_name="Ada Lovelace",
            recipient_name="Charles Babbage",
            subject="Specification Notes",
            body="Please review the updated typography tokens.",
            tokens=tokens,
        ),
        "article": article(
            title="Page-Aware Authoring",
            authors="Engineering Team",
            abstract="Structured styling for generated Word documents.",
            keywords=["OOXML", "design-tokens"],
            references=["ISO/IEC 29500-1:2016"],
            tokens=tokens,
        ),
    }


@when("I load the YAML tokens and compose a document with from_spec() using design overrides")
def when_load_yaml_and_compose(context):
    loaded = DesignTokens.from_yaml(context.brand_yaml_path)
    overridden = loaded.with_overrides({"palette.primary": "#0F766E", "typography.body.size": 10.5})
    context.composed_design_doc = from_spec(
        {
            "design": overridden,
            "blocks": [
                {"type": "heading", "level": 1, "text": "Branded Report"},
                {"type": "paragraph", "style": "Body", "text": "Generated with YAML tokens."},
                {"type": "paragraph", "style": "Code", "text": "power-docx lint out.docx"},
            ],
            "lint": "raise",
        }
    )
    context.design_tmpdir.cleanup()


@then("the document defines styled Heading 1-3, Body, Caption, Quote, and Code styles")
def then_document_has_core_styles(context):
    doc = context.reloaded_design_doc
    for style_name in (
        "Heading 1",
        "Heading 2",
        "Heading 3",
        "Body",
        "Caption",
        "Quote",
        "Code",
    ):
        assert style_name in doc.styles, f"Missing style {style_name!r}"
    assert doc.styles["Heading 1"].font.name == context.heading_font
    assert doc.styles["Body"].font.name == context.body_font
    assert doc.styles["Heading 1"].paragraph_format.keep_with_next is True


@then("the document theme1.xml reflects the brand primary color and heading and body fonts")
def then_theme_reflects_tokens(context):
    theme = context.reloaded_design_doc.theme
    assert theme is not None
    expected_primary = RGBColor.from_string(context.seed_hex.lstrip("#"))
    assert theme.colors[MSO_THEME_COLOR.ACCENT_1] == expected_primary
    assert theme.fonts.major == context.heading_font
    assert theme.fonts.minor == context.body_font


@then("color-blindness validation flags a red-green palette under deuteranopia")
def then_cvd_flags_red_green(context):
    rg = DesignTokens.from_dict({"palette": {"good": "#22AA22", "bad": "#CC2222"}})
    assert ("bad", "good") in rg.validate_color_blindness("deuteranopia")


@then(
    "after saving and reloading the document theme exposes the updated accent1 color and fonts"
)
def then_reloaded_theme_matches(context):
    theme = context.reloaded_themed_doc.theme
    assert theme is not None
    assert theme.colors["accent1"] == context.expected_accent1
    assert theme.fonts.major == context.expected_major
    assert theme.fonts.minor == context.expected_minor


@then("every recipe document passes lint cleanly before and after round-trip save and reload")
def then_all_recipes_lint_clean(context):
    for name, doc in context.recipe_docs.items():
        assert doc.lint().is_clean, f"{name} failed lint before save: {doc.lint().summary()}"
        reopened = _round_trip(doc)
        assert reopened.lint().is_clean, (
            f"{name} failed lint after reload: {reopened.lint().summary()}"
        )


@then("the composed document inherits the overridden brand styles and lints cleanly")
def then_composed_doc_matches(context):
    doc = context.composed_design_doc
    assert doc.lint().is_clean
    assert doc.theme is not None
    assert doc.theme.colors["accent1"] == RGBColor(0x0F, 0x76, 0x6E)
    assert doc.styles["Body"].font.size == Pt(10.5)
    assert doc.styles["Heading 1"].font.color.rgb == RGBColor(0x0F, 0x76, 0x6E)
