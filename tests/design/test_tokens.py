"""Unit tests for `power_docx.design.tokens` (`DesignTokens`, `TypographyToken`)."""

from __future__ import annotations

import builtins
import json
import sys
from io import StringIO
from pathlib import Path
from typing import Any

import pytest

from power_docx import Document
from power_docx.design import (
    DesignTokens,
    TypographyToken,
    available_presets,
    contrast_ratio,
    relative_luminance,
)
from power_docx.shared import Emu, Inches, Pt, RGBColor


class DescribeDesignTokensConstructors:
    def it_builds_from_dict_with_coerced_colors_lengths_and_typography(self) -> None:
        tokens = DesignTokens.from_dict(
            {
                "palette": {
                    "primary": "#1E40AF",
                    "secondary": "0F766E",
                    "neutral": (31, 41, 51),
                    "accent": RGBColor(0xD9, 0x77, 0x06),
                },
                "typography": {
                    "heading_1": {
                        "family": "Georgia",
                        "size": 18,
                        "bold": True,
                        "color": "#1E40AF",
                        "space_before": "16pt",
                        "space_after": Pt(6),
                    },
                    "body": {
                        "family": "Calibri",
                        "size": "11pt",
                        "line_spacing": 1.2,
                    },
                    "code": "Consolas",
                },
                "spacings": {
                    "sm": 6,
                    "md": "0.25in",
                    "raw_emu": 127000,
                },
            }
        )

        assert tokens.palette["primary"] == RGBColor(0x1E, 0x40, 0xAF)
        assert tokens.palette["secondary"] == RGBColor(0x0F, 0x76, 0x6E)
        assert tokens.palette["neutral"] == RGBColor(31, 41, 51)
        assert tokens.palette["accent"] == RGBColor(0xD9, 0x77, 0x06)

        h1 = tokens.typography["heading_1"]
        assert h1.family == "Georgia"
        assert h1.size == Pt(18)
        assert h1.bold is True
        assert h1.color == RGBColor(0x1E, 0x40, 0xAF)
        assert h1.space_before == Pt(16)
        assert h1.space_after == Pt(6)

        body = tokens.typography["body"]
        assert body.size == Pt(11)
        assert body.line_spacing == 1.2

        assert tokens.typography["code"] == TypographyToken(family="Consolas")
        assert tokens.spacings["sm"] == Pt(6)
        assert tokens.spacings["md"] == Inches(0.25)
        assert tokens.spacings["raw_emu"] == Emu(127000)

        # to_dict -> from_dict round-trip
        rebuilt = DesignTokens.from_dict(tokens.to_dict())
        assert rebuilt.palette == tokens.palette
        assert rebuilt.typography["heading_1"] == h1
        assert rebuilt.typography["body"] == body

    def it_rejects_unknown_sections_and_typography_fields_with_did_you_mean(self) -> None:
        with pytest.raises(ValueError, match="did you mean 'palette'"):
            DesignTokens.from_dict({"palete": {"primary": "#000000"}})

        with pytest.raises(ValueError, match="did you mean 'size'"):
            DesignTokens.from_dict({"typography": {"body": {"family": "Calibri", "sise": 11}}})

        with pytest.raises(ValueError, match="requires a non-empty 'family'"):
            DesignTokens.from_dict({"typography": {"body": {"size": 11}}})

    def it_loads_from_json_and_yaml_and_blocks_yaml_aliases_when_safe(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        spec = {
            "palette": {"primary": "#0B2545", "text": "#1C2833", "background": "#FFFFFF"},
            "typography": {"body": {"family": "Calibri", "size": 10.5}},
            "spacings": {"sm": 6},
        }
        json_path = tmp_path / "brand.json"
        json_path.write_text(json.dumps(spec), encoding="utf-8")

        from_json_file = DesignTokens.from_json(json_path)
        from_json_stream = DesignTokens.from_json(StringIO(json.dumps(spec)))
        assert from_json_file == from_json_stream
        assert from_json_file.palette["primary"] == RGBColor(0x0B, 0x25, 0x45)
        assert from_json_file.typography["body"].size == Pt(10.5)

        yaml_text = (
            "palette:\n"
            "  primary: '#0F766E'\n"
            "  text: '#0F172A'\n"
            "typography:\n"
            "  heading_1:\n"
            "    family: Georgia\n"
            "    size: 18\n"
            "    bold: true\n"
            "spacings:\n"
            "  md: 12\n"
        )
        yaml_path = tmp_path / "brand.yaml"
        yaml_path.write_text(yaml_text, encoding="utf-8")

        from_yaml_file = DesignTokens.from_yaml(yaml_path)
        assert from_yaml_file.palette["primary"] == RGBColor(0x0F, 0x76, 0x6E)
        assert from_yaml_file.typography["heading_1"].size == Pt(18)
        assert from_yaml_file.spacings["md"] == Pt(12)

        # YAML alias attack blocked under safe=True, allowed under safe=False
        alias_yaml = "base: &b '#112233'\npalette:\n  primary: *b\n"
        with pytest.raises(ValueError, match="aliases are disallowed"):
            DesignTokens.from_yaml(StringIO(alias_yaml), safe=True)

        # Missing PyYAML produces clear install hint
        real_import = builtins.__import__

        def fake_import(name: str, *args: Any, **kwargs: Any) -> Any:
            if name == "yaml":
                raise ImportError("No module named 'yaml'")
            return real_import(name, *args, **kwargs)

        monkeypatch.delitem(sys.modules, "yaml", raising=False)
        monkeypatch.setattr(builtins, "__import__", fake_import)
        with pytest.raises(ImportError, match="PyYAML"):
            DesignTokens.from_yaml(yaml_path)

    def it_loads_all_built_in_presets_with_wcag_aa_contrast(self) -> None:
        presets = available_presets()
        assert set(presets) >= {
            "modern_light",
            "corporate_navy",
            "editorial",
            "minimal_mono",
            "vibrant",
        }
        for name in presets:
            tokens = DesignTokens.from_preset(name)
            assert "primary" in tokens.palette
            assert "body" in tokens.typography
            assert "heading_1" in tokens.typography
            assert "code" in tokens.typography
            assert tokens.validate_contrast(min_contrast=4.5) == []

        with pytest.raises(ValueError, match="did you mean 'corporate_navy'"):
            DesignTokens.from_preset("corporate_navvy")


class DescribeSeedHarmonyAndAccessibility:
    @pytest.mark.parametrize(
        "harmony",
        ["complementary", "analogous", "triadic", "monochromatic"],
    )
    def it_generates_deterministic_palettes_for_every_harmony(self, harmony: str) -> None:
        t1 = DesignTokens.from_seed("#1E40AF", harmony=harmony)
        t2 = DesignTokens.from_seed("#1E40AF", harmony=harmony)
        assert t1 == t2
        assert t1.palette["primary"] == RGBColor(0x1E, 0x40, 0xAF)
        assert t1.palette["on_primary"] == RGBColor(0xFF, 0xFF, 0xFF)
        assert t1.typography == {}
        for required_key in (
            "primary",
            "secondary",
            "accent",
            "neutral",
            "muted",
            "surface",
            "background",
            "text",
            "on_primary",
            "lt1",
            "lt2",
            "positive",
            "negative",
            "code_bg",
            "border",
        ):
            assert required_key in t1.palette

    def it_switches_on_primary_to_dark_for_light_seed_and_populates_fonts_when_given(self) -> None:
        light_tokens = DesignTokens.from_seed(
            "#FDE047",
            harmony="analogous",
            heading_font="Georgia",
            body_font="Calibri",
            code_font="DejaVu Sans Mono",
        )
        assert light_tokens.palette["on_primary"] == RGBColor(0x10, 0x10, 0x10)
        assert light_tokens.typography["heading_1"].family == "Georgia"
        assert light_tokens.typography["body"].family == "Calibri"
        assert light_tokens.typography["code"].family == "DejaVu Sans Mono"

        with pytest.raises(ValueError, match="did you mean 'analogous'"):
            DesignTokens.from_seed("#1E40AF", harmony="analagous")

    def it_detects_color_blindness_confusable_pairs(self) -> None:
        # Classic red/green pair collapses under deuteranopia & protanopia
        rg_tokens = DesignTokens.from_dict(
            {
                "palette": {
                    "good": "#22AA22",
                    "bad": "#CC2222",
                    "ink": "#111111",
                    "paper": "#FFFFFF",
                }
            }
        )
        deut_pairs = rg_tokens.validate_color_blindness("deuteranopia")
        prot_pairs = rg_tokens.validate_color_blindness("protanopia")
        assert ("bad", "good") in deut_pairs
        assert ("bad", "good") in prot_pairs

        # Blue/green pair collapses under tritanopia
        trit_tokens = DesignTokens.from_dict(
            {"palette": {"blue": "#3366CC", "green": "#339966"}}
        )
        assert ("blue", "green") in trit_tokens.validate_color_blindness("tritanopia")

        # High-contrast blue + orange stays distinguishable under deuteranopia
        safe_tokens = DesignTokens.from_dict(
            {
                "palette": {
                    "primary": "#005AB5",
                    "accent": "#DC3220",
                    "text": "#111111",
                    "background": "#FFFFFF",
                }
            }
        )
        assert safe_tokens.validate_color_blindness("deuteranopia") == []

        with pytest.raises(ValueError, match="did you mean 'deuteranopia'"):
            safe_tokens.validate_color_blindness("deuteranopa")

    def it_computes_wcag_contrast_and_reports_failing_pairs(self) -> None:
        assert abs(relative_luminance("#000000") - 0.0) < 1e-6
        assert abs(relative_luminance("#FFFFFF") - 1.0) < 1e-6
        assert abs(contrast_ratio("#000000", "#FFFFFF") - 21.0) < 1e-4

        low_contrast = DesignTokens.from_dict(
            {
                "palette": {
                    "primary": "#CCCCCC",
                    "on_primary": "#FFFFFF",
                    "text": "#999999",
                    "background": "#FFFFFF",
                }
            }
        )
        fails = low_contrast.validate_contrast(min_contrast=4.5)
        failed_pairs = {(fg, bg) for fg, bg, _ in fails}
        assert ("text", "background") in failed_pairs
        assert ("primary", "background") in failed_pairs
        assert ("on_primary", "primary") in failed_pairs

    def it_merges_and_applies_dotted_and_nested_overrides_without_mutating_base(self) -> None:
        base = DesignTokens.from_preset("modern_light")
        orig_primary = base.palette["primary"]
        orig_body_size = base.typography["body"].size

        updated = base.with_overrides(
            {
                "palette.primary": "#0F766E",
                "typography.body.size": 10.5,
                "typography": {"heading_1": {"family": "Georgia"}},
                "spacings.md": "14pt",
            }
        )

        # Base untouched
        assert base.palette["primary"] == orig_primary
        assert base.typography["body"].size == orig_body_size

        # Copy updated
        assert updated.palette["primary"] == RGBColor(0x0F, 0x76, 0x6E)
        assert updated.typography["body"].size == Pt(10.5)
        assert updated.typography["heading_1"].family == "Georgia"
        assert updated.typography["heading_1"].size == Pt(18)  # preserved
        assert updated.spacings["md"] == Pt(14)

        extra = DesignTokens.from_dict({"palette": {"accent": "#F59E0B"}})
        merged = updated.merge(extra)
        assert merged.palette["accent"] == RGBColor(0xF5, 0x9E, 0x0B)
        assert merged.palette["primary"] == RGBColor(0x0F, 0x76, 0x6E)

        with pytest.raises(ValueError, match="did you mean 'palette'"):
            base.with_overrides({"palete.primary": "#000000"})

    def it_extracts_tokens_from_an_existing_document(self, tmp_path: Path) -> None:
        doc = Document()
        src_tokens = DesignTokens.from_preset("corporate_navy")
        src_tokens.apply_to(doc)
        path = tmp_path / "styled.docx"
        doc.save(str(path))

        extracted = DesignTokens.from_document(path)
        assert extracted.palette["primary"] == src_tokens.palette["primary"]
        assert extracted.typography["heading_1"].family == "Georgia"
        assert extracted.typography["heading_1"].size == Pt(18)
        assert extracted.typography["body"].family == "Calibri"
        assert extracted.typography["body"].size == Pt(11)
        assert extracted.typography["code"].family == "Consolas"
