"""Design tokens for cohesive, brand-consistent Word documents.

Ported from ``power-pptx``'s :class:`DesignTokens` model and adapted to
WordprocessingML: tokens capture a document's color palette, typography
hierarchy (headings, body, caption, quote, code), and spacing scale, and
map onto named Word styles and ``word/theme/theme1.xml`` via
:func:`power_docx.design.apply_tokens` (or :meth:`DesignTokens.apply_to`).

Example::

    from power_docx import Document
    from power_docx.design import DesignTokens

    tokens = DesignTokens.from_seed("#1E40AF", harmony="analogous")
    assert tokens.validate_color_blindness("deuteranopia") == []

    doc = Document()
    tokens.apply_to(doc)
"""

from __future__ import annotations

import colorsys
import difflib
import json
import math
import os
import re
from collections.abc import Callable, Iterable, Mapping, MutableMapping
from dataclasses import dataclass, field
from pathlib import Path
from typing import IO, TYPE_CHECKING, Any, Union, cast

from power_docx.shared import Cm, Emu, Inches, Length, Mm, Pt, RGBColor, Twips

if TYPE_CHECKING:
    from power_docx.document import Document as DocumentObject

ColorSpec = Union[RGBColor, str, tuple[int, int, int], list[int]]

#: Token top-level sections accepted by :meth:`DesignTokens.from_dict`.
_SECTIONS: tuple[str, ...] = ("palette", "typography", "spacings")

#: Accepted keys inside a typography token mapping.
_TYPOGRAPHY_FIELDS: tuple[str, ...] = (
    "family",
    "size",
    "bold",
    "italic",
    "color",
    "space_before",
    "space_after",
    "line_spacing",
)

#: Bare int at or above 1pt in EMU is read as EMU (matches power-pptx convention).
_EMU_INT_THRESHOLD = 12700

#: OOXML half-point font size bounds (ST_HpsMeasure: 1pt to 1638pt in Word).
_MIN_FONT_SIZE = Pt(1)
_MAX_FONT_SIZE = Pt(1638)

_LENGTH_RE = re.compile(
    r"^\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s*(pt|in|cm|mm|twip|twips|emu)\s*$",
    re.IGNORECASE,
)

# Linearized-RGB confusion-line matrices (Brettel/Viénot-style heuristic,
# matching power-pptx's validate_color_blindness).
_CVD_MATRICES: dict[str, tuple[tuple[float, float, float], ...]] = {
    "protanopia": (
        (0.567, 0.433, 0.000),
        (0.558, 0.442, 0.000),
        (0.000, 0.242, 0.758),
    ),
    "deuteranopia": (
        (0.625, 0.375, 0.000),
        (0.700, 0.300, 0.000),
        (0.000, 0.300, 0.700),
    ),
    "tritanopia": (
        (0.950, 0.050, 0.000),
        (0.000, 0.433, 0.567),
        (0.000, 0.475, 0.525),
    ),
}

_VALID_HARMONIES: tuple[str, ...] = (
    "complementary",
    "analogous",
    "triadic",
    "monochromatic",
)

_VALID_CVD_KINDS: tuple[str, ...] = (
    "deuteranopia",
    "protanopia",
    "tritanopia",
)


# ---------------------------------------------------------------------------
# Color / contrast / CVD math
# ---------------------------------------------------------------------------


def _clamp01(x: float) -> float:
    return 0.0 if x < 0.0 else 1.0 if x > 1.0 else x


def _perceived_luminance(rgb: RGBColor) -> float:
    """Quick Rec.709 perceived brightness in [0.0, 1.0] (for light/dark polarity)."""
    return (0.2126 * rgb[0] + 0.7152 * rgb[1] + 0.0722 * rgb[2]) / 255.0


def relative_luminance(color: ColorSpec) -> float:
    """Return WCAG 2.1 relative luminance in ``[0.0, 1.0]`` for *color*."""
    rgb = _coerce_color(color, "color")
    r, g, b = rgb[0] / 255.0, rgb[1] / 255.0, rgb[2] / 255.0

    def _linearize(c: float) -> float:
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    return 0.2126 * _linearize(r) + 0.7152 * _linearize(g) + 0.0722 * _linearize(b)


def contrast_ratio(color_a: ColorSpec, color_b: ColorSpec) -> float:
    """Return WCAG 2.1 contrast ratio in ``[1.0, 21.0]`` between two colors."""
    la = relative_luminance(color_a)
    lb = relative_luminance(color_b)
    lighter, darker = (la, lb) if la >= lb else (lb, la)
    return (lighter + 0.05) / (darker + 0.05)


def _rgb_distance(a: RGBColor, b: RGBColor) -> float:
    return (
        (int(a[0]) - int(b[0])) ** 2
        + (int(a[1]) - int(b[1])) ** 2
        + (int(a[2]) - int(b[2])) ** 2
    ) ** 0.5


def _simulate_cvd(rgb: RGBColor, kind: str) -> RGBColor:
    m = _CVD_MATRICES[kind]
    r, g, b = int(rgb[0]), int(rgb[1]), int(rgb[2])

    def chan(row: tuple[float, float, float]) -> int:
        v = row[0] * r + row[1] * g + row[2] * b
        return int(max(0, min(255, round(v))))

    return RGBColor(chan(m[0]), chan(m[1]), chan(m[2]))


# ---------------------------------------------------------------------------
# Sub-token value objects
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class TypographyToken:
    """A typography token: font family, size, weight, color, and paragraph rhythm.

    Only :attr:`family` is required; unset fields leave the corresponding
    style attribute inherited or defaulted during :func:`apply_tokens`.
    """

    family: str
    size: Length | None = None
    bold: bool | None = None
    italic: bool | None = None
    color: RGBColor | None = None
    space_before: Length | None = None
    space_after: Length | None = None
    line_spacing: float | Length | None = None

    @classmethod
    def from_value(cls, value: Any) -> TypographyToken:
        """Coerce a mapping, bare font-family string, or existing token."""
        return _typography_from_value(value, "typography token")

    def to_dict(self) -> dict[str, Any]:
        """Serialize this token to a JSON/YAML-friendly dictionary."""
        out: dict[str, Any] = {"family": self.family}
        if self.size is not None:
            out["size"] = round(self.size.pt, 4)
        if self.bold is not None:
            out["bold"] = self.bold
        if self.italic is not None:
            out["italic"] = self.italic
        if self.color is not None:
            out["color"] = f"#{self.color}"
        if self.space_before is not None:
            out["space_before"] = round(self.space_before.pt, 4)
        if self.space_after is not None:
            out["space_after"] = round(self.space_after.pt, 4)
        if self.line_spacing is not None:
            if isinstance(self.line_spacing, Length):
                out["line_spacing"] = f"{round(self.line_spacing.pt, 4)}pt"
            else:
                out["line_spacing"] = self.line_spacing
        return out


# ---------------------------------------------------------------------------
# DesignTokens
# ---------------------------------------------------------------------------


def _empty_palette() -> dict[str, RGBColor]:
    return {}


def _empty_typography() -> dict[str, TypographyToken]:
    return {}


def _empty_spacings() -> dict[str, Length]:
    return {}


@dataclass
class DesignTokens:
    """Mutable bag of document design tokens (palette, typography, spacings).

    Build tokens from a dict, JSON/YAML file, built-in preset, single brand
    seed color, or an existing ``.docx`` document, then apply them to any
    :class:`~power_docx.document.Document` via :meth:`apply_to`::

        tokens = DesignTokens.from_preset("corporate_navy").with_overrides({
            "palette.primary": "#0F766E",
            "typography.body.size": 10.5,
        })
        tokens.apply_to(doc)
    """

    palette: dict[str, RGBColor] = field(default_factory=_empty_palette)
    typography: dict[str, TypographyToken] = field(default_factory=_empty_typography)
    spacings: dict[str, Length] = field(default_factory=_empty_spacings)

    # ------------------------------------------------------------------
    # Constructors
    # ------------------------------------------------------------------

    @classmethod
    def from_dict(cls, spec: Mapping[str, Any]) -> DesignTokens:
        """Build a :class:`DesignTokens` from a plain dictionary.

        Accepted top-level sections are ``palette``, ``typography``, and
        ``spacings``. Unknown section names raise :class:`ValueError` with a
        did-you-mean hint.
        """
        if not isinstance(spec, Mapping):  # pyright: ignore[reportUnnecessaryIsInstance]
            raise TypeError(f"tokens spec must be a mapping; got {type(spec).__name__}")
        for key in spec:
            if key not in _SECTIONS:
                hint = _did_you_mean(str(key), _SECTIONS)
                raise ValueError(
                    f"unknown token section {key!r}{hint}; choose from {list(_SECTIONS)}"
                )

        palette = {
            str(name): _coerce_color(value, f"palette.{name}")
            for name, value in _section(spec, "palette").items()
        }
        typography = {
            str(name): _typography_from_value(value, f"typography.{name}")
            for name, value in _section(spec, "typography").items()
        }
        spacings = {
            str(name): _coerce_length(value, f"spacings.{name}")
            for name, value in _section(spec, "spacings").items()
        }
        return cls(palette=palette, typography=typography, spacings=spacings)

    @classmethod
    def from_json(cls, source: str | os.PathLike[str] | IO[str]) -> DesignTokens:
        """Load a :class:`DesignTokens` from a JSON file path or text stream."""
        if isinstance(source, (str, os.PathLike)):
            raw_text = Path(os.fspath(source)).read_text(encoding="utf-8")
        else:
            raw_text = source.read()
        try:
            data: Any = json.loads(raw_text)
        except json.JSONDecodeError as exc:
            raise ValueError(f"invalid JSON tokens: {exc}") from exc
        if not isinstance(data, Mapping):
            raise ValueError(f"JSON tokens root must be an object; got {type(data).__name__}")
        return cls.from_dict(cast("Mapping[str, Any]", data))

    @classmethod
    def from_yaml(
        cls,
        source: str | os.PathLike[str] | IO[str],
        *,
        safe: bool = True,
    ) -> DesignTokens:
        """Load a :class:`DesignTokens` from a YAML file path or text stream.

        Requires optional dependency ``PyYAML`` (``pip install 'power-docx[yaml]'``).
        When ``safe=True`` (the default), YAML ``*alias`` expansion is rejected
        to guard against alias-expansion ("billion laughs") payloads.
        """
        try:
            import yaml as _yaml
        except ImportError as exc:  # pragma: no cover - tested via monkeypatch
            raise ImportError(
                "DesignTokens.from_yaml requires PyYAML; install with "
                "`pip install 'power-docx[yaml]'` or `pip install PyYAML`"
            ) from exc

        yaml_mod: Any = _yaml
        if isinstance(source, (str, os.PathLike)):
            raw_text = Path(os.fspath(source)).read_text(encoding="utf-8")
        else:
            raw_text = source.read()

        if safe:
            try:
                for event in yaml_mod.parse(raw_text):
                    if isinstance(event, yaml_mod.AliasEvent):
                        raise ValueError(
                            "YAML aliases are disallowed under safe=True; "
                            "expand values inline or pass safe=False for trusted files"
                        )
            except yaml_mod.YAMLError as exc:
                raise ValueError(f"invalid YAML tokens: {exc}") from exc

        try:
            data: Any = yaml_mod.safe_load(raw_text)
        except yaml_mod.YAMLError as exc:
            raise ValueError(f"invalid YAML tokens: {exc}") from exc

        if data is None:
            return cls()
        if not isinstance(data, Mapping):
            raise ValueError(f"YAML tokens root must be a mapping; got {type(data).__name__}")
        return cls.from_dict(cast("Mapping[str, Any]", data))

    @classmethod
    def from_preset(cls, name: str) -> DesignTokens:
        """Load a built-in document design preset by *name*.

        Available presets (see also :func:`available_presets`):

        * ``"modern_light"`` — clean sans-serif hierarchy with indigo primary accent.
        * ``"corporate_navy"`` — formal navy + muted slate, serif headings + sans body.
        * ``"editorial"`` — classic serif headings & body with deep burgundy accent.
        * ``"minimal_mono"`` — crisp technical specification palette with teal accent.
        * ``"vibrant"`` — bold rose primary + deep charcoal body for briefs & proposals.
        """
        spec = _PRESETS.get(name) if isinstance(name, str) else None  # pyright: ignore[reportUnnecessaryIsInstance]
        if spec is None:
            hint = (
                _did_you_mean(name.replace("-", "_").lower(), _PRESETS)
                if isinstance(name, str)  # pyright: ignore[reportUnnecessaryIsInstance]
                else ""
            )
            raise ValueError(f"unknown preset {name!r}{hint}; choose from {sorted(_PRESETS)}")
        return cls.from_dict(spec)

    @classmethod
    def from_seed(
        cls,
        seed: ColorSpec,
        harmony: str = "complementary",
        *,
        heading_font: str | None = None,
        body_font: str | None = None,
        code_font: str | None = None,
    ) -> DesignTokens:
        """Generate a deterministic, document-ready palette from one *seed* color.

        Uses HSL color-wheel harmony math ported from ``power-pptx``:

        * ``"complementary"`` — secondary at +180°, accent at +150°.
        * ``"analogous"`` — secondary at +30°, accent at -30°.
        * ``"triadic"`` — secondary at +120°, accent at +240°.
        * ``"monochromatic"`` — same hue throughout; secondary/accent vary in lightness.

        Populates ``primary``, ``secondary``, ``accent``, ``neutral``, ``muted``,
        ``surface``, ``background``, ``text``, ``on_primary``, ``lt1``, ``lt2``,
        ``positive``, ``negative``, ``success``, ``danger``, ``code_bg``, and
        ``border``.

        When *heading_font*, *body_font*, or *code_font* are omitted, ``typography``
        is left empty (matching ``power-pptx``) so callers can layer typography with
        :meth:`merge` or :meth:`with_overrides`. Supplying any of those font names
        populates a complete document typography scale immediately.
        """
        if harmony not in _VALID_HARMONIES:
            hint = _did_you_mean(str(harmony), _VALID_HARMONIES)
            raise ValueError(
                f"unknown harmony {harmony!r}{hint}; choose from {list(_VALID_HARMONIES)}"
            )

        seed_rgb = _coerce_color(seed, "seed")
        h, light, s = colorsys.rgb_to_hls(
            seed_rgb[0] / 255.0, seed_rgb[1] / 255.0, seed_rgb[2] / 255.0
        )

        def from_hsl(hue: float, lightness: float, sat: float) -> RGBColor:
            r, g, b = colorsys.hls_to_rgb(hue % 1.0, _clamp01(lightness), _clamp01(sat))
            return RGBColor(round(r * 255), round(g * 255), round(b * 255))

        def shift(deg: float, lightness: float, sat: float) -> RGBColor:
            return from_hsl(h + deg / 360.0, lightness, sat)

        if harmony == "complementary":
            sec_off, acc_off = 180.0, 150.0
        elif harmony == "analogous":
            sec_off, acc_off = 30.0, -30.0
        elif harmony == "triadic":
            sec_off, acc_off = 120.0, 240.0
        else:  # monochromatic
            sec_off, acc_off = 0.0, 0.0

        primary = seed_rgb
        if harmony == "monochromatic":
            secondary = from_hsl(h, light + 0.18, s)
            accent = from_hsl(h, light - 0.18, s)
        else:
            secondary = shift(sec_off, light, s)
            accent = shift(acc_off, light, s)

        neutral = from_hsl(h, 0.16, s * 0.18)
        muted = from_hsl(h, 0.45, s * 0.22)
        surface = from_hsl(h, 0.97, s * 0.10)
        lt1 = RGBColor(0xFF, 0xFF, 0xFF)
        lt2 = from_hsl(h, 0.92, s * 0.15)
        border = from_hsl(h, 0.84, s * 0.16)
        background = lt1
        text = neutral
        on_primary = (
            RGBColor(0xFF, 0xFF, 0xFF)
            if _perceived_luminance(primary) < 0.5
            else RGBColor(0x10, 0x10, 0x10)
        )

        # Hue-anchored semantic colors for legibility regardless of brand hue.
        positive = from_hsl(145.0 / 360.0, 0.34, 0.65)
        negative = from_hsl(0.0, 0.44, 0.70)

        palette: dict[str, RGBColor] = {
            "primary": primary,
            "secondary": secondary,
            "accent": accent,
            "neutral": neutral,
            "muted": muted,
            "surface": surface,
            "background": background,
            "text": text,
            "on_primary": on_primary,
            "lt1": lt1,
            "lt2": lt2,
            "code_bg": surface,
            "border": border,
            "positive": positive,
            "negative": negative,
            "success": positive,
            "danger": negative,
        }

        typography: dict[str, TypographyToken] = {}
        if heading_font is not None or body_font is not None or code_font is not None:
            h_fam = heading_font or body_font or "Calibri"
            b_fam = body_font or heading_font or "Calibri"
            c_fam = code_font or "Consolas"
            typography = _default_doc_typography(h_fam, b_fam, c_fam)

        return cls(palette=palette, typography=typography)

    @classmethod
    def from_document(cls, doc_or_path: DocumentObject | str | os.PathLike[str]) -> DesignTokens:
        """Extract :class:`DesignTokens` from an existing ``.docx`` document or path.

        Reads colors and major/minor fonts from ``word/theme/theme1.xml`` when
        present, and inspects existing named styles (``Heading 1–3``, ``Body`` /
        ``Normal``, ``Caption``, ``Quote``, ``Code``) for explicit typography.
        """
        from power_docx.api import Document as open_document
        from power_docx.styles.style import ParagraphStyle

        doc: DocumentObject = (
            open_document(os.fspath(doc_or_path))
            if isinstance(doc_or_path, (str, os.PathLike))
            else doc_or_path
        )

        palette: dict[str, RGBColor] = {}
        major_font: str | None = None
        minor_font: str | None = None

        theme = doc.theme
        if theme is not None:
            colors = theme.colors
            slot_map = (
                ("accent1", "primary"),
                ("accent2", "secondary"),
                ("accent3", "accent"),
                ("dk1", "neutral"),
                ("dk1", "text"),
                ("lt1", "background"),
                ("lt1", "lt1"),
                ("lt2", "surface"),
                ("lt2", "lt2"),
                ("accent6", "muted"),
                ("accent4", "positive"),
                ("accent4", "success"),
                ("accent5", "negative"),
                ("accent5", "danger"),
            )
            for theme_slot, token_name in slot_map:
                rgb = colors.get(theme_slot)
                if rgb is not None:
                    palette[token_name] = rgb
            if "primary" in palette:
                palette["on_primary"] = (
                    RGBColor(0xFF, 0xFF, 0xFF)
                    if _perceived_luminance(palette["primary"]) < 0.5
                    else RGBColor(0x10, 0x10, 0x10)
                )
            major_font = theme.fonts.major
            minor_font = theme.fonts.minor

        typography: dict[str, TypographyToken] = {}
        style_slots = (
            ("title", ("Title",), major_font),
            ("subtitle", ("Subtitle",), minor_font),
            ("heading_1", ("Heading 1",), major_font),
            ("heading_2", ("Heading 2",), major_font),
            ("heading_3", ("Heading 3",), major_font),
            ("body", ("Body", "Body Text", "Normal"), minor_font),
            ("caption", ("Caption",), minor_font),
            ("quote", ("Quote",), minor_font),
            ("code", ("Code",), None),
        )
        for slot_name, candidates, fallback_family in style_slots:
            for style_name in candidates:
                if style_name not in doc.styles:
                    continue
                style_obj = doc.styles[style_name]
                if not isinstance(style_obj, ParagraphStyle):
                    continue
                font = style_obj.font
                pfmt: Any = style_obj.paragraph_format
                family = font.name or fallback_family
                if family is None:
                    continue
                ls_raw: Any = pfmt.line_spacing
                ls_val: float | Length | None = (
                    ls_raw if isinstance(ls_raw, (int, float, Length)) else None
                )
                sb_raw: Any = pfmt.space_before
                sa_raw: Any = pfmt.space_after
                typography[slot_name] = TypographyToken(
                    family=family,
                    size=font.size,
                    bold=font.bold,
                    italic=font.italic,
                    color=font.color.rgb,
                    space_before=sb_raw if isinstance(sb_raw, Length) else None,
                    space_after=sa_raw if isinstance(sa_raw, Length) else None,
                    line_spacing=ls_val,
                )
                break

        return cls(palette=palette, typography=typography)

    # ------------------------------------------------------------------
    # Validation
    # ------------------------------------------------------------------

    def validate_color_blindness(self, kind: str) -> list[tuple[str, str]]:
        """Return palette color pairs likely confusable under color-vision deficiency *kind*.

        Simulates ``"deuteranopia"``, ``"protanopia"``, or ``"tritanopia"`` using
        confusion-line matrices (ported directly from ``power-pptx``) and reports
        pairs of distinct palette colors (normal sRGB distance >= 24) whose
        simulated distance collapses to ``<= 0.5 * normal`` and ``< 120.0``.

        Returns alphabetically sorted ``(name_a, name_b)`` tuples; an empty list
        means no confusable pairs were detected. A heuristic aid, not a clinical tool.
        """
        if kind not in _VALID_CVD_KINDS:
            hint = _did_you_mean(str(kind), _VALID_CVD_KINDS)
            raise ValueError(f"unknown kind {kind!r}{hint}; choose from {list(_VALID_CVD_KINDS)}")

        names = sorted(self.palette)
        confusable: list[tuple[str, str]] = []
        for i, a in enumerate(names):
            for b in names[i + 1 :]:
                ra, rb = self.palette[a], self.palette[b]
                normal = _rgb_distance(ra, rb)
                if normal < 24.0:
                    continue
                sim = _rgb_distance(_simulate_cvd(ra, kind), _simulate_cvd(rb, kind))
                if sim <= 0.5 * normal and sim < 120.0:
                    confusable.append((a, b))
        return confusable

    def validate_contrast(self, *, min_contrast: float = 4.5) -> list[tuple[str, str, float]]:
        """Check WCAG 2.1 contrast of standard foreground/background palette pairs.

        Returns a list of ``(fg_name, bg_name, ratio)`` tuples for pairs present
        in :attr:`palette` whose contrast ratio falls below *min_contrast*
        (default ``4.5`` for WCAG AA body text).
        """
        bg_key = "background" if "background" in self.palette else "lt1"
        pairs: list[tuple[str, str]] = []
        if bg_key in self.palette:
            for fg in ("text", "neutral", "primary", "positive", "negative"):
                if fg in self.palette:
                    pairs.append((fg, bg_key))
        if "on_primary" in self.palette and "primary" in self.palette:
            pairs.append(("on_primary", "primary"))

        failures: list[tuple[str, str, float]] = []
        seen: set[tuple[str, str]] = set()
        for fg, bg in pairs:
            if (fg, bg) in seen:
                continue
            seen.add((fg, bg))
            ratio = contrast_ratio(self.palette[fg], self.palette[bg])
            if ratio < min_contrast:
                failures.append((fg, bg, round(ratio, 2)))
        return failures

    # ------------------------------------------------------------------
    # Composition & application
    # ------------------------------------------------------------------

    def merge(self, other: DesignTokens) -> DesignTokens:
        """Return a new :class:`DesignTokens` with *other* layered over *self*."""
        return DesignTokens(
            palette={**self.palette, **other.palette},
            typography={**self.typography, **other.typography},
            spacings={**self.spacings, **other.spacings},
        )

    def with_overrides(self, overrides: Mapping[str, Any]) -> DesignTokens:
        """Return a copy of *self* with dotted-path or nested-dict *overrides* applied.

        Examples::

            tokens.with_overrides({
                "palette.primary": "#0F766E",
                "typography.body.size": 10.5,
                "spacings.md": "12pt",
            })
        """
        if not isinstance(overrides, Mapping):  # pyright: ignore[reportUnnecessaryIsInstance]
            raise ValueError(
                "token overrides must be a mapping of dotted paths (or nested dicts) to values; "
                f"got {type(overrides).__name__}"
            )
        flat = _flatten_overrides(overrides)
        palette = dict(self.palette)
        typography = dict(self.typography)
        spacings = dict(self.spacings)
        bins: dict[str, MutableMapping[str, Any]] = {
            "palette": palette,
            "typography": typography,
            "spacings": spacings,
        }
        for key, value in flat.items():
            _apply_override(bins, key, value)
        return DesignTokens(palette=palette, typography=typography, spacings=spacings)

    def apply_to(
        self,
        doc: DocumentObject,
        *,
        update_theme: bool = True,
        create_missing: bool = True,
    ) -> list[str]:
        """Apply these tokens to *doc*'s named styles and theme.

        Delegates to :func:`power_docx.design.style.apply_tokens` and returns the
        list of style names created or updated.
        """
        from power_docx.design.style import apply_tokens

        return apply_tokens(
            doc,
            self,
            update_theme=update_theme,
            create_missing=create_missing,
        )

    def to_dict(self) -> dict[str, Any]:
        """Serialize this token set into a JSON/YAML-friendly dictionary."""
        return {
            "palette": {name: f"#{rgb}" for name, rgb in self.palette.items()},
            "typography": {name: tok.to_dict() for name, tok in self.typography.items()},
            "spacings": {name: round(val.pt, 4) for name, val in self.spacings.items()},
        }


# ---------------------------------------------------------------------------
# Coercion & override helpers
# ---------------------------------------------------------------------------


def _did_you_mean(word: str, candidates: Iterable[str], *, cutoff: float = 0.6) -> str:
    matches = difflib.get_close_matches(word, list(candidates), n=1, cutoff=cutoff)
    return f" (did you mean {matches[0]!r}?)" if matches else ""


def _section(spec: Mapping[str, Any], name: str) -> Mapping[str, Any]:
    raw = spec.get(name)
    if raw is None:
        return {}
    if not isinstance(raw, Mapping):
        raise TypeError(f"{name}: expected a mapping; got {type(raw).__name__}")
    return cast("Mapping[str, Any]", raw)


def _reject_unknown_keys(
    mapping: Mapping[str, Any],
    allowed: Iterable[str],
    path: str,
    label: str,
) -> None:
    allowed_set = set(allowed)
    for key in mapping:
        if key not in allowed_set:
            hint = _did_you_mean(str(key), allowed_set)
            raise ValueError(
                f"{path}: unknown {label} field {key!r}{hint}; choose from {sorted(allowed_set)}"
            )


def _coerce_color(value: Any, path: str = "color") -> RGBColor:
    if isinstance(value, RGBColor):
        return value
    if isinstance(value, str):
        s = value.strip().lstrip("#")
        if len(s) != 6:
            raise ValueError(
                f"{path}: color hex string must be 6 digits (e.g. '#3B5BDB'); got {value!r}"
            )
        try:
            return RGBColor.from_string(s)
        except ValueError as exc:
            raise ValueError(f"{path}: invalid color hex string {value!r}: {exc}") from exc
    if isinstance(value, (tuple, list)):
        seq = cast("tuple[Any, ...] | list[Any]", value)
        if len(seq) == 3:
            channels: list[int] = []
            for c in seq:
                if not isinstance(c, int) or isinstance(c, bool):
                    raise TypeError(
                        f"{path}: color 3-tuple must contain ints in [0, 255]; got {value!r}"
                    )
                channels.append(c)
            return RGBColor(channels[0], channels[1], channels[2])
    raise TypeError(
        f"{path}: expected RGBColor, '#RRGGBB' hex string, or 3-tuple of ints; got {value!r}"
    )


def _coerce_number(value: Any, path: str) -> float:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise TypeError(f"{path}: expected a number; got {type(value).__name__}")
    fval = float(value)
    if not math.isfinite(fval):
        raise ValueError(f"{path}: number must be finite; got {value!r}")
    return fval


def _coerce_length(value: Any, path: str, *, allow_zero: bool = True) -> Length:
    if isinstance(value, Length):
        if (not allow_zero and int(value) <= 0) or int(value) < 0:
            raise ValueError(f"{path}: length must be non-negative; got {value!r}")
        return value
    if isinstance(value, str):
        m = _LENGTH_RE.match(value)
        if not m:
            raise ValueError(
                f"{path}: invalid length string {value!r}; expected e.g. '11pt', '0.5in', '12mm'"
            )
        num = float(m.group(1))
        unit = m.group(2).lower()
        if (not allow_zero and num <= 0) or num < 0:
            raise ValueError(f"{path}: length must be positive/non-negative; got {value!r}")
        if unit == "pt":
            return Pt(num)
        if unit == "in":
            return Inches(num)
        if unit == "cm":
            return Cm(num)
        if unit == "mm":
            return Mm(num)
        if unit in ("twip", "twips"):
            return Twips(num)
        return Emu(int(round(num)))
    if isinstance(value, bool):
        raise TypeError(f"{path}: expected a Length or number of points; got bool")
    if isinstance(value, int):
        if (not allow_zero and value <= 0) or value < 0:
            raise ValueError(f"{path}: length must be non-negative; got {value!r}")
        if value >= _EMU_INT_THRESHOLD:
            return Emu(value)
        return Pt(value)
    if isinstance(value, float):
        fval = _coerce_number(value, path)
        if (not allow_zero and fval <= 0) or fval < 0:
            raise ValueError(f"{path}: length must be non-negative; got {value!r}")
        return Pt(fval)
    raise TypeError(
        f"{path}: expected Length, unit string (e.g. '11pt'), or number of points; "
        f"got {type(value).__name__}"
    )


def _coerce_line_spacing(value: Any, path: str) -> float | Length:
    if isinstance(value, Length):
        if int(value) <= 0:
            raise ValueError(f"{path}: line_spacing must be positive; got {value!r}")
        return value
    if isinstance(value, str):
        return _coerce_length(value, path, allow_zero=False)
    num = _coerce_number(value, path)
    if num <= 0:
        raise ValueError(f"{path}: line_spacing multiplier must be positive; got {value!r}")
    return num


def _coerce_typography_field(field_name: str, value: Any, path: str) -> Any:
    if field_name == "family":
        if not isinstance(value, str) or not value.strip():
            raise ValueError(f"{path}: font family must be a non-empty string; got {value!r}")
        return value.strip()
    if value is None:
        return None
    if field_name == "size":
        length = _coerce_length(value, path, allow_zero=False)
        if int(length) < int(_MIN_FONT_SIZE) or int(length) > int(_MAX_FONT_SIZE):
            raise ValueError(
                f"{path}: font size must be between 1pt and 1638pt; got {length.pt}pt"
            )
        return length
    if field_name in ("bold", "italic"):
        if not isinstance(value, bool):
            raise TypeError(f"{path}: expected bool; got {type(value).__name__}")
        return value
    if field_name == "color":
        return _coerce_color(value, path)
    if field_name in ("space_before", "space_after"):
        return _coerce_length(value, path, allow_zero=True)
    if field_name == "line_spacing":
        return _coerce_line_spacing(value, path)
    raise ValueError(f"{path}: unknown typography field {field_name!r}")


def _typography_from_value(value: Any, path: str) -> TypographyToken:
    if isinstance(value, TypographyToken):
        return value
    if isinstance(value, str):
        return TypographyToken(family=_coerce_typography_field("family", value, path))
    if isinstance(value, Mapping):
        val_map = cast("Mapping[str, Any]", value)
        _reject_unknown_keys(val_map, _TYPOGRAPHY_FIELDS, path, "typography")
        if "family" not in val_map:
            raise ValueError(f"{path}: typography token requires a non-empty 'family' string")
        kwargs = {
            name: _coerce_typography_field(name, val_map[name], f"{path}.{name}")
            for name in _TYPOGRAPHY_FIELDS
            if name in val_map
        }
        return TypographyToken(**kwargs)
    raise TypeError(f"{path}: cannot build TypographyToken from {type(value).__name__}")


def _typography_with_field(
    base: TypographyToken, field_name: str, value: Any, path: str
) -> TypographyToken:
    if field_name not in _TYPOGRAPHY_FIELDS:
        hint = _did_you_mean(field_name, _TYPOGRAPHY_FIELDS)
        raise ValueError(
            f"unknown typography field {field_name!r}{hint}; "
            f"choose from {sorted(_TYPOGRAPHY_FIELDS)}"
        )
    fields: dict[str, Any] = {
        "family": base.family,
        "size": base.size,
        "bold": base.bold,
        "italic": base.italic,
        "color": base.color,
        "space_before": base.space_before,
        "space_after": base.space_after,
        "line_spacing": base.line_spacing,
    }
    fields[field_name] = _coerce_typography_field(field_name, value, path)
    return TypographyToken(**fields)


_SLOT_COERCERS: Mapping[str, Callable[[Any, str], Any]] = {
    "palette": _coerce_color,
    "typography": _typography_from_value,
    "spacings": _coerce_length,
}


def _is_nested_override(value: Any) -> bool:
    return (
        isinstance(value, Mapping)
        and not isinstance(value, (RGBColor, TypographyToken, Length))
    )


def _flatten_overrides(overrides: Mapping[str, Any], _prefix: str = "") -> dict[str, Any]:
    flat: dict[str, Any] = {}
    for key, value in overrides.items():
        if not isinstance(key, str) or not key:  # pyright: ignore[reportUnnecessaryIsInstance]
            where = f" under {_prefix!r}" if _prefix else ""
            raise ValueError(f"override keys must be non-empty strings; got {key!r}{where}")
        path = f"{_prefix}.{key}" if _prefix else key
        if _is_nested_override(value):
            flat.update(_flatten_overrides(cast("Mapping[str, Any]", value), path))
        else:
            flat[path] = value
    return flat


def _apply_override(
    bins: Mapping[str, MutableMapping[str, Any]], key: str, value: Any
) -> None:
    parts = key.split(".")
    if len(parts) < 2:
        raise ValueError(
            f"override key {key!r} must be dotted, e.g. 'palette.primary' or "
            "'typography.body.size'"
        )
    category = parts[0]
    target = bins.get(category)
    if target is None:
        hint = _did_you_mean(category, bins)
        raise ValueError(
            f"unknown override category {category!r}{hint}; choose from {sorted(bins)}"
        )
    if len(parts) > 3:
        raise ValueError(
            f"override key {key!r} is too deep; expected 'category.slot' or 'category.slot.field'"
        )
    if len(parts) == 2:
        target[parts[1]] = _SLOT_COERCERS[category](value, key)
        return
    if category != "typography":
        raise ValueError(f"sub-field override {key!r} is only supported on 'typography'")
    existing = target.get(parts[1])
    base = (
        existing if isinstance(existing, TypographyToken) else TypographyToken(family="Calibri")
    )
    target[parts[1]] = _typography_with_field(base, parts[2], value, key)


# ---------------------------------------------------------------------------
# Built-in Word-tuned presets
# ---------------------------------------------------------------------------


def _default_doc_typography(
    heading_family: str,
    body_family: str,
    code_family: str = "Consolas",
) -> dict[str, TypographyToken]:
    return {
        "title": TypographyToken(
            family=heading_family, size=Pt(24), bold=True, space_after=Pt(6)
        ),
        "subtitle": TypographyToken(
            family=body_family, size=Pt(13), italic=False, space_after=Pt(12)
        ),
        "heading_1": TypographyToken(
            family=heading_family,
            size=Pt(18),
            bold=True,
            space_before=Pt(16),
            space_after=Pt(6),
        ),
        "heading_2": TypographyToken(
            family=heading_family,
            size=Pt(14),
            bold=True,
            space_before=Pt(12),
            space_after=Pt(4),
        ),
        "heading_3": TypographyToken(
            family=heading_family,
            size=Pt(12),
            bold=True,
            space_before=Pt(8),
            space_after=Pt(2),
        ),
        "body": TypographyToken(
            family=body_family,
            size=Pt(11),
            space_after=Pt(6),
            line_spacing=1.15,
        ),
        "caption": TypographyToken(
            family=body_family,
            size=Pt(9),
            italic=True,
            bold=False,
            space_before=Pt(4),
            space_after=Pt(8),
        ),
        "quote": TypographyToken(
            family=body_family,
            size=Pt(10.5),
            italic=True,
            space_before=Pt(6),
            space_after=Pt(6),
            line_spacing=1.15,
        ),
        "code": TypographyToken(
            family=code_family,
            size=Pt(9.5),
            space_before=Pt(4),
            space_after=Pt(6),
            line_spacing=1.15,
        ),
    }


def _preset_typography_dict(
    heading_family: str,
    body_family: str,
    code_family: str = "Consolas",
) -> dict[str, dict[str, Any]]:
    return {
        name: tok.to_dict()
        for name, tok in _default_doc_typography(heading_family, body_family, code_family).items()
    }


_PRESETS: Mapping[str, Mapping[str, Any]] = {
    "modern_light": {
        "palette": {
            "primary": "#2B4ACB",
            "secondary": "#1E3A8A",
            "accent": "#0E7490",
            "neutral": "#1F2933",
            "text": "#1F2933",
            "muted": "#52606D",
            "surface": "#F5F7FA",
            "background": "#FFFFFF",
            "on_primary": "#FFFFFF",
            "lt1": "#FFFFFF",
            "lt2": "#E4E7EB",
            "code_bg": "#F5F7FA",
            "border": "#CBD2D9",
            "positive": "#0B7A57",
            "negative": "#C92A2A",
            "success": "#0B7A57",
            "danger": "#C92A2A",
        },
        "typography": _preset_typography_dict("Calibri", "Calibri", "Consolas"),
        "spacings": {"xs": Pt(4), "sm": Pt(6), "md": Pt(12), "lg": Pt(24)},
    },
    "corporate_navy": {
        "palette": {
            "primary": "#0B2545",
            "secondary": "#13315C",
            "accent": "#1B6B93",
            "neutral": "#1C2833",
            "text": "#1C2833",
            "muted": "#51606E",
            "surface": "#F2F5F8",
            "background": "#FFFFFF",
            "on_primary": "#FFFFFF",
            "lt1": "#FFFFFF",
            "lt2": "#D6DDE5",
            "code_bg": "#F2F5F8",
            "border": "#BCC8D4",
            "positive": "#1B6B52",
            "negative": "#A22B2B",
            "success": "#1B6B52",
            "danger": "#A22B2B",
        },
        "typography": _preset_typography_dict("Georgia", "Calibri", "Consolas"),
        "spacings": {"xs": Pt(4), "sm": Pt(6), "md": Pt(12), "lg": Pt(24)},
    },
    "editorial": {
        "palette": {
            "primary": "#7C1D2F",
            "secondary": "#2C3E50",
            "accent": "#9A3412",
            "neutral": "#1A1A1A",
            "text": "#1A1A1A",
            "muted": "#555555",
            "surface": "#FAF8F5",
            "background": "#FFFFFF",
            "on_primary": "#FFFFFF",
            "lt1": "#FFFFFF",
            "lt2": "#EAE4DC",
            "code_bg": "#F6F3EE",
            "border": "#D4CCC1",
            "positive": "#1E6B45",
            "negative": "#9B1C1C",
            "success": "#1E6B45",
            "danger": "#9B1C1C",
        },
        "typography": _preset_typography_dict("Georgia", "Georgia", "Courier New"),
        "spacings": {"xs": Pt(4), "sm": Pt(6), "md": Pt(14), "lg": Pt(28)},
    },
    "minimal_mono": {
        "palette": {
            "primary": "#0F766E",
            "secondary": "#1E293B",
            "accent": "#0369A1",
            "neutral": "#0F172A",
            "text": "#0F172A",
            "muted": "#475569",
            "surface": "#F8FAFC",
            "background": "#FFFFFF",
            "on_primary": "#FFFFFF",
            "lt1": "#FFFFFF",
            "lt2": "#E2E8F0",
            "code_bg": "#F1F5F9",
            "border": "#CBD5E1",
            "positive": "#15803D",
            "negative": "#B91C1C",
            "success": "#15803D",
            "danger": "#B91C1C",
        },
        "typography": _preset_typography_dict("Calibri", "Calibri", "Consolas"),
        "spacings": {"xs": Pt(3), "sm": Pt(6), "md": Pt(12), "lg": Pt(20)},
    },
    "vibrant": {
        "palette": {
            "primary": "#BE123C",
            "secondary": "#312E81",
            "accent": "#0284C7",
            "neutral": "#22223B",
            "text": "#22223B",
            "muted": "#5A566B",
            "surface": "#FFF8F5",
            "background": "#FFFFFF",
            "on_primary": "#FFFFFF",
            "lt1": "#FFFFFF",
            "lt2": "#FFE4E6",
            "code_bg": "#FDF2F4",
            "border": "#F3C6CF",
            "positive": "#047857",
            "negative": "#B91C1C",
            "success": "#047857",
            "danger": "#B91C1C",
        },
        "typography": _preset_typography_dict("Calibri", "Calibri", "Consolas"),
        "spacings": {"xs": Pt(4), "sm": Pt(6), "md": Pt(12), "lg": Pt(24)},
    },
}


def available_presets() -> tuple[str, ...]:
    """Return sorted names of built-in :meth:`DesignTokens.from_preset` presets."""
    return tuple(sorted(_PRESETS))
