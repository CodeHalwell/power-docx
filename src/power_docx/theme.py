"""Reader and writer for WordprocessingML theme parts (``word/theme/theme1.xml``).

Access the active document's theme via :attr:`Document.theme`::

    from power_docx import Document
    from power_docx.enum.dml import MSO_THEME_COLOR

    doc = Document()
    accent1 = doc.theme.colors[MSO_THEME_COLOR.ACCENT_1]
    major_font = doc.theme.fonts.major
    minor_font = doc.theme.fonts.minor

Mutations persist on ``doc.save(...)`` and immediately reflect in style/font
resolution and page-estimation measurement.
"""

from __future__ import annotations

from collections.abc import Iterator
from typing import TYPE_CHECKING, Any, Union, cast

from power_docx.enum.dml import MSO_THEME_COLOR
from power_docx.oxml.ns import qn
from power_docx.oxml.parser import OxmlElement
from power_docx.shared import ElementProxy, RGBColor

if TYPE_CHECKING:
    from power_docx.oxml.theme import CT_OfficeStyleSheet
    from power_docx.oxml.xmlchemy import BaseOxmlElement
    from power_docx.parts.theme import ThemePart

ThemeColorKey = Union[MSO_THEME_COLOR, str]
ColorLike = Union[RGBColor, str, tuple[int, int, int], list[int]]

# Canonical <a:clrScheme> child sequence per ECMA-376 CT_ColorScheme.
_CLR_SCHEME_SLOTS: tuple[str, ...] = (
    "dk1",
    "lt1",
    "dk2",
    "lt2",
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
    "hlink",
    "folHlink",
)

# Map both DrawingML canonical names and WordprocessingML ST_ThemeColor names
# (as used by MSO_THEME_COLOR.xml_value) to canonical <a:clrScheme> element names.
_SLOT_ALIASES: dict[str, str] = {
    "dk1": "dk1",
    "dark1": "dk1",
    "tx1": "dk1",
    "text1": "dk1",
    "lt1": "lt1",
    "light1": "lt1",
    "bg1": "lt1",
    "background1": "lt1",
    "dk2": "dk2",
    "dark2": "dk2",
    "tx2": "dk2",
    "text2": "dk2",
    "lt2": "lt2",
    "light2": "lt2",
    "bg2": "lt2",
    "background2": "lt2",
    "accent1": "accent1",
    "accent2": "accent2",
    "accent3": "accent3",
    "accent4": "accent4",
    "accent5": "accent5",
    "accent6": "accent6",
    "hlink": "hlink",
    "hyperlink": "hlink",
    "folhlink": "folHlink",
    "followedhyperlink": "folHlink",
}

_MSO_TO_SLOT: dict[MSO_THEME_COLOR, str] = {
    MSO_THEME_COLOR.DARK_1: "dk1",
    MSO_THEME_COLOR.TEXT_1: "dk1",
    MSO_THEME_COLOR.LIGHT_1: "lt1",
    MSO_THEME_COLOR.BACKGROUND_1: "lt1",
    MSO_THEME_COLOR.DARK_2: "dk2",
    MSO_THEME_COLOR.TEXT_2: "dk2",
    MSO_THEME_COLOR.LIGHT_2: "lt2",
    MSO_THEME_COLOR.BACKGROUND_2: "lt2",
    MSO_THEME_COLOR.ACCENT_1: "accent1",
    MSO_THEME_COLOR.ACCENT_2: "accent2",
    MSO_THEME_COLOR.ACCENT_3: "accent3",
    MSO_THEME_COLOR.ACCENT_4: "accent4",
    MSO_THEME_COLOR.ACCENT_5: "accent5",
    MSO_THEME_COLOR.ACCENT_6: "accent6",
    MSO_THEME_COLOR.HYPERLINK: "hlink",
    MSO_THEME_COLOR.FOLLOWED_HYPERLINK: "folHlink",
}


def _resolve_slot_name(key: ThemeColorKey) -> str:
    """Resolve an ``MSO_THEME_COLOR`` or string slot name to a canonical ``<a:clrScheme>`` tag."""
    if isinstance(key, MSO_THEME_COLOR):
        slot = _MSO_TO_SLOT.get(key)
        if slot is None:
            raise ValueError(f"{key!r} does not map to a <a:clrScheme> slot")
        return slot
    if isinstance(key, str):  # pyright: ignore[reportUnnecessaryIsInstance]
        canonical = _SLOT_ALIASES.get(key.strip().lower())
        if canonical is not None:
            return canonical
        raise KeyError(
            f"unknown theme color slot {key!r}; choose from {list(_CLR_SCHEME_SLOTS)}"
        )
    raise TypeError(
        f"theme color key must be MSO_THEME_COLOR or str, got {type(key).__name__!r}"
    )


def _coerce_rgb(value: Any) -> RGBColor:
    """Coerce *value* (``RGBColor``, ``'#RRGGBB'``, ``'RRGGBB'``, or 3-tuple) to ``RGBColor``."""
    if isinstance(value, RGBColor):
        return value
    if isinstance(value, str):
        s = value.strip().lstrip("#")
        if len(s) != 6:
            raise ValueError(
                f"color hex string must be 6 hex digits (e.g. '#3B5BDB'); got {value!r}"
            )
        try:
            return RGBColor.from_string(s)
        except ValueError as exc:
            raise ValueError(f"invalid color hex string {value!r}: {exc}") from exc
    if isinstance(value, (tuple, list)):
        seq = cast("tuple[Any, ...] | list[Any]", value)
        if len(seq) == 3:
            channels: list[int] = []
            for c in seq:
                if not isinstance(c, int) or isinstance(c, bool):
                    raise TypeError(
                        f"color 3-tuple must contain ints in [0, 255]; got {value!r}"
                    )
                channels.append(c)
            return RGBColor(channels[0], channels[1], channels[2])
    raise TypeError(
        f"expected RGBColor, '#RRGGBB' string, or 3-tuple of ints; got {value!r}"
    )


def _read_slot_rgb(slot_elm: BaseOxmlElement) -> RGBColor | None:
    """Extract an ``RGBColor`` from a ``<a:clrScheme>`` slot child element."""
    srgb = slot_elm.find(qn("a:srgbClr"))
    if srgb is not None:
        val = srgb.get("val")
        if val and len(val) == 6:
            try:
                return RGBColor.from_string(val)
            except ValueError:
                return None

    sys_clr = slot_elm.find(qn("a:sysClr"))
    if sys_clr is not None:
        last = sys_clr.get("lastClr")
        if last and len(last) == 6:
            try:
                return RGBColor.from_string(last)
            except ValueError:
                return None

    return None


def _insert_clr_scheme_slot(
    clr_scheme: BaseOxmlElement, slot_elm: BaseOxmlElement, slot_name: str
) -> None:
    """Insert *slot_elm* at its ECMA-376 ``CT_ColorScheme`` schema position."""
    target_idx = _CLR_SCHEME_SLOTS.index(slot_name)
    for child in list(clr_scheme):
        local = str(child.tag).rsplit("}", 1)[-1]
        if local == "extLst":
            child.addprevious(slot_elm)
            return
        if local in _CLR_SCHEME_SLOTS and _CLR_SCHEME_SLOTS.index(local) > target_idx:
            child.addprevious(slot_elm)
            return
    clr_scheme.append(slot_elm)


class ThemeColors:
    """Dict-like read/write view of a theme's ``<a:clrScheme>`` palette.

    Keys may be :class:`~power_docx.enum.dml.MSO_THEME_COLOR` members (such as
    ``MSO_THEME_COLOR.ACCENT_1`` or ``MSO_THEME_COLOR.BACKGROUND_1``) or string
    slot names (``"accent1"``, ``"dk1"``, ``"lt1"``, ``"hlink"``, etc.).
    """

    def __init__(self, theme_elm: CT_OfficeStyleSheet) -> None:
        self._theme_elm = theme_elm

    @property
    def name(self) -> str:
        """The ``name`` attribute on ``<a:clrScheme>``, or ``""`` if unset."""
        clr_scheme = self._theme_elm.clrScheme
        if clr_scheme is None:
            return ""
        return str(clr_scheme.get("name") or "")

    @name.setter
    def name(self, value: str) -> None:
        clr_scheme = self._theme_elm.clrScheme
        if clr_scheme is None:
            raise ValueError("theme has no <a:clrScheme>; cannot set color scheme name")
        clr_scheme.set("name", value)

    def __getitem__(self, key: ThemeColorKey) -> RGBColor:
        rgb = self.get(key)
        if rgb is None:
            raise KeyError(key)
        return rgb

    def __setitem__(self, key: ThemeColorKey, value: ColorLike) -> None:
        slot_name = _resolve_slot_name(key)
        rgb = _coerce_rgb(value)
        clr_scheme = self._theme_elm.clrScheme
        if clr_scheme is None:
            raise ValueError("theme has no <a:clrScheme>; cannot write color slot")

        slot_elm = cast("BaseOxmlElement | None", clr_scheme.find(qn(f"a:{slot_name}")))
        if slot_elm is None:
            slot_elm = cast("BaseOxmlElement", OxmlElement(f"a:{slot_name}"))
            _insert_clr_scheme_slot(clr_scheme, slot_elm, slot_name)

        for child in list(slot_elm):
            slot_elm.remove(child)
        srgb = OxmlElement("a:srgbClr")
        srgb.set("val", f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}")
        slot_elm.append(srgb)

    def get(self, key: ThemeColorKey, default: RGBColor | None = None) -> RGBColor | None:
        """Return the ``RGBColor`` for *key*, or *default* if absent/unresolvable."""
        try:
            slot_name = _resolve_slot_name(key)
        except (KeyError, ValueError):
            return default
        clr_scheme = self._theme_elm.clrScheme
        if clr_scheme is None:
            return default
        slot_elm = cast("BaseOxmlElement | None", clr_scheme.find(qn(f"a:{slot_name}")))
        if slot_elm is None:
            return default
        rgb = _read_slot_rgb(slot_elm)
        return rgb if rgb is not None else default

    def __contains__(self, key: object) -> bool:
        if not isinstance(key, (MSO_THEME_COLOR, str)):
            return False
        return self.get(key) is not None

    def __iter__(self) -> Iterator[str]:
        for slot in _CLR_SCHEME_SLOTS:
            if self.get(slot) is not None:
                yield slot

    def __len__(self) -> int:
        return sum(1 for _ in self)

    def keys(self) -> list[str]:
        """Canonical slot names present in ``<a:clrScheme>``."""
        return list(self)

    def items(self) -> list[tuple[str, RGBColor]]:
        """List of ``(slot_name, RGBColor)`` pairs in schema order."""
        out: list[tuple[str, RGBColor]] = []
        for slot in _CLR_SCHEME_SLOTS:
            rgb = self.get(slot)
            if rgb is not None:
                out.append((slot, rgb))
        return out

    def as_dict(self) -> dict[str, RGBColor]:
        """Return a plain dict mapping canonical slot names to ``RGBColor``."""
        return dict(self.items())


class ThemeFonts:
    """Read/write view of a theme's ``<a:fontScheme>`` (major/heading & minor/body fonts)."""

    def __init__(self, theme_elm: CT_OfficeStyleSheet) -> None:
        self._theme_elm = theme_elm

    @property
    def name(self) -> str:
        """The ``name`` attribute on ``<a:fontScheme>``, or ``""`` if unset."""
        font_scheme = self._theme_elm.fontScheme
        if font_scheme is None:
            return ""
        return str(font_scheme.get("name") or "")

    @name.setter
    def name(self, value: str) -> None:
        font_scheme = self._theme_elm.fontScheme
        if font_scheme is None:
            raise ValueError("theme has no <a:fontScheme>; cannot set font scheme name")
        font_scheme.set("name", value)

    @property
    def major(self) -> str | None:
        """The *major* (heading) Latin typeface, or ``None`` if unset."""
        return self._latin_typeface("majorFont")

    @major.setter
    def major(self, typeface: str) -> None:
        self._set_latin_typeface("majorFont", typeface)

    @property
    def minor(self) -> str | None:
        """The *minor* (body) Latin typeface, or ``None`` if unset."""
        return self._latin_typeface("minorFont")

    @minor.setter
    def minor(self, typeface: str) -> None:
        self._set_latin_typeface("minorFont", typeface)

    def as_dict(self) -> dict[str, str | None]:
        """Return ``{"major": ..., "minor": ...}``."""
        return {"major": self.major, "minor": self.minor}

    def _latin_typeface(self, font_kind: str) -> str | None:
        font_scheme = self._theme_elm.fontScheme
        if font_scheme is None:
            return None
        kind_elm = font_scheme.find(qn(f"a:{font_kind}"))
        if kind_elm is None:
            return None
        latin = kind_elm.find(qn("a:latin"))
        if latin is None:
            return None
        tf = latin.get("typeface")
        return str(tf) if tf else None

    def _set_latin_typeface(self, font_kind: str, typeface: str) -> None:
        if not isinstance(typeface, str) or not typeface.strip():  # pyright: ignore[reportUnnecessaryIsInstance]
            raise ValueError("typeface must be a non-empty string")

        font_scheme = self._theme_elm.fontScheme
        if font_scheme is None:
            raise ValueError("theme has no <a:fontScheme>; cannot set typeface")

        kind_elm = font_scheme.find(qn(f"a:{font_kind}"))
        if kind_elm is None:
            # ECMA-376 CT_FontCollection requires latin, ea, cs in that order,
            # and CT_FontScheme requires majorFont before minorFont.
            kind_elm = OxmlElement(f"a:{font_kind}")
            for tag in ("a:latin", "a:ea", "a:cs"):
                child = OxmlElement(tag)
                child.set("typeface", "")
                kind_elm.append(child)
            minor = font_scheme.find(qn("a:minorFont"))
            if font_kind == "majorFont" and minor is not None:
                minor.addprevious(kind_elm)
            else:
                font_scheme.append(kind_elm)

        latin = kind_elm.find(qn("a:latin"))
        if latin is None:
            latin = OxmlElement("a:latin")
            kind_elm.insert(0, latin)
        latin.set("typeface", typeface)


class Theme(ElementProxy):
    """Proxy for ``word/theme/theme1.xml`` (``<a:theme>``).

    Provides read/write access to theme colors (:attr:`colors`) and major/minor
    typefaces (:attr:`fonts`).
    """

    def __init__(self, element: CT_OfficeStyleSheet, part: ThemePart | None = None) -> None:
        super().__init__(element, part)
        self._theme_elm = element

    @property
    def name(self) -> str:
        """The theme's ``name`` attribute (e.g. ``"Office Theme"``)."""
        return self._theme_elm.name or ""

    @name.setter
    def name(self, value: str) -> None:
        self._theme_elm.name = value

    @property
    def colors(self) -> ThemeColors:
        """Dict-like read/write view of the theme's ``<a:clrScheme>``."""
        return ThemeColors(self._theme_elm)

    @property
    def fonts(self) -> ThemeFonts:
        """Read/write view of the theme's ``<a:fontScheme>``."""
        return ThemeFonts(self._theme_elm)

    def apply(self, other: Theme) -> None:
        """Copy all resolvable theme colors and major/minor fonts from *other* into self."""
        if not isinstance(other, Theme):  # pyright: ignore[reportUnnecessaryIsInstance]
            raise TypeError(f"apply() requires a Theme, got {type(other).__name__!r}")
        for slot, rgb in other.colors.items():
            self.colors[slot] = rgb
        if other.fonts.major:
            self.fonts.major = other.fonts.major
        if other.fonts.minor:
            self.fonts.minor = other.fonts.minor

    def to_dict(self) -> dict[str, Any]:
        """Return a JSON-serializable summary of this theme's colors and fonts."""
        return {
            "name": self.name,
            "color_scheme": self.colors.name,
            "font_scheme": self.fonts.name,
            "colors": {slot: f"#{rgb}" for slot, rgb in self.colors.items()},
            "fonts": self.fonts.as_dict(),
        }
