"""Unit tests for theme1.xml reader/writer (`power_docx.theme` & `Document.theme`)."""

from __future__ import annotations

import zipfile
from io import BytesIO
from pathlib import Path

import pytest
from lxml import etree

from power_docx import Document
from power_docx.enum.dml import MSO_THEME_COLOR
from power_docx.oxml.ns import qn
from power_docx.shared import RGBColor
from power_docx.theme import Theme


class DescribeDocumentTheme:
    def it_reads_default_office_theme_colors_and_fonts(self) -> None:
        doc = Document()
        theme = doc.theme
        assert isinstance(theme, Theme)
        assert theme.name == "Office Theme"
        assert theme.colors.name == "Office"
        assert theme.fonts.name == "Office"

        # Default Office theme colors (including sysClr lastClr and srgbClr)
        assert theme.colors[MSO_THEME_COLOR.DARK_1] == RGBColor(0x00, 0x00, 0x00)
        assert theme.colors[MSO_THEME_COLOR.TEXT_1] == RGBColor(0x00, 0x00, 0x00)
        assert theme.colors["dk1"] == RGBColor(0x00, 0x00, 0x00)
        assert theme.colors[MSO_THEME_COLOR.LIGHT_1] == RGBColor(0xFF, 0xFF, 0xFF)
        assert theme.colors[MSO_THEME_COLOR.BACKGROUND_1] == RGBColor(0xFF, 0xFF, 0xFF)
        assert theme.colors["lt1"] == RGBColor(0xFF, 0xFF, 0xFF)
        assert theme.colors[MSO_THEME_COLOR.ACCENT_1] == RGBColor(0x4F, 0x81, 0xBD)
        assert theme.colors["accent1"] == RGBColor(0x4F, 0x81, 0xBD)
        assert theme.colors[MSO_THEME_COLOR.HYPERLINK] == RGBColor(0x00, 0x00, 0xFF)
        assert theme.colors["hlink"] == RGBColor(0x00, 0x00, 0xFF)
        assert theme.colors[MSO_THEME_COLOR.FOLLOWED_HYPERLINK] == RGBColor(0x80, 0x00, 0x80)
        assert theme.colors["folHlink"] == RGBColor(0x80, 0x00, 0x80)

        assert len(theme.colors) == 12
        assert "accent1" in theme.colors
        assert MSO_THEME_COLOR.ACCENT_2 in theme.colors
        assert "not_a_slot" not in theme.colors

        # Default fonts
        assert theme.fonts.major == "Calibri"
        assert theme.fonts.minor == "Cambria"
        assert theme.fonts.as_dict() == {"major": "Calibri", "minor": "Cambria"}

        summary = theme.to_dict()
        assert summary["name"] == "Office Theme"
        assert summary["colors"]["accent1"] == "#4F81BD"
        assert summary["fonts"] == {"major": "Calibri", "minor": "Cambria"}

    def it_writes_theme_colors_and_fonts_and_round_trips_cleanly(self) -> None:
        doc = Document()
        theme = doc.theme
        assert theme is not None

        theme.name = "Brand Theme"
        theme.colors.name = "Brand Colors"
        theme.fonts.name = "Brand Fonts"

        # Accept MSO_THEME_COLOR, alias strings, hex strings, RGBColor, and 3-tuples
        theme.colors[MSO_THEME_COLOR.ACCENT_1] = "#0F766E"
        theme.colors[MSO_THEME_COLOR.BACKGROUND_1] = RGBColor(0xFA, 0xFA, 0xFA)
        theme.colors["tx1"] = (0x11, 0x18, 0x27)
        theme.colors[MSO_THEME_COLOR.HYPERLINK] = "#1D4ED8"
        theme.fonts.major = "DejaVu Sans"
        theme.fonts.minor = "DejaVu Serif"

        buf = BytesIO()
        doc.save(buf)
        buf.seek(0)

        reopened = Document(buf)
        rt = reopened.theme
        assert rt is not None
        assert rt.name == "Brand Theme"
        assert rt.colors.name == "Brand Colors"
        assert rt.fonts.name == "Brand Fonts"
        assert rt.colors[MSO_THEME_COLOR.ACCENT_1] == RGBColor(0x0F, 0x76, 0x6E)
        assert rt.colors["lt1"] == RGBColor(0xFA, 0xFA, 0xFA)
        assert rt.colors["dk1"] == RGBColor(0x11, 0x18, 0x27)
        assert rt.colors["hlink"] == RGBColor(0x1D, 0x4E, 0xD8)
        assert rt.fonts.major == "DejaVu Sans"
        assert rt.fonts.minor == "DejaVu Serif"

        # Validate theme1.xml against ECMA-376 dml-main.xsd
        buf.seek(0)
        with zipfile.ZipFile(buf) as z:
            theme_xml = etree.fromstring(z.read("word/theme/theme1.xml"))
        schema = etree.XMLSchema(etree.parse("ref/xsd/dml-main.xsd"))
        schema.assertValid(theme_xml)

    def it_copies_theme_via_apply_and_inserts_missing_slots_in_schema_order(self) -> None:
        src = Document()
        assert src.theme is not None
        src.theme.colors["accent1"] = "#AA1122"
        src.theme.colors["accent2"] = "#334455"
        src.theme.fonts.major = "Georgia"
        src.theme.fonts.minor = "Calibri"

        dst = Document()
        assert dst.theme is not None
        # Remove accent2 from dst to verify ordered re-insertion
        clr_scheme = dst.theme._theme_elm.clrScheme  # pyright: ignore[reportPrivateUsage]
        assert clr_scheme is not None
        acc2 = clr_scheme.find(qn("a:accent2"))
        assert acc2 is not None
        clr_scheme.remove(acc2)
        assert "accent2" not in dst.theme.colors

        dst.theme.apply(src.theme)
        assert dst.theme.colors["accent1"] == RGBColor(0xAA, 0x11, 0x22)
        assert dst.theme.colors["accent2"] == RGBColor(0x33, 0x44, 0x55)
        assert dst.theme.fonts.major == "Georgia"
        assert dst.theme.fonts.minor == "Calibri"

        # Verify accent2 was inserted strictly between accent1 and accent3
        tags = [str(el.tag).rsplit("}", 1)[-1] for el in list(clr_scheme)]
        assert tags.index("accent1") < tags.index("accent2") < tags.index("accent3")

    def it_returns_None_without_mutating_when_docx_has_no_theme_and_creates_on_get_or_add(
        self, tmp_path: Path
    ) -> None:
        # Build a .docx stripped of its theme relationship & part
        base = Document()
        raw_buf = BytesIO()
        base.save(raw_buf)
        raw_buf.seek(0)

        stripped_path = tmp_path / "no_theme.docx"
        with zipfile.ZipFile(raw_buf, "r") as zin, zipfile.ZipFile(stripped_path, "w") as zout:
            for item in zin.infolist():
                if item.filename == "word/theme/theme1.xml":
                    continue
                data = zin.read(item.filename)
                if item.filename == "word/_rels/document.xml.rels":
                    rels = etree.fromstring(data)
                    for rel in list(rels):
                        if "relationships/theme" in (rel.get("Type") or ""):
                            rels.remove(rel)
                    data = etree.tostring(rels, xml_declaration=True, encoding="UTF-8")
                elif item.filename == "[Content_Types].xml":
                    ct = etree.fromstring(data)
                    for ov in list(ct):
                        if ov.get("PartName") == "/word/theme/theme1.xml":
                            ct.remove(ov)
                    data = etree.tostring(ct, xml_declaration=True, encoding="UTF-8")
                zout.writestr(item, data)

        doc = Document(str(stripped_path))
        assert doc.theme is None
        assert doc.part.theme_part is None

        # get_or_add_theme attaches default theme1.xml and persists on save
        created = doc.get_or_add_theme()
        assert created.colors["accent1"] == RGBColor(0x4F, 0x81, 0xBD)
        created.colors["accent1"] = "#123456"

        out = BytesIO()
        doc.save(out)
        out.seek(0)
        reopened = Document(out)
        assert reopened.theme is not None
        assert reopened.theme.colors["accent1"] == RGBColor(0x12, 0x34, 0x56)

    def it_validates_invalid_theme_keys_and_values(self) -> None:
        doc = Document()
        theme = doc.theme
        assert theme is not None

        with pytest.raises(KeyError):
            _ = theme.colors[MSO_THEME_COLOR.NOT_THEME_COLOR]

        with pytest.raises(ValueError, match="does not map"):
            theme.colors[MSO_THEME_COLOR.NOT_THEME_COLOR] = "#000000"

        with pytest.raises(KeyError):
            _ = theme.colors["accent99"]

        with pytest.raises(ValueError, match="6 hex digits"):
            theme.colors["accent1"] = "#FFF"

        with pytest.raises(TypeError, match="ints"):
            theme.colors["accent1"] = (True, 0, 0)

        with pytest.raises(ValueError, match="non-empty string"):
            theme.fonts.major = "   "
