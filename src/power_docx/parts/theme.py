"""Provides |ThemePart| for reading and writing ``word/theme/theme1.xml``."""

from __future__ import annotations

import os
from typing import TYPE_CHECKING, cast

from power_docx.opc.constants import CONTENT_TYPE as CT
from power_docx.opc.packuri import PackURI
from power_docx.opc.part import XmlPart
from power_docx.oxml.parser import parse_xml
from power_docx.theme import Theme

if TYPE_CHECKING:
    from power_docx.oxml.theme import CT_OfficeStyleSheet
    from power_docx.package import Package


class ThemePart(XmlPart):
    """Package part representing ``word/theme/theme1.xml``."""

    @classmethod
    def default(cls, package: Package) -> ThemePart:
        """Return a newly created theme part containing the default Office theme XML."""
        partname = PackURI("/word/theme/theme1.xml")
        content_type = CT.OFC_THEME
        element = parse_xml(cls._default_theme_xml())
        return cls(partname, content_type, element, package)

    @property
    def theme(self) -> Theme:
        """The |Theme| proxy wrapping this part's ``<a:theme>`` element."""
        return Theme(cast("CT_OfficeStyleSheet", self._element), self)

    @classmethod
    def _default_theme_xml(cls) -> bytes:
        """Return raw XML bytes for the bundled default Office theme."""
        path = os.path.join(os.path.dirname(__file__), "..", "templates", "default-theme.xml")
        with open(path, "rb") as f:
            return f.read()
