"""Custom element classes for Office theme (`word/theme/theme1.xml`) elements."""

from __future__ import annotations

from typing import cast

from power_docx.oxml.ns import qn
from power_docx.oxml.simpletypes import XsdString
from power_docx.oxml.xmlchemy import BaseOxmlElement, OptionalAttribute


class CT_OfficeStyleSheet(BaseOxmlElement):
    """``<a:theme>`` root element of a WordprocessingML theme part."""

    name: str | None = OptionalAttribute(  # pyright: ignore[reportAssignmentType]
        "name", XsdString
    )

    @property
    def themeElements(self) -> BaseOxmlElement | None:
        """The ``<a:themeElements>`` child element, or ``None`` if absent."""
        return cast("BaseOxmlElement | None", self.find(qn("a:themeElements")))

    @property
    def clrScheme(self) -> BaseOxmlElement | None:
        """The ``<a:clrScheme>`` element under ``<a:themeElements>``, or ``None``."""
        theme_elms = self.themeElements
        if theme_elms is None:
            return None
        return cast("BaseOxmlElement | None", theme_elms.find(qn("a:clrScheme")))

    @property
    def fontScheme(self) -> BaseOxmlElement | None:
        """The ``<a:fontScheme>`` element under ``<a:themeElements>``, or ``None``."""
        theme_elms = self.themeElements
        if theme_elms is None:
            return None
        return cast("BaseOxmlElement | None", theme_elms.find(qn("a:fontScheme")))
