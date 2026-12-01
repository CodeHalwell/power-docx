"""Paragraph-related proxy types."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any, Iterator, List, cast

from power_docx.enum.style import WD_STYLE_TYPE
from power_docx.oxml.text.run import CT_R
from power_docx.shared import StoryChild
from power_docx.styles.style import ParagraphStyle
from power_docx.text.hyperlink import Hyperlink
from power_docx.text.pagebreak import RenderedPageBreak
from power_docx.text.parfmt import ParagraphFormat
from power_docx.text.run import Run

if TYPE_CHECKING:
    import power_docx.types as t
    from power_docx.enum.text import WD_PARAGRAPH_ALIGNMENT
    from power_docx.oxml.text.paragraph import CT_P
    from power_docx.shared import Length, RGBColor
    from power_docx.styles.style import CharacterStyle
    from power_docx.text.measurement import LineEstimate


class Paragraph(StoryChild):
    """Proxy object wrapping a `<w:p>` element."""

    def __init__(self, p: CT_P, parent: t.ProvidesStoryPart):
        super(Paragraph, self).__init__(parent)
        self._p = self._element = p

    def add_run(self, text: str | None = None, style: str | CharacterStyle | None = None) -> Run:
        """Append run containing `text` and having character-style `style`.

        `text` can contain tab (``\\t``) characters, which are converted to the
        appropriate XML form for a tab. `text` can also include newline (``\\n``) or
        carriage return (``\\r``) characters, each of which is converted to a line
        break. When `text` is `None`, the new run is empty.
        """
        r = self._p.add_r()
        run = Run(r, self)
        if text:
            run.text = text
        if style:
            run.style = style
        return run

    @property
    def alignment(self) -> WD_PARAGRAPH_ALIGNMENT | None:
        """A member of the :ref:`WdParagraphAlignment` enumeration specifying the
        justification setting for this paragraph.

        A value of |None| indicates the paragraph has no directly-applied alignment
        value and will inherit its alignment value from its style hierarchy. Assigning
        |None| to this property removes any directly-applied alignment value.
        """
        return self._p.alignment

    @alignment.setter
    def alignment(self, value: WD_PARAGRAPH_ALIGNMENT):
        self._p.alignment = value

    def clear(self):
        """Return this same paragraph after removing all its content.

        Paragraph-level formatting, such as style, is preserved.
        """
        self._p.clear_content()
        return self

    @property
    def contains_page_break(self) -> bool:
        """`True` when one or more rendered page-breaks occur in this paragraph."""
        return bool(self._p.lastRenderedPageBreaks)

    @property
    def hyperlinks(self) -> List[Hyperlink]:
        """A |Hyperlink| instance for each hyperlink in this paragraph."""
        return [Hyperlink(hyperlink, self) for hyperlink in self._p.hyperlink_lst]

    def insert_paragraph_before(
        self, text: str | None = None, style: str | ParagraphStyle | None = None
    ) -> Paragraph:
        """Return a newly created paragraph, inserted directly before this paragraph.

        If `text` is supplied, the new paragraph contains that text in a single run. If
        `style` is provided, that style is assigned to the new paragraph.
        """
        paragraph = self._insert_paragraph_before()
        if text:
            paragraph.add_run(text)
        if style is not None:
            paragraph.style = style
        return paragraph

    def iter_inner_content(self) -> Iterator[Run | Hyperlink]:
        """Generate the runs and hyperlinks in this paragraph, in the order they appear.

        The content in a paragraph consists of both runs and hyperlinks. This method
        allows accessing each of those separately, in document order, for when the
        precise position of the hyperlink within the paragraph text is important. Note
        that a hyperlink itself contains runs.
        """
        for r_or_hlink in self._p.inner_content_elements:
            yield (
                Run(r_or_hlink, self)
                if isinstance(r_or_hlink, CT_R)
                else Hyperlink(r_or_hlink, self)
            )

    @property
    def paragraph_format(self):
        """The |ParagraphFormat| object providing access to the formatting properties
        for this paragraph, such as line spacing and indentation."""
        return ParagraphFormat(self._element)

    @property
    def rendered_page_breaks(self) -> List[RenderedPageBreak]:
        """All rendered page-breaks in this paragraph.

        Most often an empty list, sometimes contains one page-break, but can contain
        more than one is rare or contrived cases.
        """
        return [RenderedPageBreak(lrpb, self) for lrpb in self._p.lastRenderedPageBreaks]

    @property
    def runs(self) -> List[Run]:
        """Sequence of |Run| instances corresponding to the <w:r> elements in this
        paragraph."""
        return [Run(r, self) for r in self._p.r_lst]

    @property
    def style(self) -> ParagraphStyle | None:
        """Read/Write.

        |_ParagraphStyle| object representing the style assigned to this paragraph. If
        no explicit style is assigned to this paragraph, its value is the default
        paragraph style for the document. A paragraph style name can be assigned in lieu
        of a paragraph style object. Assigning |None| removes any applied style, making
        its effective value the default paragraph style for the document.
        """
        style_id = self._p.style
        style = self.part.get_style(style_id, WD_STYLE_TYPE.PARAGRAPH)
        return cast(ParagraphStyle, style)

    @style.setter
    def style(self, style_or_name: str | ParagraphStyle | None):
        style_id = self.part.get_style_id(style_or_name, WD_STYLE_TYPE.PARAGRAPH)
        self._p.style = style_id

    @property
    def text(self) -> str:
        """The textual content of this paragraph.

        The text includes the visible-text portion of any hyperlinks in the paragraph.
        Tabs and line breaks in the XML are mapped to ``\\t`` and ``\\n`` characters
        respectively.

        Assigning text to this property causes all existing paragraph content to be
        replaced with a single run containing the assigned text. A ``\\t`` character in
        the text is mapped to a ``<w:tab/>`` element and each ``\\n`` or ``\\r``
        character is mapped to a line break. Paragraph-level formatting, such as style,
        is preserved. All run-level formatting, such as bold or italic, is removed.
        """
        return self._p.text

    @text.setter
    def text(self, text: str | None):
        self.clear()
        self.add_run(text)

    def estimate_lines(
        self,
        width: int | Length | None = None,
        *,
        strict: bool = False,
        warn: bool = True,
    ) -> LineEstimate:
        """Estimate how many wrapped lines this paragraph occupies without mutating XML.

        When `width` is ``None``, automatically measures against the enclosing
        table cell width or the paragraph's owning section content width (minus
        paragraph indents).  Always returns a :class:`LineEstimate` with
        ``estimated=True``.
        """
        from power_docx.text.measurement import estimate_paragraph_lines

        return estimate_paragraph_lines(self, width=width, strict=strict, warn=warn)

    def set_pagination(
        self,
        *,
        widow_control: bool | None = None,
        keep_with_next: bool | None = None,
        keep_together: bool | None = None,
        page_break_before: bool | None = None,
    ) -> Paragraph:
        """Apply one or more Word pagination controls on this paragraph and return ``self``.

        Arguments left as ``None`` are untouched. To clear a property back to
        style inheritance, assign ``None`` on :attr:`paragraph_format` directly.
        """
        fmt = self.paragraph_format
        if widow_control is not None:
            fmt.widow_control = widow_control
        if keep_with_next is not None:
            fmt.keep_with_next = keep_with_next
        if keep_together is not None:
            fmt.keep_together = keep_together
        if page_break_before is not None:
            fmt.page_break_before = page_break_before
        return self

    def add_hyperlink(
        self,
        url: str,
        text: str | None = None,
        *,
        color: RGBColor | None = None,
        underline: bool = True,
        bold: bool | None = None,
        italic: bool | None = None,
        font_size: Length | None = None,
    ) -> Hyperlink:
        """Append a clickable external (or ``#bookmark``) hyperlink to this paragraph.

        Creates an external ``RT.HYPERLINK`` relationship on the owning story part
        (works in document body, headers, footers, table cells, and comments).
        When *color* is ``None``, defaults to standard Word hyperlink blue
        (``#0563C1``). Pass ``underline=False`` to disable underlining.
        """
        from power_docx.opc.constants import RELATIONSHIP_TYPE as RT
        from power_docx.oxml.ns import qn
        from power_docx.oxml.parser import OxmlElement
        from power_docx.oxml.text.hyperlink import CT_Hyperlink
        from power_docx.shared import RGBColor as _RGBColor

        if not url or not url.strip():
            raise ValueError("hyperlink url must be a non-empty string")
        clean_url = url.strip()
        display_text = clean_url if text is None else text

        hyperlink_elm = cast(CT_Hyperlink, OxmlElement("w:hyperlink"))
        if clean_url.startswith("#"):
            anchor_name = clean_url[1:]
            if not anchor_name:
                raise ValueError("bookmark hyperlink '#anchor' must include a bookmark name")
            hyperlink_elm.set(qn("w:anchor"), anchor_name)
        else:
            r_id: str = self.part.relate_to(clean_url, RT.HYPERLINK, is_external=True)
            hyperlink_elm.set(qn("r:id"), r_id)
        hyperlink_elm.set(qn("w:history"), "1")

        r_elm = cast(CT_R, OxmlElement("w:r"))
        hyperlink_elm.append(r_elm)
        run = Run(r_elm, self)
        run.text = display_text
        run.font.color.rgb = _RGBColor(0x05, 0x63, 0xC1) if color is None else color
        run.underline = underline
        if bold is not None:
            run.bold = bold
        if italic is not None:
            run.italic = italic
        if font_size is not None:
            run.font.size = font_size

        self._p.append(hyperlink_elm)
        return Hyperlink(hyperlink_elm, self)

    def add_field(
        self,
        instruction: str,
        *,
        text: str = "",
        bold: bool | None = None,
        italic: bool | None = None,
        color: RGBColor | None = None,
        font_size: Length | None = None,
    ) -> Run:
        """Append a schema-valid Word simple field (``<w:fldSimple>``) such as ``PAGE``.

        Returns the inner :class:`Run` so additional font styling can be applied.
        """
        from power_docx.oxml.ns import qn
        from power_docx.oxml.parser import OxmlElement

        instr = instruction.strip()
        if not instr:
            raise ValueError("field instruction must be non-empty (e.g. 'PAGE', 'NUMPAGES')")

        fld = OxmlElement("w:fldSimple")
        fld.set(qn("w:instr"), f" {instr} ")
        r_elm = cast(CT_R, OxmlElement("w:r"))
        fld.append(r_elm)
        run = Run(r_elm, self)
        if text:
            run.text = text
        if bold is not None:
            run.bold = bold
        if italic is not None:
            run.italic = italic
        if color is not None:
            run.font.color.rgb = color
        if font_size is not None:
            run.font.size = font_size

        self._p.append(fld)
        return run

    def add_page_number(
        self,
        *,
        format: str = "Page {page} of {numpages}",
        font_size: Length | None = None,
        color: RGBColor | None = None,
        bold: bool | None = None,
        italic: bool | None = None,
    ) -> Paragraph:
        """Append dynamic ``PAGE`` / ``NUMPAGES`` fields using *format* and return ``self``.

        Supported placeholders in *format* are ``{page}`` (current page number) and
        ``{numpages}`` (total document pages). Ideal for section headers and footers.
        """
        import re

        tokens = re.split(r"(\{page\}|\{numpages\})", format)
        for token in tokens:
            if not token:
                continue
            if token == "{page}":
                self.add_field(
                    "PAGE",
                    text="1",
                    bold=bold,
                    italic=italic,
                    color=color,
                    font_size=font_size,
                )
            elif token == "{numpages}":
                self.add_field(
                    "NUMPAGES",
                    text="1",
                    bold=bold,
                    italic=italic,
                    color=color,
                    font_size=font_size,
                )
            else:
                run = self.add_run(token)
                if bold is not None:
                    run.bold = bold
                if italic is not None:
                    run.italic = italic
                if color is not None:
                    run.font.color.rgb = color
                if font_size is not None:
                    run.font.size = font_size
        return self

    def add_right_tab_stop(
        self,
        position: int | Length,
        *,
        clear_inherited: bool = True,
    ) -> Paragraph:
        """Add a right-aligned tab stop at *position*, optionally clearing inherited stops.

        Word's built-in ``Header`` and ``Footer`` styles define hardcoded center (3.25")
        and right (6.5") tab stops that collide with custom margins or landscape widths.
        With ``clear_inherited=True`` (the default), this method walks the paragraph's
        style inheritance chain, emits ``<w:tab w:val="clear"/>`` for any inherited stops
        at other positions, and inserts a clean ``WD_TAB_ALIGNMENT.RIGHT`` tab stop at
        *position*. Returns ``self``.
        """
        from power_docx.enum.text import WD_TAB_ALIGNMENT
        from power_docx.oxml.ns import qn
        from power_docx.shared import Emu, Twips
        from power_docx.shared import Length as _Length

        target = position if isinstance(position, _Length) else Emu(int(position))
        target_twips = round(int(target) / 635)
        tab_stops: Any = self.paragraph_format.tab_stops

        if clear_inherited:
            inherited_twips: set[int] = set()
            seen_styles: set[Any] = set()
            cur_style: Any = self.style
            while cur_style is not None:
                s_elm: Any = cur_style._element  # pyright: ignore[reportPrivateUsage]
                if s_elm is None or s_elm in seen_styles:
                    break
                seen_styles.add(s_elm)
                s_pPr: Any = s_elm.find(qn("w:pPr"))
                s_tabs: Any = s_pPr.find(qn("w:tabs")) if s_pPr is not None else None
                if s_tabs is not None:
                    for tab in s_tabs.findall(qn("w:tab")):
                        val = tab.get(qn("w:val"))
                        pos_raw = tab.get(qn("w:pos"))
                        if val != "clear" and pos_raw is not None:
                            try:
                                pos_val = int(pos_raw)
                            except ValueError:
                                continue
                            if pos_val != target_twips:
                                inherited_twips.add(pos_val)
                cur_style = getattr(cur_style, "base_style", None)

            for pos_val in sorted(inherited_twips):
                tab_stops.add_tab_stop(Twips(pos_val), WD_TAB_ALIGNMENT.CLEAR)

        tab_stops.add_tab_stop(target, WD_TAB_ALIGNMENT.RIGHT)
        return self

    def set_list_numbering(self, num_id: int, *, level: int = 0) -> Paragraph:
        """Bind this paragraph to numbering instance *num_id* at *level* (0-based).

        Inserts ``<w:numPr>`` in exact ECMA-376 ``CT_PPrBase`` tag order so
        restarted numbered lists start cleanly at ``1.`` in Word and LibreOffice.
        """
        from power_docx.oxml.ns import qn
        from power_docx.oxml.parser import OxmlElement

        if num_id < 0:
            raise ValueError(f"num_id must be >= 0; got {num_id!r}")
        if level < 0 or level > 8:
            raise ValueError(f"list level must be between 0 and 8; got {level!r}")

        pPr = self._p.get_or_add_pPr()
        existing = pPr.find(qn("w:numPr"))
        if existing is not None:
            pPr.remove(existing)

        numPr = OxmlElement("w:numPr")
        ilvl = OxmlElement("w:ilvl")
        ilvl.set(qn("w:val"), str(level))
        numId_elm = OxmlElement("w:numId")
        numId_elm.set(qn("w:val"), str(num_id))
        numPr.append(ilvl)
        numPr.append(numId_elm)

        # Insert <w:numPr> right after widowControl/framePr/pStyle per CT_PPrBase order
        before_numpr = {
            "pStyle",
            "keepNext",
            "keepLines",
            "pageBreakBefore",
            "framePr",
            "widowControl",
        }
        inserted = False
        for child in list(pPr):
            local = str(child.tag).rsplit("}", 1)[-1]
            if local not in before_numpr:
                child.addprevious(numPr)
                inserted = True
                break
        if not inserted:
            pPr.append(numPr)
        return self

    def _insert_paragraph_before(self):
        """Return a newly created paragraph, inserted directly before this paragraph."""
        p = self._p.add_p_before()
        return Paragraph(p, self._parent)
