# pyright: reportImportCycles=false
# pyright: reportPrivateUsage=false

"""|Document| and closely related objects."""

from __future__ import annotations

import logging
from typing import IO, TYPE_CHECKING, Any, Iterator, List, Literal, Sequence

from power_docx.blkcntnr import BlockItemContainer
from power_docx.enum.section import WD_ORIENT, WD_SECTION
from power_docx.enum.text import WD_BREAK
from power_docx.exceptions import LintError
from power_docx.section import Section, Sections
from power_docx.shared import ElementProxy, Emu, Inches, Length
from power_docx.text.run import Run

if TYPE_CHECKING:
    import os
    from pathlib import Path

    import power_docx.types as t
    from power_docx.audit import AuditReport
    from power_docx.comments import Comment, Comments
    from power_docx.enum.section import WD_ORIENTATION
    from power_docx.layout import ContentBox, PageSize
    from power_docx.lint import DocumentLintReport
    from power_docx.oxml.document import CT_Body, CT_Document
    from power_docx.parts.document import DocumentPart
    from power_docx.review import FontPolicy, ReviewReport
    from power_docx.settings import Settings
    from power_docx.shape import InlineShape
    from power_docx.styles.style import ParagraphStyle, _TableStyle
    from power_docx.table import Table
    from power_docx.text.measurement import PageEstimate
    from power_docx.text.paragraph import Paragraph
    from power_docx.theme import Theme
    from power_docx.validation import ValidationReport

logger = logging.getLogger(__name__)

LintOnSaveMode = Literal["off", "warn", "raise"]
_LINT_ON_SAVE_MODES: tuple[LintOnSaveMode, ...] = ("off", "warn", "raise")


class Document(ElementProxy):
    """WordprocessingML (WML) document.

    Not intended to be constructed directly. Use :func:`power_docx.Document` to open or create
    a document.
    """

    def __init__(self, element: CT_Document, part: DocumentPart):
        super(Document, self).__init__(element)
        self._element = element
        self._part = part
        self.__body = None
        self._lint_on_save: LintOnSaveMode = "off"

    def add_comment(
        self,
        runs: Run | Sequence[Run],
        text: str | None = "",
        author: str = "",
        initials: str | None = "",
    ) -> Comment:
        """Add a comment to the document, anchored to the specified runs.

        `runs` can be a single `Run` object or a non-empty sequence of `Run` objects. Only the
        first and last run of a sequence are used, it's just more convenient to pass a whole
        sequence when that's what you have handy, like `paragraph.runs` for example. When `runs`
        contains a single `Run` object, that run serves as both the first and last run.

        A comment can be anchored only on an even run boundary, meaning the text the comment
        "references" must be a non-zero integer number of consecutive runs. The runs need not be
        _contiguous_ per se, like the first can be in one paragraph and the last in the next
        paragraph, but all runs between the first and the last will be included in the reference.

        The comment reference range is delimited by placing a `w:commentRangeStart` element before
        the first run and a `w:commentRangeEnd` element after the last run. This is why only the
        first and last run are required and why a single run can serve as both first and last.
        Word works out which text to highlight in the UI based on these range markers.

        `text` allows the contents of a simple comment to be provided in the call, providing for
        the common case where a comment is a single phrase or sentence without special formatting
        such as bold or italics. More complex comments can be added using the returned `Comment`
        object in much the same way as a `Document` or (table) `Cell` object, using methods like
        `.add_paragraph()`, .add_run()`, etc.

        The `author` and `initials` parameters allow that metadata to be set for the comment.
        `author` is a required attribute on a comment and is the empty string by default.
        `initials` is optional on a comment and may be omitted by passing |None|, but Word adds an
        `initials` attribute by default and we follow that convention by using the empty string
        when no `initials` argument is provided.
        """
        # -- normalize `runs` to a sequence of runs --
        runs = [runs] if isinstance(runs, Run) else runs
        first_run = runs[0]
        last_run = runs[-1]

        # -- Note that comments can only appear in the document part --
        comment = self.comments.add_comment(
            text="" if text is None else text, author=author, initials=initials
        )

        # -- let the first run orchestrate placement of the comment range start and end --
        first_run.mark_comment_range(last_run, comment.comment_id)

        return comment

    def add_continuous_section(self, *, link_headers_and_footers: bool = True) -> Section:
        """Add a continuous section at the end of the document.

        Shorthand for ``add_section(WD_SECTION.CONTINUOUS, ...)``.
        """
        return self.add_section(
            WD_SECTION.CONTINUOUS, link_headers_and_footers=link_headers_and_footers
        )

    def add_heading(
        self,
        text: str = "",
        level: int = 1,
        *,
        keep_with_next: bool | None = None,
        page_break_before: bool | None = None,
    ):
        """Return a heading paragraph newly added to the end of the document.

        The heading paragraph will contain `text` and have its paragraph style
        determined by `level`. If `level` is 0, the style is set to `Title`. If `level`
        is 1 (or omitted), `Heading 1` is used. Otherwise the style is set to `Heading
        {level}`. Raises |ValueError| if `level` is outside the range 0-9.

        Optional pagination controls (keyword-only):

        * `keep_with_next`: explicitly set ``<w:keepNext/>`` on the heading.
        * `page_break_before`: start the heading at the top of a new page
          (``<w:pageBreakBefore/>``) without inserting an empty break paragraph.
        """
        if not 0 <= level <= 9:
            raise ValueError("level must be in range 0-9, got %d" % level)
        style = "Title" if level == 0 else "Heading %d" % level
        paragraph = self.add_paragraph(text, style)
        if keep_with_next is not None:
            paragraph.paragraph_format.keep_with_next = keep_with_next
        if page_break_before is not None:
            paragraph.paragraph_format.page_break_before = page_break_before
        return paragraph

    def add_landscape_section(
        self,
        start_type: WD_SECTION = WD_SECTION.NEW_PAGE,
        *,
        link_headers_and_footers: bool = True,
    ) -> Section:
        """Add a landscape-oriented section at the end of the document.

        Automatically sets ``orientation = WD_ORIENT.LANDSCAPE`` and swaps
        ``page_width``/``page_height`` if needed.
        """
        return self.add_section(
            start_type,
            orientation=WD_ORIENT.LANDSCAPE,
            link_headers_and_footers=link_headers_and_footers,
        )

    def add_page_break(self, *, before: Paragraph | None = None):
        """Add a deliberate page break.

        When `before` is ``None`` (default), appends and returns a new
        |Paragraph| containing only a ``<w:br w:type="page"/>`` page break.
        When `before` is an existing |Paragraph|, sets
        ``before.paragraph_format.page_break_before = True``
        (``<w:pageBreakBefore/>``) so the paragraph starts at the top of a new
        page without adding an extra blank paragraph, and returns `before`.
        """
        if before is not None:
            before.paragraph_format.page_break_before = True
            return before
        paragraph = self.add_paragraph()
        paragraph.add_run().add_break(WD_BREAK.PAGE)
        return paragraph

    def add_paragraph(self, text: str = "", style: str | ParagraphStyle | None = None) -> Paragraph:
        """Return paragraph newly added to the end of the document.

        The paragraph is populated with `text` and having paragraph style `style`.

        `text` can contain tab (``\\t``) characters, which are converted to the
        appropriate XML form for a tab. `text` can also include newline (``\\n``) or
        carriage return (``\\r``) characters, each of which is converted to a line
        break.
        """
        return self._body.add_paragraph(text, style)

    def add_picture(
        self,
        image_path_or_stream: str | IO[bytes],
        width: int | Length | None = None,
        height: int | Length | None = None,
        *,
        max_width: int | Length | None = None,
        max_height: int | Length | None = None,
        fit_to_width: bool = False,
    ) -> InlineShape:
        """Return new picture shape added in its own paragraph at end of the document.

        The picture contains the image at `image_path_or_stream`, scaled based on
        `width` and `height`. If neither width nor height is specified, the picture
        appears at its native size. If only one is specified, it is used to compute a
        scaling factor that is then applied to the unspecified dimension, preserving the
        aspect ratio of the image. The native size of the picture is calculated using
        the dots-per-inch (dpi) value specified in the image file, defaulting to 72 dpi
        if no value is specified, as is often the case.

        Column-safe bounds:

        * Pass ``fit_to_width=True`` to clamp the picture proportionally to
          :attr:`content_width` (never upscaling images that already fit).
        * Pass ``max_width`` and/or ``max_height`` to clamp proportionally to
          explicit bounds (if both ``fit_to_width=True`` and ``max_width`` are
          provided, the stricter of the two applies).
        """
        run = self.add_paragraph().add_run()
        if not fit_to_width and max_width is None and max_height is None:
            return run.add_picture(image_path_or_stream, width, height)

        effective_max_width: int | Length | None = max_width
        if fit_to_width:
            col_w = self.content_width
            effective_max_width = (
                Emu(min(int(max_width), int(col_w))) if max_width is not None else col_w
            )
        return run.add_picture(
            image_path_or_stream,
            width,
            height,
            max_width=effective_max_width,
            max_height=max_height,
        )

    def add_portrait_section(
        self,
        start_type: WD_SECTION = WD_SECTION.NEW_PAGE,
        *,
        link_headers_and_footers: bool = True,
    ) -> Section:
        """Add a portrait-oriented section at the end of the document.

        Automatically sets ``orientation = WD_ORIENT.PORTRAIT`` and swaps
        ``page_width``/``page_height`` if needed.
        """
        return self.add_section(
            start_type,
            orientation=WD_ORIENT.PORTRAIT,
            link_headers_and_footers=link_headers_and_footers,
        )

    def add_section(
        self,
        start_type: WD_SECTION = WD_SECTION.NEW_PAGE,
        *,
        orientation: WD_ORIENTATION | None = None,
        page_size: PageSize | str | None = None,
        link_headers_and_footers: bool = True,
    ) -> Section:
        """Return a |Section| object newly added at the end of the document.

        The optional `start_type` argument must be a member of the :ref:`WdSectionStart`
        enumeration, and defaults to ``WD_SECTION.NEW_PAGE`` if not provided.

        Optional keyword arguments:

        * `orientation`: flip the new section to ``WD_ORIENT.PORTRAIT`` or
          ``WD_ORIENT.LANDSCAPE`` (swapping page dimensions as needed).
        * `page_size`: apply a :class:`~power_docx.layout.PageSize` preset or
          paper name (e.g. ``"A4"``).
        * `link_headers_and_footers`: set to ``False`` to immediately unlink the
          new section's primary header and footer from the preceding section.
        """
        new_sectPr = self._element.body.add_section_break()
        new_sectPr.start_type = start_type
        section = Section(new_sectPr, self._part)
        if page_size is not None:
            section.set_page_size(page_size, orientation=orientation)
        elif orientation is not None:
            section.set_orientation(orientation)
        if not link_headers_and_footers:
            section.unlink_headers_and_footers(
                include_first_page=bool(section.different_first_page_header_footer),
                include_even_page=bool(self.settings.odd_and_even_pages_header_footer),
            )
        return section

    def add_table(
        self,
        rows: int,
        cols: int,
        style: str | _TableStyle | None = None,
        *,
        width: int | Length | None = None,
        col_widths: Sequence[int | Length] | None = None,
        col_ratios: Sequence[float] | None = None,
        autofit: bool | None = None,
    ) -> Table:
        """Add a table having row and column counts of `rows` and `cols` respectively.

        `style` may be a table style object or a table style name. If `style` is |None|,
        the table inherits the default table style of the document.

        Optional column-sizing controls (all keyword-only):

        * `width`: explicit total table width (defaults to :attr:`content_width`
          when `col_ratios` is supplied).
        * `col_widths`: explicit per-column widths (sets fixed layout, grid
          columns, cell widths, and ``<w:tblW>``).
        * `col_ratios`: relative column weights apportioned across `width` (or
          :attr:`content_width`) in twips so column widths sum exactly to the
          target width.
        * `autofit`: override ``table.autofit`` (defaults to ``False`` whenever
          `col_widths`, `col_ratios`, or `width` is specified).
        """
        if col_widths is not None and col_ratios is not None:
            raise ValueError("specify at most one of `col_widths` or `col_ratios`")

        if width is None and col_widths is None and col_ratios is None and autofit is None:
            table = self._body.add_table(rows, cols, self._block_width)
            table.style = style
            return table

        target_width = Emu(int(width)) if width is not None else self.content_width
        table = self._body.add_table(rows, cols, target_width)
        table.style = style
        effective_autofit = False if autofit is None else autofit

        if col_widths is not None:
            table.set_column_widths(col_widths, autofit=effective_autofit)
        elif col_ratios is not None:
            table.fit_to_width(target_width, ratios=col_ratios, autofit=effective_autofit)
        elif width is not None:
            table.fit_to_width(target_width, autofit=effective_autofit)
        elif autofit is not None:
            table.autofit = autofit

        return table

    @property
    def comments(self) -> Comments:
        """A |Comments| object providing access to comments added to the document."""
        return self._part.comments

    @property
    def content_box(self) -> ContentBox:
        """Read-only :class:`~power_docx.layout.ContentBox` of the active (last) section."""
        return self.sections[-1].content_box

    @property
    def content_height(self) -> Emu:
        """Usable text-column height of the active (last) section, in EMU."""
        return self.content_box.height

    @property
    def content_width(self) -> Emu:
        """Usable text-column width of the active (last) section, in EMU."""
        return self.content_box.width

    @property
    def core_properties(self):
        """A |CoreProperties| object providing Dublin Core properties of document."""
        return self._part.core_properties

    @property
    def inline_shapes(self):
        """The |InlineShapes| collection for this document.

        An inline shape is a graphical object, such as a picture, contained in a run of
        text and behaving like a character glyph, being flowed like other text in a
        paragraph.
        """
        return self._part.inline_shapes

    def apply_pagination_defaults(
        self,
        *,
        widow_control: bool = True,
        keep_headings_with_next: bool = True,
        keep_table_rows_together: bool = False,
    ) -> int:
        """Apply Word pagination best practices across paragraphs and tables.

        * ``widow_control=True``: enables ``widow_control`` on body paragraphs
          where it is explicitly disabled (or sets it to ``False`` if passed
          ``False``).
        * ``keep_headings_with_next=True``: sets ``keep_with_next=True`` on all
          headings that do not already inherit or specify it.
        * ``keep_table_rows_together=True``: sets ``row.cant_split = True`` on
          every row of every top-level table so rows do not split mid-row
          across page boundaries.

        Returns the number of paragraphs and table rows updated.
        """
        from power_docx.lint import _effective_ppr_bool, _is_heading_paragraph, _read_styles_map

        updated = 0
        styles_by_id = _read_styles_map(self)

        for paragraph in self.paragraphs:
            is_heading, _style_name = _is_heading_paragraph(paragraph, styles_by_id)
            if is_heading and keep_headings_with_next:
                if _effective_ppr_bool(paragraph, "keepNext_val", styles_by_id) is not True:
                    paragraph.paragraph_format.keep_with_next = True
                    updated += 1
            elif not is_heading and paragraph.text.strip():
                eff_widow = _effective_ppr_bool(paragraph, "widowControl_val", styles_by_id)
                if widow_control and eff_widow is False:
                    paragraph.paragraph_format.widow_control = True
                    updated += 1
                elif not widow_control and eff_widow is not False:
                    paragraph.paragraph_format.widow_control = False
                    updated += 1

        if keep_table_rows_together:
            for table in self.tables:
                for row in table.rows:
                    if row.cant_split is not True:
                        row.cant_split = True
                        updated += 1

        return updated

    def audit(
        self,
        *,
        size_warn_bytes: int = 2 * 1024 * 1024,
        tol: int | Length | None = None,
    ) -> AuditReport:
        """Run a read-only whole-document health audit on this document."""
        from power_docx.audit import audit as run_audit

        return run_audit(self, size_warn_bytes=size_warn_bytes, tol=tol)

    def estimate_pages(
        self,
        *,
        strict: bool = False,
        warn: bool = True,
    ) -> PageEstimate:
        """Estimate page count and per-block page placement without mutating XML.

        Always returns a :class:`~power_docx.text.measurement.PageEstimate`
        flagged ``estimated=True``. Pass ``strict=True`` to raise
        :class:`~power_docx.exceptions.FontNotFoundError` when any referenced
        font family is not installed locally.
        """
        from power_docx.text.measurement import estimate_document_pages

        return estimate_document_pages(self, strict=strict, warn=warn)

    def iter_inner_content(self) -> Iterator[Paragraph | Table]:
        """Generate each `Paragraph` or `Table` in this document in document order."""
        return self._body.iter_inner_content()

    def lint(self, *, tol: int | Length | None = None) -> DocumentLintReport:
        """Run all layout, style, and pagination lint checks without mutating XML."""
        from power_docx.lint import lint_document

        return lint_document(self, tol=tol)

    @property
    def lint_on_save(self) -> LintOnSaveMode:
        """What :meth:`save` does about error-severity lint issues. Read/write.

        * ``"off"`` *(default)* — no lint checks run on save.
        * ``"warn"`` — lint before writing and log error-severity issues via
          :mod:`logging` (logger ``"power_docx.document"``); file is still written.
        * ``"raise"`` — lint before writing and raise :class:`LintError` if any
          error-severity issue exists (destination is not written).
        """
        return self._lint_on_save

    @lint_on_save.setter
    def lint_on_save(self, mode: LintOnSaveMode) -> None:
        if mode not in _LINT_ON_SAVE_MODES:
            valid = ", ".join(repr(m) for m in _LINT_ON_SAVE_MODES)
            raise ValueError(f"lint_on_save must be one of {valid}, got {mode!r}")
        self._lint_on_save = mode

    @property
    def paragraphs(self) -> List[Paragraph]:
        """The |Paragraph| instances in the document, in document order.

        Note that paragraphs within revision marks such as ``<w:ins>`` or ``<w:del>`` do
        not appear in this list.
        """
        return self._body.paragraphs

    @property
    def part(self) -> DocumentPart:
        """The |DocumentPart| object of this document."""
        return self._part

    def render_pdf(
        self,
        out_path: str | os.PathLike[str] | None = None,
        *,
        soffice_bin: str | os.PathLike[str] | None = None,
        timeout: float = 120,
        font_dirs: Sequence[str | os.PathLike[str]] | None = None,
    ) -> Path:
        """Render this document to a PDF file via headless LibreOffice.

        Delegates to :func:`power_docx.render.render_to_pdf`. Raises
        :class:`~power_docx.exceptions.RendererUnavailable` if LibreOffice is
        not installed (set ``POWER_DOCX_SOFFICE`` to point at a binary).
        """
        from power_docx.render import render_to_pdf

        return render_to_pdf(
            self,
            out_path=out_path,
            soffice_bin=soffice_bin,
            timeout=timeout,
            font_dirs=font_dirs,
        )

    def render_pages(
        self,
        *,
        out_dir: str | os.PathLike[str] | None = None,
        pages: Sequence[int] | None = None,
        dpi: int = 150,
        scale: float | None = None,
        name_template: str | None = None,
        soffice_bin: str | os.PathLike[str] | None = None,
        pdftoppm_bin: str | os.PathLike[str] | None = None,
        timeout: float = 120,
        return_bytes: bool = False,
        font_dirs: Sequence[str | os.PathLike[str]] | None = None,
    ) -> list[Path] | list[bytes]:
        """Render this document to per-page PNG images via LibreOffice → PDF → Poppler/PDFium.

        Delegates to :func:`power_docx.render.render_pages`.
        """
        from power_docx.render import render_pages as _render_pages

        return _render_pages(
            self,
            out_dir=out_dir,
            pages=pages,
            dpi=dpi,
            scale=scale,
            name_template=name_template,
            soffice_bin=soffice_bin,
            pdftoppm_bin=pdftoppm_bin,
            timeout=timeout,
            return_bytes=return_bytes,  # type: ignore[call-overload]
            font_dirs=font_dirs,
        )

    def review(
        self,
        out_dir: str | os.PathLike[str],
        *,
        dpi: int = 150,
        render: bool = True,
        pages: Sequence[int] | None = None,
        soffice_bin: str | os.PathLike[str] | None = None,
        pdftoppm_bin: str | os.PathLike[str] | None = None,
        timeout: float = 120,
        font_dirs: Sequence[str | os.PathLike[str]] | None = None,
        font_policy: FontPolicy = "warn",
        fail_on_warnings: bool = False,
    ) -> ReviewReport:
        """Emit a complete visual & structural review bundle into *out_dir*.

        Delegates to :func:`power_docx.review.review_document`.
        """
        from power_docx.review import review_document

        return review_document(
            self,
            out_dir=out_dir,
            dpi=dpi,
            render=render,
            pages=pages,
            soffice_bin=soffice_bin,
            pdftoppm_bin=pdftoppm_bin,
            timeout=timeout,
            font_dirs=font_dirs,
            font_policy=font_policy,
            fail_on_warnings=fail_on_warnings,
        )

    def save(self, path_or_stream: str | IO[bytes]):
        """Save this document to `path_or_stream`.

        `path_or_stream` can be either a path to a filesystem location (a string) or a
        file-like object.  Honours :attr:`lint_on_save` when set to ``"warn"``
        or ``"raise"``.
        """
        if self._lint_on_save != "off":
            report = self.lint()
            if report.has_errors:
                if self._lint_on_save == "raise":
                    raise LintError(report.summary(), report=report)
                for issue in report.errors:
                    logger.warning("%s", issue)
        self._part.save(path_or_stream)

    @property
    def sections(self) -> Sections:
        """|Sections| object providing access to each section in this document."""
        return Sections(self._element, self._part)

    @property
    def settings(self) -> Settings:
        """A |Settings| object providing access to the document-level settings."""
        return self._part.settings

    @property
    def styles(self):
        """A |Styles| object providing access to the styles in this document."""
        return self._part.styles

    @property
    def tables(self) -> List[Table]:
        """All |Table| instances in the document, in document order.

        Note that only tables appearing at the top level of the document appear in this
        list; a table nested inside a table cell does not appear. A table within
        revision marks such as ``<w:ins>`` or ``<w:del>`` will also not appear in the
        list.
        """
        return self._body.tables

    @property
    def theme(self) -> Theme | None:
        """The |Theme| proxy for ``word/theme/theme1.xml``, or |None| if absent.

        Always present on new documents created via ``Document()`` and standard
        Word files. Never mutates XML when absent; call :meth:`get_or_add_theme`
        to create a default theme part on a minimal document without one.
        """
        return self._part.theme

    def get_or_add_theme(self) -> Theme:
        """Return this document's |Theme|, creating a default ``theme1.xml`` if absent."""
        return self._part.get_or_add_theme()

    def new_list_numbering(
        self,
        style: str = "List Number",
        *,
        start: int = 1,
        level: int = 0,
    ) -> int:
        """Create a fresh ``<w:num>`` in ``word/numbering.xml`` starting at *start*.

        Looks up the ``abstractNumId`` behind *style* (e.g. ``"List Number"``),
        adds a new ``<w:num>`` instance with a ``<w:lvlOverride>`` +
        ``<w:startOverride>`` for *level*, and returns its integer ``numId``.
        Assigning the returned ``numId`` via :meth:`Paragraph.set_list_numbering`
        restarts numbering cleanly at *start* (default ``1``) in Word and
        LibreOffice instead of continuing from an earlier list.
        """
        if start < 0:
            raise ValueError(f"start must be >= 0; got {start!r}")
        if level < 0 or level > 8:
            raise ValueError(f"level must be between 0 and 8; got {level!r}")

        style_obj = self.styles[style]
        style_elm: Any = style_obj._element  # pyright: ignore[reportPrivateUsage]
        pPr: Any = (
            style_elm.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pPr")
            if style_elm is not None
            else None
        )
        num_pr: Any = (
            pPr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}numPr")
            if pPr is not None
            else None
        )
        num_id_elm: Any = (
            num_pr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}numId")
            if num_pr is not None
            else None
        )
        if num_id_elm is None:
            raise ValueError(
                f"style {style!r} has no numbering definition (<w:numPr>/<w:numId>)"
            )
        w_val = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val"
        raw_val: str | None = num_id_elm.get(w_val)
        if raw_val is None:
            raise ValueError(f"style {style!r} has <w:numId> without a w:val attribute")
        base_num_id = int(raw_val)

        numbering_elm: Any = self._part.numbering_part.numbering_definitions._numbering  # pyright: ignore[reportPrivateUsage]
        base_num = numbering_elm.num_having_numId(base_num_id)
        abstract_id = int(base_num.abstractNumId.val)
        new_num = numbering_elm.add_num(abstract_id)
        lvl_override = new_num.add_lvlOverride(level)
        lvl_override.add_startOverride(start)
        return int(new_num.numId)

    def add_numbered_list(
        self,
        items: Sequence[str],
        *,
        style: str = "List Number",
        start: int = 1,
        restart: bool = True,
        level: int = 0,
    ) -> list[Paragraph]:
        """Append a numbered list of *items* whose numbering restarts cleanly at *start*.

        When *restart* is ``True`` (the default), allocates a fresh ``<w:num>``
        override in ``word/numbering.xml`` so multiple numbered lists in the same
        document each begin at *start* (``1.``, ``2.``, ``3.``) instead of
        continuing from the previous list.
        """
        num_id = (
            self.new_list_numbering(style=style, start=start, level=level) if restart else None
        )
        paragraphs: list[Paragraph] = []
        for item in items:
            p = self.add_paragraph(item, style=style)
            if num_id is not None:
                p.set_list_numbering(num_id, level=level)
            paragraphs.append(p)
        return paragraphs

    def tidy(self, *, tol: int | Length | None = None) -> list[str]:
        """Apply safe automatic fixes (clamp wide tables/images, set keep-with-next).

        Returns a list of human-readable descriptions of every fix applied.
        """
        from power_docx.lint import tidy_document

        return tidy_document(self, tol=tol)

    def validate(
        self,
        *,
        check_schema: bool = True,
        check_roundtrip: bool = True,
        check_fonts: bool = True,
    ) -> ValidationReport:
        """Validate this document against bundled OOXML XSDs, round-trip fidelity, and audit.

        Read-only: never mutates this document. Delegates to
        :func:`power_docx.validation.validate_document`.
        """
        from power_docx.validation import validate_document

        return validate_document(
            self,
            check_schema=check_schema,
            check_roundtrip=check_roundtrip,
            check_fonts=check_fonts,
        )

    @property
    def _block_width(self) -> Length:
        """A |Length| object specifying the space between margins in last section."""
        section = self.sections[-1]
        page_width = section.page_width or Inches(8.5)
        left_margin = section.left_margin or Inches(1)
        right_margin = section.right_margin or Inches(1)
        gutter = section.gutter if isinstance(section.gutter, int) else 0
        return Emu(page_width - left_margin - right_margin - gutter)

    @property
    def _body(self) -> _Body:
        """The |_Body| instance containing the content for this document."""
        if self.__body is None:
            self.__body = _Body(self._element.body, self)
        return self.__body


class _Body(BlockItemContainer):
    """Proxy for `<w:body>` element in this document.

    It's primary role is a container for document content.
    """

    def __init__(self, body_elm: CT_Body, parent: t.ProvidesStoryPart):
        super(_Body, self).__init__(body_elm, parent)
        self._body = body_elm

    def clear_content(self) -> _Body:
        """Return this |_Body| instance after clearing it of all content.

        Section properties for the main document story, if present, are preserved.
        """
        self._body.clear_content()
        return self
