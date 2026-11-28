"""Read-only text measurement, line-wrap fitting, and flow pagination estimation.

Uses Pillow font metrics (backed by :mod:`power_docx.text.fonts`) to measure
wrapped text, estimate paragraph line counts, and estimate whole-document page
flow across sections, tables, inline images, and Word pagination controls
(``keep_with_next``, ``keep_together``, ``widow_control``, ``page_break_before``,
explicit page breaks, and table row ``cant_split`` / ``is_header``).

All estimates are explicitly flagged with ``estimated=True`` — this module
provides fast, deterministic "good enough" pre-save estimation rather than a
pixel-exact Word renderer.  Every measurement and estimation function is
strictly read-only and never mutates XML or materializes missing package parts.
"""

from __future__ import annotations

import bisect
import contextlib
import functools
import json
import math
import re
import warnings
from dataclasses import dataclass
from typing import TYPE_CHECKING, Any, Callable, Literal, NamedTuple, cast

from lxml import etree
from PIL import ImageFont

from power_docx.enum.section import WD_SECTION
from power_docx.enum.style import WD_STYLE_TYPE
from power_docx.enum.table import WD_ROW_HEIGHT_RULE
from power_docx.enum.text import WD_LINE_SPACING
from power_docx.exceptions import FontMetricsWarning, FontNotFoundError
from power_docx.layout import DEFAULT_MARGIN, DEFAULT_PAGE_WIDTH, ContentBox
from power_docx.opc.constants import RELATIONSHIP_TYPE as RT
from power_docx.oxml.ns import qn
from power_docx.oxml.table import CT_Tbl, CT_TblGridCol, CT_Tc
from power_docx.oxml.text.paragraph import CT_P
from power_docx.shared import Emu, Inches, Length, Pt, Twips
from power_docx.text._linebreak import (
    asian_latin_gaps,
    break_offsets,
    is_character_start,
    line_start_offsets,
    split_full_width,
    split_words,
)
from power_docx.text.fonts import find_font_file

if TYPE_CHECKING:
    from power_docx.document import Document
    from power_docx.oxml.shared import CT_OnOff
    from power_docx.oxml.styles import CT_Style
    from power_docx.oxml.text.font import CT_RPr
    from power_docx.oxml.text.parfmt import CT_PPr
    from power_docx.oxml.text.run import CT_R
    from power_docx.table import Table
    from power_docx.text.paragraph import Paragraph

__all__ = [
    "BlockPlacement",
    "LineEstimate",
    "PageEstimate",
    "TextFitter",
    "TextMeasurement",
    "estimate_document_pages",
    "estimate_paragraph_lines",
    "measure_text",
    "truncate_text",
]

# EMU conversions
_EMU_PER_INCH = 914400
_EMU_PER_PT = 12700
_EMU_PER_TWIP = 635
_PX_PER_INCH = 72.0

# Word defaults when styles/theme omit values
_DEFAULT_FONT_FAMILY = "Calibri"
_DEFAULT_MAJOR_FONT = "Calibri"
_DEFAULT_MINOR_FONT = "Cambria"
_DEFAULT_FONT_SIZE_PT = 11.0
_DEFAULT_LINE_SPACING = 1.15
_DEFAULT_TAB_STOP_EMU = int(Inches(0.5))

# Word default table cell padding (108 twips L/R ≈ 0.075", 40 twips T/B ≈ 2pt)
_DEFAULT_CELL_PAD_X = int(Twips(108))
_DEFAULT_CELL_PAD_Y = int(Twips(40))

# Quarter-em gap inserted between adjacent East Asian and Latin characters.
_ASIAN_LATIN_GAP_EM = 0.25

# LibreOffice/Word heuristic reach for slash line breaking.
_SLASH_REACH = 15

_PARAGRAPH_BREAK = re.compile(r"\r\n|[\n\r]")

_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

_PillowFont = ImageFont.FreeTypeFont | ImageFont.ImageFont


# ---------------------------------------------------------------------------
# Public result dataclasses
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class TextMeasurement:
    """Result of :func:`measure_text`.

    ``used_fallback`` is ``True`` when the requested font was not installed and
    Pillow's bundled default font was used instead.  :attr:`estimated` aliases
    :attr:`used_fallback` for callers checking whether fallback metrics were
    used.
    """

    lines: tuple[str, ...]
    width: Emu
    height: Emu
    font_size_pt: float
    font_file: str | None
    used_fallback: bool

    @property
    def line_count(self) -> int:
        """Number of wrapped lines."""
        return len(self.lines)

    @property
    def estimated(self) -> bool:
        """True when fallback metrics were used instead of an installed font file."""
        return self.used_fallback

    def to_dict(self) -> dict[str, Any]:
        """Return a JSON-serializable dictionary representation."""
        return {
            "lines": list(self.lines),
            "line_count": self.line_count,
            "width_emu": int(self.width),
            "width_pt": round(self.width.pt, 2),
            "height_emu": int(self.height),
            "height_pt": round(self.height.pt, 2),
            "font_size_pt": self.font_size_pt,
            "font_file": str(self.font_file) if self.font_file is not None else None,
            "used_fallback": self.used_fallback,
            "estimated": self.estimated,
        }


@dataclass(frozen=True)
class LineEstimate:
    """Estimated line count and vertical height for a single Word paragraph.

    Always flagged ``estimated=True`` because Word's proprietary line-breaking
    and shaping engine is approximated with Pillow font metrics.
    """

    line_count: int
    lines: tuple[str, ...]
    height: Emu
    total_height: Emu
    space_before: Emu
    space_after: Emu
    column_width: Emu
    used_fallback: bool
    fallback_fonts: tuple[str, ...] = ()
    estimated: bool = True

    def to_dict(self) -> dict[str, Any]:
        """Return a JSON-serializable dictionary representation."""
        return {
            "line_count": self.line_count,
            "lines": list(self.lines),
            "height_emu": int(self.height),
            "height_pt": round(self.height.pt, 2),
            "total_height_emu": int(self.total_height),
            "total_height_pt": round(self.total_height.pt, 2),
            "space_before_pt": round(self.space_before.pt, 2),
            "space_after_pt": round(self.space_after.pt, 2),
            "column_width_inches": round(self.column_width.inches, 3),
            "used_fallback": self.used_fallback,
            "fallback_fonts": list(self.fallback_fonts),
            "estimated": self.estimated,
        }


@dataclass(frozen=True)
class BlockPlacement:
    """Estimated page placement of one top-level document block (paragraph or table)."""

    kind: Literal["paragraph", "table"]
    block_index: int
    item_index: int
    section_index: int
    start_page: int
    end_page: int
    line_count: int
    height: Emu
    lines_on_start_page: int
    lines_on_end_page: int
    split_across_pages: bool

    def to_dict(self) -> dict[str, Any]:
        """Return a JSON-serializable dictionary representation."""
        return {
            "kind": self.kind,
            "block_index": self.block_index,
            "item_index": self.item_index,
            "section_index": self.section_index,
            "start_page": self.start_page,
            "end_page": self.end_page,
            "line_count": self.line_count,
            "height_emu": int(self.height),
            "height_pt": round(self.height.pt, 2),
            "lines_on_start_page": self.lines_on_start_page,
            "lines_on_end_page": self.lines_on_end_page,
            "split_across_pages": self.split_across_pages,
        }


@dataclass(frozen=True)
class PageEstimate:
    """Estimated whole-document pagination (always flagged ``estimated=True``)."""

    page_count: int
    section_pages: tuple[int, ...]
    placements: tuple[BlockPlacement, ...]
    used_fallback: bool
    fallback_fonts: tuple[str, ...] = ()
    estimated: bool = True

    @property
    def total_lines(self) -> int:
        """Sum of estimated lines across all document blocks."""
        return sum(p.line_count for p in self.placements)

    def blocks_on_page(self, page_number: int) -> tuple[BlockPlacement, ...]:
        """Return all block placements that intersect 1-based *page_number*."""
        return tuple(p for p in self.placements if p.start_page <= page_number <= p.end_page)

    def summary(self) -> str:
        """Return a concise human-readable pagination summary."""
        page_word = "page" if self.page_count == 1 else "pages"
        parts = [
            f"Estimated {self.page_count} {page_word} "
            f"({self.total_lines} lines across {len(self.placements)} blocks)"
        ]
        if self.used_fallback:
            missing = ", ".join(self.fallback_fonts) or "default"
            parts.append(f"[fallback font metrics used for: {missing}]")
        return " ".join(parts)

    def to_dict(self) -> dict[str, Any]:
        """Return a JSON-serializable dictionary representation."""
        return {
            "page_count": self.page_count,
            "total_lines": self.total_lines,
            "section_pages": list(self.section_pages),
            "placements": [p.to_dict() for p in self.placements],
            "used_fallback": self.used_fallback,
            "fallback_fonts": list(self.fallback_fonts),
            "estimated": self.estimated,
        }

    def to_json(self, *, indent: int | None = 2) -> str:
        """Serialize this page estimate as a JSON string."""
        return json.dumps(self.to_dict(), indent=indent)


# ---------------------------------------------------------------------------
# Public measurement & fitting API
# ---------------------------------------------------------------------------


def measure_text(
    text: str,
    width: int | Length,
    *,
    size_pt: int | float | Length = _DEFAULT_FONT_SIZE_PT,
    font_family: str | None = None,
    font_file: str | None = None,
    bold: bool = False,
    italic: bool = False,
    line_spacing: float | Length | None = _DEFAULT_LINE_SPACING,
    line_spacing_rule: WD_LINE_SPACING | None = None,
    strict: bool = False,
    warn: bool | None = None,
    letter_spacing: int | Length = 0,
    weight: int | str | None = None,
    first_line_indent: int | Length = 0,
    break_long_words: bool = True,
) -> TextMeasurement:
    """Measure wrapped `text` inside a column of `width` using Pillow font metrics.

    No document or paragraph is mutated. Explicit line breaks (``\\n``, ``\\r\\n``,
    ``\\v``) and empty lines are preserved. Lines wrap using UAX #14 rules: at
    spaces, after hyphens and slashes, and between East Asian characters with
    kinsoku punctuation rules.

    Parameters
    ----------
    text:
        Plain string to measure.
    width:
        Available column width as a :class:`~power_docx.shared.Length` (e.g.
        ``Inches(6.0)``) or positive EMU integer.
    size_pt:
        Font size in points (``int`` or ``float``, e.g. ``11`` or ``10.5``) or
        a :class:`~power_docx.shared.Length` such as ``Pt(11)``.
    font_family:
        Typeface family name (resolved via :mod:`power_docx.text.fonts`).
    font_file:
        Explicit path to a ``.ttf``/``.otf``/``.ttc`` file; takes precedence
        over *font_family*.
    bold, italic, weight:
        Font style selectors.
    line_spacing:
        Line spacing multiplier (``float``, default ``1.15``) or exact/minimum
        :class:`~power_docx.shared.Length` (e.g. ``Pt(14)``), or ``None`` for
        single spacing (``1.0``).
    line_spacing_rule:
        Optional :class:`~power_docx.enum.text.WD_LINE_SPACING` rule
        (``MULTIPLE``, ``EXACTLY``, ``AT_LEAST``, ``SINGLE``, ``ONE_POINT_FIVE``,
        ``DOUBLE``).
    strict:
        When ``True``, raise :class:`~power_docx.exceptions.FontNotFoundError`
        instead of falling back to Pillow's bundled default font.
    warn:
        Controls :class:`~power_docx.exceptions.FontMetricsWarning` on fallback.
        ``None`` (default) warns whenever an explicit *font_family* is
        unavailable; ``True`` always warns on fallback; ``False`` suppresses
        the warning.
    letter_spacing:
        Extra tracking per character in EMU (e.g. ``Pt(0.5)``).
    first_line_indent:
        First-line indentation relative to subsequent lines (positive narrows
        the first line; negative widens it for a hanging indent).
    break_long_words:
        When ``True`` (default, matching Word flow layout), a word wider than
        the column is split at the column edge; when ``False``, raises
        :class:`ValueError`.
    """
    width_emu = _validate_width(width)
    pt = _normalize_size_pt(size_pt)
    _validate_line_spacing(line_spacing)
    spacing_emu = _validate_letter_spacing(letter_spacing)
    indent_emu = int(first_line_indent)

    path = _resolve_font_path(
        font_family=font_family,
        font_file=font_file,
        bold=bold,
        italic=italic,
        weight=weight,
        strict=strict,
        warn=warn,
        purpose="measurement",
        stacklevel=3,
    )
    fitter = TextFitter(
        width_emu,
        font_file=path,
        letter_spacing=spacing_emu,
        line_spacing=line_spacing,
        line_spacing_rule=line_spacing_rule,
        first_line_indent=indent_emu,
        break_long_words=break_long_words,
    )
    lines = fitter.wrap_lines(text, pt)
    if lines is None:
        raise ValueError("A word does not fit within width at size_pt; widen column or reduce size")
    widths = [fitter.line_width(line, pt) for line in lines]
    pitch = _line_pitch(pt, path, line_spacing, line_spacing_rule)
    return TextMeasurement(
        lines=tuple(lines),
        width=Emu(max(widths, default=0)),
        height=Emu(pitch * len(lines)),
        font_size_pt=pt,
        font_file=path,
        used_fallback=path is None,
    )


def truncate_text(
    text: str,
    width: int | Length,
    *,
    max_lines: int = 1,
    size_pt: int | float | Length = _DEFAULT_FONT_SIZE_PT,
    font_family: str | None = None,
    font_file: str | None = None,
    bold: bool = False,
    italic: bool = False,
    letter_spacing: int | Length = 0,
    ellipsis: str = "\u2026",
    strict: bool = False,
    warn: bool | None = None,
) -> str:
    """Shorten `text` with `ellipsis` so it wraps to at most `max_lines` lines."""
    if isinstance(max_lines, bool) or max_lines < 1:
        raise ValueError("max_lines must be a positive integer")
    width_emu = _validate_width(width)
    pt = _normalize_size_pt(size_pt)
    spacing_emu = _validate_letter_spacing(letter_spacing)
    path = _resolve_font_path(
        font_family=font_family,
        font_file=font_file,
        bold=bold,
        italic=italic,
        weight=None,
        strict=strict,
        warn=warn,
        purpose="truncation",
        stacklevel=3,
    )
    fitter = TextFitter(
        width_emu,
        font_file=path,
        letter_spacing=spacing_emu,
        break_long_words=False,
    )
    room = _Room(fitter, pt, max_lines)
    if room.fits(text):
        return text
    length = room.longest_start(text, ellipsis)
    candidate = _cut_where_a_line_could_end(text, length) + ellipsis
    if room.fits(candidate):
        return candidate
    return ellipsis if room.fits(ellipsis) else ""


class TextFitter:
    """Line-wrapper and font-size fitter backed by Pillow font metrics.

    Adapted from ``power-pptx``'s ``TextFitter`` for Word flow columns
    (supporting fractional half-point sizes, ``first_line_indent``, and Word
    line-spacing rules).
    """

    def __init__(
        self,
        width: int | Length,
        *,
        font_file: str | None = None,
        letter_spacing: int | Length = 0,
        line_spacing: float | Length | None = _DEFAULT_LINE_SPACING,
        line_spacing_rule: WD_LINE_SPACING | None = None,
        first_line_indent: int | Length = 0,
        break_long_words: bool = True,
    ) -> None:
        self._width = _validate_width(width)
        self._font_file = font_file
        self._letter_spacing = _validate_letter_spacing(letter_spacing)
        _validate_line_spacing(line_spacing)
        self._line_spacing = line_spacing
        self._line_spacing_rule = line_spacing_rule
        self._first_line_indent = int(first_line_indent)
        self._break_long_words = break_long_words

    @property
    def width(self) -> Emu:
        """Column width in EMU."""
        return Emu(self._width)

    @property
    def font_file(self) -> str | None:
        """Resolved font file path, or ``None`` when using Pillow fallback."""
        return self._font_file

    def line_width(self, text: str, point_size: float) -> int:
        """Return the rendered width of *text* in EMU at *point_size*."""
        width = _rendered_size(text, point_size, self._font_file)[0]
        width += self._letter_spacing * len(text)
        gaps = asian_latin_gaps(text)
        if gaps:
            width += int(gaps * _ASIAN_LATIN_GAP_EM * point_size * _EMU_PER_PT)
        return width

    def wrap_lines(
        self,
        text: str,
        point_size: float,
        *,
        fitting: bool = False,
    ) -> list[str] | None:
        """Wrap *text* into lines fitting within :attr:`width`, or ``None`` on no-fit."""
        paragraphs = _paragraphs(text)
        wrapped: list[str] = []
        for explicit_lines in paragraphs:
            for line_idx, units in enumerate(explicit_lines):
                # In Word, first_line_indent applies only to the very first wrapped
                # line of each paragraph (not after a soft line break).
                first_w = (
                    max(1, self._width - self._first_line_indent)
                    if line_idx == 0
                    else self._width
                )
                unit_lines = self._wrap_units(
                    units,
                    point_size,
                    first_line_width=first_w,
                    subsequent_width=self._width,
                    fitting=fitting,
                )
                if unit_lines is None:
                    return None
                wrapped.extend(unit_lines)
        return wrapped

    @classmethod
    def best_fit_font_size(
        cls,
        text: str,
        width: int | Length,
        height: int | Length,
        *,
        max_size: int = 72,
        min_size: int = 1,
        font_family: str | None = None,
        font_file: str | None = None,
        bold: bool = False,
        italic: bool = False,
        line_spacing: float | Length | None = _DEFAULT_LINE_SPACING,
        line_spacing_rule: WD_LINE_SPACING | None = None,
        letter_spacing: int | Length = 0,
        max_lines: int | None = None,
        break_long_words: bool = False,
        strict: bool = False,
        warn: bool | None = None,
    ) -> int | None:
        """Return the largest integer point size in ``[min_size, max_size]`` that fits.

        Useful for fixed-height table cells, callouts, or headers where text
        must stay within ``(width, height)``.  Returns ``None`` if even
        ``min_size`` overflows.
        """
        width_emu = _validate_width(width)
        height_emu = _validate_width(height)
        if isinstance(min_size, bool) or min_size < 1:
            raise ValueError("min_size must be a positive integer")
        if isinstance(max_size, bool) or max_size < min_size:
            raise ValueError("max_size must be an integer >= min_size")
        if max_lines is not None and (isinstance(max_lines, bool) or max_lines < 1):
            raise ValueError("max_lines must be a positive integer or None")
        _validate_line_spacing(line_spacing)
        spacing_emu = _validate_letter_spacing(letter_spacing)

        path = _resolve_font_path(
            font_family=font_family,
            font_file=font_file,
            bold=bold,
            italic=italic,
            weight=None,
            strict=strict,
            warn=warn,
            purpose="font fitting",
            stacklevel=3,
        )
        fitter = cls(
            width_emu,
            font_file=path,
            letter_spacing=spacing_emu,
            line_spacing=line_spacing,
            line_spacing_rule=line_spacing_rule,
            break_long_words=break_long_words,
        )

        def fits(pt: int) -> bool:
            lines = fitter.wrap_lines(text, float(pt), fitting=True)
            if lines is None:
                return False
            if max_lines is not None and len(lines) > max_lines:
                return False
            pitch = _line_pitch(float(pt), path, line_spacing, line_spacing_rule)
            return pitch * len(lines) <= height_emu

        low, high = min_size, max_size
        best: int | None = None
        while low <= high:
            mid = (low + high) // 2
            if fits(mid):
                best = mid
                low = mid + 1
            else:
                high = mid - 1
        return best

    def _wrap_units(
        self,
        units: _Units,
        point_size: float,
        *,
        first_line_width: int,
        subsequent_width: int,
        fitting: bool,
    ) -> list[str] | None:
        if not units.starts:
            return [""]
        wrapper = _LineWrapper(
            units=units,
            point_size=point_size,
            font_file=self._font_file,
            letter_spacing=self._letter_spacing,
            first_line_width=first_line_width,
            subsequent_width=subsequent_width,
            break_long_words=self._break_long_words,
            fitting=fitting,
        )
        return wrapper.wrap()


# ---------------------------------------------------------------------------
# Word paragraph & document estimators (strictly read-only)
# ---------------------------------------------------------------------------


def estimate_paragraph_lines(
    paragraph: Paragraph,
    width: int | Length | None = None,
    *,
    strict: bool = False,
    warn: bool = True,
) -> LineEstimate:
    """Estimate wrapped lines and vertical height for *paragraph* without mutating XML.

    Parameters
    ----------
    paragraph:
        The :class:`~power_docx.text.paragraph.Paragraph` to measure.
    width:
        Optional override for available column width (before applying paragraph
        left/right indents).  When ``None``, automatically uses the enclosing
        table cell width (minus horizontal cell padding) or the owning section's
        ``content_box.width``.
    strict:
        Raise :class:`~power_docx.exceptions.FontNotFoundError` if any run's
        font is not installed locally.
    warn:
        When ``True`` (default) and ``strict=False``, emit a single
        :class:`~power_docx.exceptions.FontMetricsWarning` if fallback metrics
        were used for any unavailable font family.
    """
    ctx = _DocumentStyleContext.from_paragraph(paragraph)
    col_width = (
        _validate_width(width) if width is not None else _resolve_paragraph_column_width(paragraph)
    )
    fallback_fonts: set[str] = set()
    est, _has_page_break = _measure_paragraph_internal(
        paragraph=paragraph,
        column_width=col_width,
        ctx=ctx,
        strict=strict,
        fallback_fonts=fallback_fonts,
    )
    if warn and fallback_fonts and not strict:
        _emit_fallback_warning(fallback_fonts, purpose="paragraph line estimation", stacklevel=3)
    return est


def estimate_document_pages(
    document: Document,
    *,
    strict: bool = False,
    warn: bool = True,
) -> PageEstimate:
    """Estimate page count and per-block page placements for *document* (read-only).

    Simulates Word flow layout across sections, paragraphs, inline images, and
    tables, honoring:

    * Per-section page size, margins, and gutter (:class:`ContentBox`)
    * Section start types (``NEW_PAGE``/``ODD_PAGE``/``EVEN_PAGE`` vs ``CONTINUOUS``)
    * Deliberate page breaks (``page_break_before=True`` and ``<w:br w:type="page"/>``)
    * Adjacent paragraph spacing collapse (and suppression at page top)
    * ``keep_with_next`` chains (keeping headings with following body content)
    * ``keep_together`` (keeping a paragraph intact on one page)
    * ``widow_control`` (avoiding 1-line orphans/widows when enabled)
    * Table row heights, ``cant_split``, and repeating ``is_header`` rows

    Always returns ``PageEstimate(..., estimated=True)``.  Never mutates XML or
    creates missing package parts.
    """
    ctx = _DocumentStyleContext.from_document(document)
    fallback_fonts: set[str] = set()
    sections = list(document.sections)
    section_boxes = [sec.content_box for sec in sections]
    section_starts = [sec.start_type for sec in sections]
    if not section_boxes:
        section_boxes = [ContentBox.from_page(DEFAULT_PAGE_WIDTH, Inches(11.0))]
        section_starts = [WD_SECTION.NEW_PAGE]

    body = document._element.body  # pyright: ignore[reportPrivateUsage]
    blocks = _collect_body_blocks(document, body, len(section_boxes))

    # Pre-measure every block inside its section's content box.
    measured_blocks: list[_MeasuredBlock] = []
    for blk in blocks:
        box = section_boxes[blk.section_index]
        if blk.kind == "paragraph":
            assert blk.paragraph is not None
            pfmt = ctx.effective_paragraph_format(blk.paragraph)
            line_est, inline_page_break = _measure_paragraph_internal(
                paragraph=blk.paragraph,
                column_width=int(box.width),
                ctx=ctx,
                strict=strict,
                fallback_fonts=fallback_fonts,
            )
            only_page_break = (
                inline_page_break
                and not blk.paragraph.text.strip()
                and not _paragraph_has_inline_drawing(blk.paragraph)
            )
            measured_blocks.append(
                _MeasuredBlock(
                    kind="paragraph",
                    block_index=blk.block_index,
                    item_index=blk.item_index,
                    section_index=blk.section_index,
                    space_before=int(line_est.space_before),
                    space_after=int(line_est.space_after),
                    line_heights=_per_line_heights(line_est),
                    line_count=0 if only_page_break else line_est.line_count,
                    total_content_height=0 if only_page_break else int(line_est.height),
                    keep_with_next=pfmt.keep_with_next,
                    keep_together=pfmt.keep_together,
                    widow_control=pfmt.widow_control,
                    page_break_before=pfmt.page_break_before,
                    inline_page_break=inline_page_break,
                    only_page_break=only_page_break,
                )
            )
        else:
            assert blk.table is not None
            rows_info = _measure_table_rows(
                table=blk.table,
                column_width=int(box.width),
                ctx=ctx,
                strict=strict,
                fallback_fonts=fallback_fonts,
            )
            total_lines = sum(r.line_count for r in rows_info)
            total_h = sum(r.height for r in rows_info)
            measured_blocks.append(
                _MeasuredBlock(
                    kind="table",
                    block_index=blk.block_index,
                    item_index=blk.item_index,
                    section_index=blk.section_index,
                    space_before=0,
                    space_after=0,
                    line_heights=tuple(r.height for r in rows_info),
                    line_count=total_lines,
                    total_content_height=total_h,
                    keep_with_next=False,
                    keep_together=False,
                    widow_control=False,
                    page_break_before=False,
                    inline_page_break=False,
                    only_page_break=False,
                    table_rows=tuple(rows_info),
                )
            )

    if warn and fallback_fonts and not strict:
        _emit_fallback_warning(fallback_fonts, purpose="page estimation", stacklevel=3)

    placements, total_pages, section_page_counts = _simulate_pagination(
        measured_blocks=measured_blocks,
        section_boxes=section_boxes,
        section_starts=section_starts,
    )
    return PageEstimate(
        page_count=total_pages,
        section_pages=tuple(section_page_counts),
        placements=tuple(placements),
        used_fallback=bool(fallback_fonts),
        fallback_fonts=tuple(sorted(fallback_fonts)),
        estimated=True,
    )


# ---------------------------------------------------------------------------
# Internal: Pillow font loading & low-level measurement
# ---------------------------------------------------------------------------


class _Fonts:
    """Memoizing cache for Pillow ``ImageFont`` objects."""

    _fonts: dict[tuple[str | None, float], _PillowFont] = {}

    @classmethod
    def font(cls, font_path: str | None, point_size: float) -> _PillowFont:
        key = (font_path, round(point_size, 2))
        cached = cls._fonts.get(key)
        if cached is not None:
            return cached
        loaded = cls._load(font_path, point_size)
        cls._fonts[key] = loaded
        return loaded

    @classmethod
    def clear_cache(cls) -> None:
        cls._fonts.clear()

    @staticmethod
    def _load(font_path: str | None, point_size: float) -> _PillowFont:
        if font_path is None:
            try:
                return ImageFont.load_default(size=point_size)
            except TypeError:
                return ImageFont.load_default()
        face_index = int(getattr(font_path, "face_index", 0))
        try:
            return ImageFont.truetype(font_path, point_size, index=face_index)
        except OSError as exc:
            raise OSError(f"cannot open font file {str(font_path)!r}: {exc}") from exc


def _ink_width(font: _PillowFont, text: str) -> float:
    left, _top, right, _bottom = font.getbbox(text)
    return float(right - left)


def _rendered_size(text: str, point_size: float, font_file: str | None) -> tuple[int, int]:
    """Return ``(width_emu, height_emu)`` for *text* at *point_size*."""
    if not text:
        return 0, 0
    font = _Fonts.font(font_file, point_size)
    left, top, right, bottom = font.getbbox(text)
    px_width = float(right - left)
    px_height = float(bottom - top)
    narrow, full_width = split_full_width(text)
    if full_width:
        px_width = full_width * point_size + (_ink_width(font, narrow) if narrow else 0.0)
    emu_width = int(px_width / _PX_PER_INCH * _EMU_PER_INCH)
    emu_height = int(px_height / _PX_PER_INCH * _EMU_PER_INCH)
    return emu_width, emu_height


@functools.lru_cache(maxsize=65536)
def _advance(text: str, point_size: float, font_file: str | None) -> float:
    """Pen advance in points for *text* at *point_size*."""
    if not text:
        return 0.0
    narrow, full_width = split_full_width(text)
    if not narrow:
        return float(full_width * point_size)
    font = _Fonts.font(font_file, point_size)
    return float(full_width * point_size) + float(font.getlength(narrow))


@functools.lru_cache(maxsize=256)
def _line_height_em(font_file: str | None) -> float:
    """Single-spaced line height ``(ascent + descent) / 1000`` in ems."""
    if font_file is None:
        return 1.2
    font = _Fonts.font(font_file, 1000.0)
    if not isinstance(font, ImageFont.FreeTypeFont):
        return 1.2
    try:
        ascent, descent = font.getmetrics()
    except OSError:
        return 1.2
    return (ascent + descent) / 1000.0


def _line_pitch(
    point_size: float,
    font_file: str | None,
    line_spacing: float | Length | None = _DEFAULT_LINE_SPACING,
    line_spacing_rule: WD_LINE_SPACING | None = None,
) -> int:
    """Vertical line pitch in EMU for a single line at *point_size*."""
    ink_cy = _rendered_size("Ty", point_size, font_file)[1]
    base_em = max(1.15, _line_height_em(font_file))
    single_emu = max(ink_cy, int(point_size * base_em * _EMU_PER_PT))

    if line_spacing_rule == WD_LINE_SPACING.SINGLE:
        return single_emu
    if line_spacing_rule == WD_LINE_SPACING.ONE_POINT_FIVE:
        return max(ink_cy, int(single_emu * 1.5))
    if line_spacing_rule == WD_LINE_SPACING.DOUBLE:
        return max(ink_cy, int(single_emu * 2.0))

    if isinstance(line_spacing, Length):
        if line_spacing_rule == WD_LINE_SPACING.AT_LEAST:
            return max(single_emu, int(line_spacing))
        # EXACTLY (or explicit Length without rule): respect exact height (floor 1 EMU).
        return max(1, int(line_spacing))

    multiple = 1.0 if line_spacing is None else float(line_spacing)
    return max(ink_cy, int(point_size * base_em * multiple * _EMU_PER_PT))


# ---------------------------------------------------------------------------
# Internal: UAX #14 line wrapping (adapted from power-pptx)
# ---------------------------------------------------------------------------


class _Units:
    """One explicit line cut into UAX #14 breakable units."""

    __slots__ = ("text", "starts", "ends", "word_starts", "after_soft_break")

    def __init__(self, text: str, after_soft_break: bool = False) -> None:
        self.after_soft_break = after_soft_break
        words = split_words(text)
        self.text = " ".join(words)
        self.starts: list[int] = []
        self.ends: list[int] = []
        self.word_starts: list[int] = []
        word_start = 0
        for word in words:
            start = word_start
            for offset in (*break_offsets(word), len(word)):
                self.starts.append(start)
                self.ends.append(word_start + offset)
                self.word_starts.append(word_start)
                start = word_start + offset
            word_start += len(word) + 1

    def breaks_after_slash(self, index: int) -> bool:
        end = self.ends[index]
        return (
            self.text[end - 1] == "/"
            and index + 1 < len(self.ends)
            and self.starts[index + 1] == end
        )

    def estimates(
        self, point_size: float, font_file: str | None, letter_spacing: int
    ) -> list[float]:
        text = self.text
        tracking = letter_spacing / float(_EMU_PER_PT)
        space = _advance(" ", point_size, font_file)
        estimates: list[float] = []
        total = 0.0
        previous_end = 0
        for start, end in zip(self.starts, self.ends):
            if start != previous_end:
                total += space
            total += _advance(text[start:end], point_size, font_file)
            estimates.append(total + tracking * end)
            previous_end = end
        return estimates


@functools.lru_cache(maxsize=128)
def _paragraphs(text: str) -> tuple[tuple[_Units, ...], ...]:
    return tuple(
        tuple(_Units(line, index > 0) for index, line in enumerate(paragraph.split("\v")))
        for paragraph in _PARAGRAPH_BREAK.split(text)
    )


class _LineWrapper:
    """Wraps a single :class:`_Units` sequence into lines."""

    def __init__(
        self,
        *,
        units: _Units,
        point_size: float,
        font_file: str | None,
        letter_spacing: int,
        first_line_width: int,
        subsequent_width: int,
        break_long_words: bool,
        fitting: bool,
    ) -> None:
        self._units = units
        self._point_size = point_size
        self._font_file = font_file
        self._letter_spacing = letter_spacing
        self._first_line_width = first_line_width
        self._subsequent_width = subsequent_width
        self._break_long_words = break_long_words
        self._fitting = fitting
        self._estimates = units.estimates(point_size, font_file, letter_spacing)

    def _measure_slice(self, begin: int, end: int) -> int:
        chunk = self._units.text[begin:end]
        width = _rendered_size(chunk, self._point_size, self._font_file)[0]
        width += self._letter_spacing * len(chunk)
        gaps = asian_latin_gaps(chunk)
        if gaps:
            width += int(gaps * _ASIAN_LATIN_GAP_EM * self._point_size * _EMU_PER_PT)
        return width

    def _fits(self, begin: int, end: int, limit_emu: int) -> bool:
        return self._measure_slice(begin, end) <= limit_emu

    def wrap(self) -> list[str] | None:
        units = self._units
        text = units.text
        starts, ends = units.starts, units.ends
        count = len(ends)
        lines: list[str] = []
        first = 0
        begin = 0
        line_idx = 0

        while first < count:
            limit_emu = self._first_line_width if line_idx == 0 else self._subsequent_width
            limit_pt = limit_emu / float(_EMU_PER_PT)
            if first > 0 and begin == starts[first]:
                base_est = self._estimates[first - 1]
            else:
                chunk_adv = _advance(text[begin : ends[first]], self._point_size, self._font_file)
                base_est = self._estimates[first] - chunk_adv
            target = base_est + limit_pt
            guess = bisect.bisect_right(self._estimates, target, first, count) - 1
            guess = max(first, min(guess, count - 1))

            # Refine guess with exact rendered width.
            if self._fits(begin, ends[guess], limit_emu):
                last = guess
                while last + 1 < count and self._fits(begin, ends[last + 1], limit_emu):
                    last += 1
            else:
                last = guess - 1
                while last >= first and not self._fits(begin, ends[last], limit_emu):
                    last -= 1

            if last < first:
                # Even the first unit doesn't fit on this line.
                if not self._break_long_words:
                    return None
                if self._fitting and not self._fits(begin, begin + 1, limit_emu):
                    return None
                cut = _fill(
                    text,
                    begin,
                    begin,
                    ends[first],
                    lambda b, e: self._fits(b, e, limit_emu),
                )
                lines.append(text[begin:cut].rstrip())
                first, begin = self._advance_past(first, cut)
                line_idx += 1
                continue

            if last + 1 < count and units.breaks_after_slash(last):
                adjusted = self._slash_break(first, begin, last, limit_emu)
                if adjusted is None:
                    if not self._break_long_words:
                        return None
                    cut = _fill(
                        text,
                        begin,
                        ends[last],
                        ends[last + 1],
                        lambda b, e: self._fits(b, e, limit_emu),
                    )
                    lines.append(text[begin:cut].rstrip())
                    first, begin = self._advance_past(last, cut)
                    line_idx += 1
                    continue
                last = adjusted

            lines.append(text[begin : ends[last]].rstrip())
            first = last + 1
            begin = starts[first] if first < count else len(text)
            line_idx += 1

        return lines

    def _advance_past(self, first: int, end: int) -> tuple[int, int]:
        starts, ends = self._units.starts, self._units.ends
        while first < len(ends) and ends[first] <= end:
            first += 1
        if first < len(ends) and starts[first] < end:
            return first, end
        return first, starts[first] if first < len(ends) else end

    def _slash_break(self, first: int, begin: int, last: int, limit_emu: int) -> int | None:
        units = self._units
        ends, word_starts = units.ends, units.word_starts
        if ends[last] + 1 <= len(units.text) and not self._fits(begin, ends[last] + 1, limit_emu):
            if last == first:
                return last
            last -= 1
            if not units.breaks_after_slash(last):
                return last
        word_start = word_starts[last]
        if (word_start == 0 and not units.after_soft_break) or (
            ends[last] - word_start > _SLASH_REACH
        ):
            return last
        if word_start <= begin:
            return None
        while last > first and word_starts[last] == word_start:
            last -= 1
        return last


def _fill(
    text: str,
    begin: int,
    floor: int,
    limit: int,
    fits: Callable[[int, int], bool],
) -> int:
    low, high = floor, limit - 1
    while low < high:
        middle = (low + high + 1) // 2
        if fits(begin, middle):
            low = middle
        else:
            high = middle - 1
    end = low
    while end > begin and not is_character_start(text, end):
        end -= 1
    if end == begin:
        end += 1
        while end < limit and not is_character_start(text, end):
            end += 1
    return end


@dataclass(frozen=True)
class _Room:
    fitter: TextFitter
    size_pt: float
    max_lines: int

    def fits(self, text: str) -> bool:
        lines = self.fitter.wrap_lines(text, self.size_pt)
        if lines is None:
            return False
        return len(lines) <= self.max_lines and all(
            self.fitter.line_width(line, self.size_pt) <= int(self.fitter.width) for line in lines
        )

    def longest_start(self, text: str, ellipsis: str) -> int:
        low, high = 0, len(text)
        while low < high:
            middle = (low + high + 1) // 2
            if self.fits(text[:middle].rstrip() + ellipsis):
                low = middle
            else:
                high = middle - 1
        return low


def _cut_where_a_line_could_end(text: str, length: int) -> str:
    prefix = text[:length].rstrip()
    if length >= len(text) or text[length].isspace():
        return prefix
    starts = line_start_offsets(text)
    before = bisect.bisect_right(starts, length)
    if before and starts[before - 1] < length:
        return text[: starts[before - 1]].rstrip()
    return prefix


# ---------------------------------------------------------------------------
# Internal: Validation & font path resolution
# ---------------------------------------------------------------------------


def _validate_width(width: int | Length) -> int:
    if isinstance(width, bool):
        raise ValueError("width must be a positive Length or EMU int, not bool")
    val = int(width)
    if val <= 0:
        raise ValueError(f"width must be > 0, got {val}")
    return val


def _normalize_size_pt(size_pt: int | float | Length) -> float:
    if isinstance(size_pt, bool):
        raise ValueError("size_pt must be a positive number or Length, not bool")
    val = float(size_pt.pt) if isinstance(size_pt, Length) else float(size_pt)
    if not math.isfinite(val) or val <= 0:
        raise ValueError(f"size_pt must be finite and > 0, got {size_pt!r}")
    return val


def _validate_line_spacing(line_spacing: float | Length | None) -> None:
    if line_spacing is None:
        return
    if isinstance(line_spacing, bool) or not math.isfinite(line_spacing) or line_spacing <= 0:
        raise ValueError("line_spacing must be finite and positive")


def _validate_letter_spacing(letter_spacing: int | Length) -> int:
    if isinstance(letter_spacing, bool):
        raise ValueError("letter_spacing must be a finite Length or EMU int")
    val = int(letter_spacing)
    return val


def _resolve_font_path(
    *,
    font_family: str | None,
    font_file: str | None,
    bold: bool,
    italic: bool,
    weight: int | str | None,
    strict: bool,
    warn: bool | None,
    purpose: str,
    stacklevel: int,
) -> str | None:
    if font_file is not None:
        return font_file
    family = font_family or _DEFAULT_FONT_FAMILY
    path = find_font_file(family, bold=bold, italic=italic, weight=weight)
    if path is None:
        message = f"Font {family!r} is unavailable; {purpose} uses fallback metrics"
        if strict:
            raise FontNotFoundError(message)
        should_warn = warn if warn is not None else (font_family is not None)
        if should_warn:
            warnings.warn(message, FontMetricsWarning, stacklevel=stacklevel)
    return path


def _emit_fallback_warning(fallback_fonts: set[str], *, purpose: str, stacklevel: int) -> None:
    names = ", ".join(repr(f) for f in sorted(fallback_fonts))
    warnings.warn(
        f"Font(s) {names} unavailable; {purpose} uses fallback metrics (estimated=True)",
        FontMetricsWarning,
        stacklevel=stacklevel,
    )


# ---------------------------------------------------------------------------
# Internal: Read-only Word style, docDefaults, and theme resolution
# ---------------------------------------------------------------------------


class _EffectiveParagraphFormat(NamedTuple):
    left_indent: int
    right_indent: int
    first_line_indent: int
    space_before: int
    space_after: int
    line_spacing: float | Length | None
    line_spacing_rule: WD_LINE_SPACING | None
    keep_with_next: bool
    keep_together: bool
    page_break_before: bool
    widow_control: bool


class _EffectiveRunFont(NamedTuple):
    font_family: str
    size_pt: float
    bold: bool
    italic: bool
    letter_spacing: int


class _DocumentStyleContext:
    """Read-only cache of a document's styles, ``docDefaults``, and theme fonts."""

    def __init__(
        self,
        styles_by_id: dict[str, CT_Style],
        default_para_style_id: str | None,
        doc_default_ppr: Any | None,
        doc_default_rpr: Any | None,
        major_font: str,
        minor_font: str,
    ) -> None:
        self._styles_by_id = styles_by_id
        self._default_para_style_id = default_para_style_id
        self._doc_default_ppr = doc_default_ppr
        self._doc_default_rpr = doc_default_rpr
        self._major_font = major_font
        self._minor_font = minor_font
        self._font_lookup_cache: dict[tuple[str, bool, bool], str | None] = {}

    @classmethod
    def from_document(cls, document: Document) -> _DocumentStyleContext:
        return cls._from_part(document.part)

    @classmethod
    def from_paragraph(cls, paragraph: Paragraph) -> _DocumentStyleContext:
        try:
            part = paragraph.part
        except Exception:
            return cls({}, None, None, None, _DEFAULT_MAJOR_FONT, _DEFAULT_MINOR_FONT)
        return cls._from_part(part)

    @classmethod
    def _from_part(cls, part: Any) -> _DocumentStyleContext:
        styles_by_id: dict[str, CT_Style] = {}
        default_para_style_id: str | None = None
        doc_default_ppr: Any | None = None
        doc_default_rpr: Any | None = None
        major_font = _DEFAULT_MAJOR_FONT
        minor_font = _DEFAULT_MINOR_FONT

        # Read styles part without creating one if absent.
        try:
            styles_part = part.part_related_by(RT.STYLES)
        except (KeyError, AttributeError):
            styles_part = None

        if styles_part is not None:
            styles_elm = styles_part.element
            for style_elm in styles_elm.style_lst:
                sid = style_elm.styleId
                if sid:
                    styles_by_id[sid] = style_elm
                    if style_elm.default and (
                        style_elm.type is None or style_elm.type == WD_STYLE_TYPE.PARAGRAPH
                    ):
                        default_para_style_id = sid
            doc_defaults = styles_elm.find(qn("w:docDefaults"))
            if doc_defaults is not None:
                ppr_def = doc_defaults.find(qn("w:pPrDefault"))
                if ppr_def is not None:
                    doc_default_ppr = ppr_def.find(qn("w:pPr"))
                rpr_def = doc_defaults.find(qn("w:rPrDefault"))
                if rpr_def is not None:
                    doc_default_rpr = rpr_def.find(qn("w:rPr"))

        # Read theme1.xml fontScheme without creating a theme part.
        try:
            theme_part = part.part_related_by(RT.THEME)
        except (KeyError, AttributeError):
            theme_part = None

        if theme_part is not None:
            try:
                theme_root = etree.fromstring(theme_part.blob)
                major_el = theme_root.find(f".//{{{_A_NS}}}majorFont/{{{_A_NS}}}latin")
                minor_el = theme_root.find(f".//{{{_A_NS}}}minorFont/{{{_A_NS}}}latin")
                if major_el is not None and major_el.get("typeface"):
                    major_font = str(major_el.get("typeface"))
                if minor_el is not None and minor_el.get("typeface"):
                    minor_font = str(minor_el.get("typeface"))
            except Exception:
                pass

        return cls(
            styles_by_id=styles_by_id,
            default_para_style_id=default_para_style_id,
            doc_default_ppr=doc_default_ppr,
            doc_default_rpr=doc_default_rpr,
            major_font=major_font,
            minor_font=minor_font,
        )

    def resolve_font_file(
        self,
        family: str,
        bold: bool,
        italic: bool,
        *,
        strict: bool,
        fallback_fonts: set[str],
    ) -> str | None:
        key = (family, bold, italic)
        if key not in self._font_lookup_cache:
            path = find_font_file(family, bold=bold, italic=italic)
            if path is None and (bold or italic):
                # Fall back to regular face of the same installed family before
                # degrading all the way to Pillow's default font.
                path = find_font_file(family, bold=False, italic=False)
            self._font_lookup_cache[key] = path
        path = self._font_lookup_cache[key]
        if path is None:
            if strict:
                raise FontNotFoundError(
                    f"Font {family!r} is unavailable; "
                    "estimation requires an installed font when strict=True"
                )
            fallback_fonts.add(family)
        return path

    def _ppr_chain(self, paragraph: Paragraph) -> list[Any]:
        chain: list[Any] = []
        p_elm = paragraph._p  # pyright: ignore[reportPrivateUsage]
        if p_elm.pPr is not None:
            chain.append(p_elm.pPr)
        style_id: str | None = p_elm.style or self._default_para_style_id
        visited: set[str] = set()
        while style_id and style_id not in visited:
            visited.add(style_id)
            style_elm = self._styles_by_id.get(style_id)
            if style_elm is None:
                break
            ppr = style_elm.find(qn("w:pPr"))
            if ppr is not None:
                chain.append(ppr)
            style_id = cast("str | None", style_elm.basedOn_val)
        if self._doc_default_ppr is not None:
            chain.append(self._doc_default_ppr)
        return chain

    def _rpr_chain(self, paragraph: Paragraph, r_elm: CT_R | None) -> list[Any]:
        chain: list[Any] = []
        if r_elm is not None:
            if r_elm.rPr is not None:
                chain.append(r_elm.rPr)
            r_style_id: str | None = r_elm.style
            visited_c: set[str] = set()
            while r_style_id and r_style_id not in visited_c:
                visited_c.add(r_style_id)
                c_style = self._styles_by_id.get(r_style_id)
                if c_style is None:
                    break
                rpr = c_style.find(qn("w:rPr"))
                if rpr is not None:
                    chain.append(rpr)
                r_style_id = cast("str | None", c_style.basedOn_val)

        p_elm = paragraph._p  # pyright: ignore[reportPrivateUsage]
        style_id: str | None = p_elm.style or self._default_para_style_id
        visited_p: set[str] = set()
        while style_id and style_id not in visited_p:
            visited_p.add(style_id)
            p_style = self._styles_by_id.get(style_id)
            if p_style is None:
                break
            rpr = p_style.find(qn("w:rPr"))
            if rpr is not None:
                chain.append(rpr)
            style_id = cast("str | None", p_style.basedOn_val)

        if self._doc_default_rpr is not None:
            chain.append(self._doc_default_rpr)
        return chain

    def effective_paragraph_format(self, paragraph: Paragraph) -> _EffectiveParagraphFormat:
        chain = self._ppr_chain(paragraph)
        left_indent = 0
        right_indent = 0
        first_line_indent = 0
        space_before = 0
        space_after = 0
        line_spacing: float | Length | None = None
        line_spacing_rule: WD_LINE_SPACING | None = None
        keep_with_next: bool | None = None
        keep_together: bool | None = None
        page_break_before: bool | None = None
        widow_control: bool | None = None

        got_left = got_right = got_first = False
        got_before = got_after = got_line = False

        for ppr in chain:
            ppr_typed = cast("CT_PPr", ppr)
            if not got_left and ppr_typed.ind_left is not None:
                left_indent = int(ppr_typed.ind_left)
                got_left = True
            if not got_right and ppr_typed.ind_right is not None:
                right_indent = int(ppr_typed.ind_right)
                got_right = True
            if not got_first and ppr_typed.first_line_indent is not None:
                first_line_indent = int(ppr_typed.first_line_indent)
                got_first = True
            sp_before = cast("Length | None", getattr(ppr, "spacing_before", None))
            if not got_before and sp_before is not None:
                space_before = int(sp_before)
                got_before = True
            sp_after = cast("Length | None", getattr(ppr, "spacing_after", None))
            if not got_after and sp_after is not None:
                space_after = int(sp_after)
                got_after = True
            raw_line = cast("Length | None", getattr(ppr, "spacing_line", None))
            if not got_line and raw_line is not None:
                raw_rule = cast("WD_LINE_SPACING | None", getattr(ppr, "spacing_lineRule", None))
                if raw_rule is None or raw_rule == WD_LINE_SPACING.MULTIPLE:
                    line_spacing = int(raw_line) / float(Pt(12))
                    line_spacing_rule = WD_LINE_SPACING.MULTIPLE
                else:
                    line_spacing = Emu(int(raw_line))
                    line_spacing_rule = raw_rule
                got_line = True
            kn = cast("bool | None", getattr(ppr, "keepNext_val", None))
            if keep_with_next is None and kn is not None:
                keep_with_next = bool(kn)
            kl = cast("bool | None", getattr(ppr, "keepLines_val", None))
            if keep_together is None and kl is not None:
                keep_together = bool(kl)
            pbb = cast("bool | None", getattr(ppr, "pageBreakBefore_val", None))
            if page_break_before is None and pbb is not None:
                page_break_before = bool(pbb)
            wc = cast("bool | None", getattr(ppr, "widowControl_val", None))
            if widow_control is None and wc is not None:
                widow_control = bool(wc)

        return _EffectiveParagraphFormat(
            left_indent=left_indent,
            right_indent=right_indent,
            first_line_indent=first_line_indent,
            space_before=space_before,
            space_after=space_after,
            line_spacing=line_spacing,
            line_spacing_rule=line_spacing_rule,
            keep_with_next=bool(keep_with_next) if keep_with_next is not None else False,
            keep_together=bool(keep_together) if keep_together is not None else False,
            page_break_before=bool(page_break_before) if page_break_before is not None else False,
            widow_control=True if widow_control is None else bool(widow_control),
        )

    def effective_run_font(self, paragraph: Paragraph, r_elm: CT_R | None) -> _EffectiveRunFont:
        chain = self._rpr_chain(paragraph, r_elm)
        family: str | None = None
        size_pt: float | None = None
        bold: bool | None = None
        italic: bool | None = None
        letter_spacing: int | None = None

        for rpr in chain:
            rpr_typed = cast("CT_RPr", rpr)
            if family is None:
                family = self._extract_font_family(rpr)
            if size_pt is None and rpr_typed.sz_val is not None:
                size_pt = float(rpr_typed.sz_val.pt)
            if bold is None:
                b_el = cast("CT_OnOff | None", rpr.find(qn("w:b")))
                if b_el is not None:
                    bold = bool(b_el.val)
            if italic is None:
                i_el = cast("CT_OnOff | None", rpr.find(qn("w:i")))
                if i_el is not None:
                    italic = bool(i_el.val)
            if letter_spacing is None:
                spacing_el = rpr.find(qn("w:spacing"))
                if spacing_el is not None:
                    val_str = spacing_el.get(qn("w:val"))
                    if val_str is not None:
                        with contextlib.suppress(ValueError):
                            letter_spacing = int(val_str) * _EMU_PER_TWIP

        return _EffectiveRunFont(
            font_family=family or self._minor_font or _DEFAULT_FONT_FAMILY,
            size_pt=size_pt if size_pt is not None and size_pt > 0 else _DEFAULT_FONT_SIZE_PT,
            bold=bool(bold),
            italic=bool(italic),
            letter_spacing=letter_spacing or 0,
        )

    def _extract_font_family(self, rpr: Any) -> str | None:
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            return None
        for attr in ("w:ascii", "w:hAnsi", "w:cs"):
            val = rfonts.get(qn(attr))
            if val:
                return str(val)
        for theme_attr in ("w:asciiTheme", "w:hAnsiTheme"):
            tval = rfonts.get(qn(theme_attr))
            if tval:
                low = str(tval).lower()
                if "major" in low:
                    return self._major_font
                if "minor" in low:
                    return self._minor_font
        return None


# ---------------------------------------------------------------------------
# Internal: Paragraph column width & multi-run measurement
# ---------------------------------------------------------------------------


def _resolve_paragraph_column_width(paragraph: Paragraph) -> int:
    """Resolve the available column width for *paragraph* without mutating XML."""
    from power_docx.section import Section

    p_elm = paragraph._p  # pyright: ignore[reportPrivateUsage]
    parent = p_elm.getparent()

    # Case 1: Inside a table cell <w:tc>.
    if parent is not None and isinstance(parent, CT_Tc):
        cell_w = _resolve_cell_width(parent, paragraph)
        return max(1, cell_w - 2 * _DEFAULT_CELL_PAD_X)

    # Case 2: Direct child of <w:body> — locate the owning section's <w:sectPr>.
    if parent is not None and parent.tag == qn("w:body"):
        sect_pr = _find_owning_sectPr(p_elm, parent)
        if sect_pr is not None:
            try:
                sec = Section(sect_pr, paragraph.part)  # pyright: ignore[reportArgumentType]
                return max(1, int(sec.content_box.width))
            except Exception:
                pass

    # Fallback: first section of document part if reachable, else US Letter default column.
    try:
        doc_elm = cast("Any", paragraph.part.element)
        body = doc_elm.body
        sect_pr = body.find(qn("w:sectPr"))
        if sect_pr is not None:
            sec = Section(sect_pr, paragraph.part)  # pyright: ignore[reportArgumentType]
            return max(1, int(sec.content_box.width))
    except Exception:
        pass
    return int(DEFAULT_PAGE_WIDTH) - 2 * int(DEFAULT_MARGIN)


def _find_owning_sectPr(p_elm: Any, body: Any) -> Any | None:
    """Find the `<w:sectPr>` governing *p_elm* inside *body*."""
    seen = False
    for child in body:
        if child is p_elm:
            seen = True
        if seen and child.tag == qn("w:p"):
            ppr = child.find(qn("w:pPr"))
            if ppr is not None:
                sect_pr = ppr.find(qn("w:sectPr"))
                if sect_pr is not None:
                    return sect_pr
    return body.find(qn("w:sectPr"))


def _resolve_cell_width(tc: CT_Tc, paragraph: Paragraph) -> int:
    if tc.width is not None and int(tc.width) > 0:
        return int(tc.width)
    tbl = tc.getparent()
    while tbl is not None and not isinstance(tbl, CT_Tbl):
        tbl = tbl.getparent()
    if isinstance(tbl, CT_Tbl):
        grid = tbl.find(qn("w:tblGrid"))
        if grid is not None:
            grid_cols = grid.findall(qn("w:gridCol"))
            offset = tc.grid_offset
            span = tc.grid_span
            total = 0
            for idx in range(offset, min(offset + span, len(grid_cols))):
                gc = cast("CT_TblGridCol", grid_cols[idx])
                w = gc.w
                if w is not None:
                    total += int(w)
            if total > 0:
                return total
            if grid_cols:
                return max(1, _resolve_table_fallback_width(tbl, paragraph) // len(grid_cols))
    return int(Inches(2.0))


def _resolve_table_fallback_width(tbl: CT_Tbl, paragraph: Paragraph) -> int:
    from power_docx.section import Section

    parent = tbl.getparent()
    if parent is not None and parent.tag == qn("w:body"):
        sect_pr = _find_owning_sectPr(tbl, parent)
        if sect_pr is not None:
            try:
                sec = Section(sect_pr, paragraph.part)  # pyright: ignore[reportArgumentType]
                return max(1, int(sec.content_box.width))
            except Exception:
                pass
    return int(DEFAULT_PAGE_WIDTH) - 2 * int(DEFAULT_MARGIN)


def _paragraph_has_inline_drawing(paragraph: Paragraph) -> bool:
    p_elm = paragraph._p  # pyright: ignore[reportPrivateUsage]
    return bool(p_elm.findall(f".//{{{_WP_NS}}}inline"))


class _InlineAtom(NamedTuple):
    kind: Literal["text", "space", "tab", "drawing", "linebreak"]
    text: str
    width: int
    height: int
    font_file: str | None
    size_pt: float
    letter_spacing: int


def _iter_paragraph_runs(paragraph: Paragraph) -> list[CT_R]:
    """Return all `<w:r>` elements in document order (including inside hyperlinks)."""
    p_elm = paragraph._p  # pyright: ignore[reportPrivateUsage]
    runs: list[CT_R] = []
    for child in p_elm:
        if child.tag == qn("w:r"):
            runs.append(cast("CT_R", child))
        elif child.tag == qn("w:hyperlink"):
            for sub in child:
                if sub.tag == qn("w:r"):
                    runs.append(cast("CT_R", sub))
    return runs


def _measure_paragraph_internal(
    *,
    paragraph: Paragraph,
    column_width: int,
    ctx: _DocumentStyleContext,
    strict: bool,
    fallback_fonts: set[str],
) -> tuple[LineEstimate, bool]:
    """Measure *paragraph* inside *column_width*, returning ``(LineEstimate, has_page_break)``."""
    pfmt = ctx.effective_paragraph_format(paragraph)
    avail_w = max(1, column_width - pfmt.left_indent - pfmt.right_indent)
    runs = _iter_paragraph_runs(paragraph)

    if not runs:
        base_font = ctx.effective_run_font(paragraph, None)
        base_font_path = ctx.resolve_font_file(
            base_font.font_family,
            base_font.bold,
            base_font.italic,
            strict=strict,
            fallback_fonts=fallback_fonts,
        )
        base_pitch = _line_pitch(
            base_font.size_pt,
            base_font_path,
            pfmt.line_spacing,
            pfmt.line_spacing_rule,
        )
        return (
            LineEstimate(
                line_count=1,
                lines=("",),
                height=Emu(base_pitch),
                total_height=Emu(pfmt.space_before + base_pitch + pfmt.space_after),
                space_before=Emu(pfmt.space_before),
                space_after=Emu(pfmt.space_after),
                column_width=Emu(avail_w),
                used_fallback=bool(fallback_fonts),
                fallback_fonts=tuple(sorted(fallback_fonts)),
                estimated=True,
            ),
            False,
        )

    # Check if we can take the fast uniform-run path (single style, no tabs/drawings/page breaks).
    has_page_break = False
    has_special = False
    run_fonts: list[tuple[CT_R, _EffectiveRunFont, str | None]] = []

    for r_elm in runs:
        rf = ctx.effective_run_font(paragraph, r_elm)
        run_has_text = False
        for child in r_elm:
            tag = child.tag
            if tag == qn("w:t") and (child.text or ""):
                run_has_text = True
            elif tag == qn("w:br"):
                br_type = child.get(qn("w:type"))
                if br_type in ("page", "column"):
                    has_page_break = True
                    has_special = True
            elif tag in (qn("w:tab"), qn("w:drawing"), qn("w:pict")):
                has_special = True
        if run_has_text:
            fpath = ctx.resolve_font_file(
                rf.font_family,
                rf.bold,
                rf.italic,
                strict=strict,
                fallback_fonts=fallback_fonts,
            )
        else:
            # Non-text run (e.g. standalone page break or inline image): look up
            # font if available without forcing strict failure or fallback warning.
            fpath = find_font_file(rf.font_family, bold=rf.bold, italic=rf.italic)
        run_fonts.append((r_elm, rf, fpath))

    first_rf = run_fonts[0][1]
    first_fpath = run_fonts[0][2]
    first_pitch = _line_pitch(
        first_rf.size_pt,
        first_fpath,
        pfmt.line_spacing,
        pfmt.line_spacing_rule,
    )
    uniform = (not has_special) and all(rf == first_rf for _r, rf, _fp in run_fonts)

    if uniform:
        text = paragraph.text
        fitter = TextFitter(
            avail_w,
            font_file=first_fpath,
            letter_spacing=first_rf.letter_spacing,
            line_spacing=pfmt.line_spacing,
            line_spacing_rule=pfmt.line_spacing_rule,
            first_line_indent=pfmt.first_line_indent,
            break_long_words=True,
        )
        lines = fitter.wrap_lines(text, first_rf.size_pt)
        if lines is None:
            lines = [text]
        height = first_pitch * len(lines)
        return (
            LineEstimate(
                line_count=len(lines),
                lines=tuple(lines),
                height=Emu(height),
                total_height=Emu(pfmt.space_before + height + pfmt.space_after),
                space_before=Emu(pfmt.space_before),
                space_after=Emu(pfmt.space_after),
                column_width=Emu(avail_w),
                used_fallback=bool(fallback_fonts),
                fallback_fonts=tuple(sorted(fallback_fonts)),
                estimated=True,
            ),
            has_page_break,
        )

    # Multi-run / mixed-font / drawing / tab path.
    atoms: list[_InlineAtom] = []
    for r_elm, rf, fpath in run_fonts:
        pitch = _line_pitch(rf.size_pt, fpath, pfmt.line_spacing, pfmt.line_spacing_rule)
        for child in r_elm:
            tag = child.tag
            if tag == qn("w:t"):
                chunk = child.text or ""
                if chunk:
                    _append_text_atoms(atoms, chunk, fpath, rf.size_pt, rf.letter_spacing, pitch)
            elif tag == qn("w:tab"):
                atoms.append(_InlineAtom("tab", "\t", 0, pitch, fpath, rf.size_pt, 0))
            elif tag == qn("w:cr"):
                atoms.append(_InlineAtom("linebreak", "", 0, pitch, fpath, rf.size_pt, 0))
            elif tag == qn("w:br"):
                br_type = child.get(qn("w:type"))
                if br_type in ("page", "column"):
                    has_page_break = True
                else:
                    atoms.append(_InlineAtom("linebreak", "", 0, pitch, fpath, rf.size_pt, 0))
            elif tag == qn("w:drawing"):
                for inline in child.findall(f".//{{{_WP_NS}}}inline"):
                    ext = inline.find(f"{{{_WP_NS}}}extent")
                    if ext is not None:
                        cx = int(ext.get("cx", "0"))
                        cy = int(ext.get("cy", "0"))
                        atoms.append(
                            _InlineAtom(
                                "drawing", "[image]", max(0, cx), max(pitch, cy), None, 0.0, 0
                            )
                        )

    if not atoms:
        return (
            LineEstimate(
                line_count=1,
                lines=("",),
                height=Emu(first_pitch),
                total_height=Emu(pfmt.space_before + first_pitch + pfmt.space_after),
                space_before=Emu(pfmt.space_before),
                space_after=Emu(pfmt.space_after),
                column_width=Emu(avail_w),
                used_fallback=bool(fallback_fonts),
                fallback_fonts=tuple(sorted(fallback_fonts)),
                estimated=True,
            ),
            has_page_break,
        )

    wrapped_lines, line_heights = _wrap_mixed_atoms(
        atoms=atoms,
        first_line_width=max(1, avail_w - pfmt.first_line_indent),
        subsequent_width=avail_w,
        default_pitch=first_pitch,
    )
    total_h = sum(line_heights)
    return (
        LineEstimate(
            line_count=len(wrapped_lines),
            lines=tuple(wrapped_lines),
            height=Emu(total_h),
            total_height=Emu(pfmt.space_before + total_h + pfmt.space_after),
            space_before=Emu(pfmt.space_before),
            space_after=Emu(pfmt.space_after),
            column_width=Emu(avail_w),
            used_fallback=bool(fallback_fonts),
            fallback_fonts=tuple(sorted(fallback_fonts)),
            estimated=True,
        ),
        has_page_break,
    )


def _append_text_atoms(
    atoms: list[_InlineAtom],
    text: str,
    font_file: str | None,
    size_pt: float,
    letter_spacing: int,
    pitch: int,
) -> None:
    # Split preserving spaces and UAX #14 break points within words.
    for token in re.findall(r"[^\S\u00a0\u2007\u202f]+|[\S\u00a0\u2007\u202f]+", text):
        if token.isspace():
            w = int(_advance(token, size_pt, font_file) * _EMU_PER_PT) + letter_spacing * len(token)
            atoms.append(_InlineAtom("space", token, w, pitch, font_file, size_pt, letter_spacing))
        else:
            prev = 0
            for offset in (*break_offsets(token), len(token)):
                part = token[prev:offset]
                prev = offset
                if not part:
                    continue
                w = _rendered_size(part, size_pt, font_file)[0] + letter_spacing * len(part)
                gaps = asian_latin_gaps(part)
                if gaps:
                    w += int(gaps * _ASIAN_LATIN_GAP_EM * size_pt * _EMU_PER_PT)
                atoms.append(
                    _InlineAtom("text", part, w, pitch, font_file, size_pt, letter_spacing)
                )


def _wrap_mixed_atoms(
    *,
    atoms: list[_InlineAtom],
    first_line_width: int,
    subsequent_width: int,
    default_pitch: int,
) -> tuple[list[str], list[int]]:
    lines: list[str] = []
    heights: list[int] = []
    cur_text: list[str] = []
    cur_w = 0
    cur_h = default_pitch

    def flush() -> None:
        nonlocal cur_text, cur_w, cur_h
        lines.append("".join(cur_text).rstrip())
        heights.append(cur_h)
        cur_text = []
        cur_w = 0
        cur_h = default_pitch

    for atom in atoms:
        limit = first_line_width if not lines else subsequent_width
        if atom.kind == "linebreak":
            cur_h = max(cur_h, atom.height)
            flush()
            continue
        if atom.kind == "tab":
            next_stop = ((cur_w // _DEFAULT_TAB_STOP_EMU) + 1) * _DEFAULT_TAB_STOP_EMU
            if next_stop > limit and cur_text:
                flush()
                cur_w = _DEFAULT_TAB_STOP_EMU
            else:
                cur_w = next_stop
            cur_text.append("\t")
            cur_h = max(cur_h, atom.height)
            continue
        if atom.kind == "space":
            if not cur_text:
                continue
            cur_text.append(atom.text)
            cur_w += atom.width
            cur_h = max(cur_h, atom.height)
            continue
        # Text or inline drawing atom
        if cur_w > 0 and cur_w + atom.width > limit:
            flush()
            limit = subsequent_width
        if atom.kind == "text" and atom.width > limit and len(atom.text) > 1:
            # Break long word across lines character by character
            fitter = TextFitter(
                limit,
                font_file=atom.font_file,
                letter_spacing=atom.letter_spacing,
                break_long_words=True,
            )
            pieces = fitter.wrap_lines(atom.text, atom.size_pt) or [atom.text]
            for idx, piece in enumerate(pieces):
                if idx > 0:
                    flush()
                cur_text.append(piece)
                cur_w = fitter.line_width(piece, atom.size_pt)
                cur_h = max(cur_h, atom.height)
        else:
            cur_text.append(atom.text)
            cur_w += atom.width
            cur_h = max(cur_h, atom.height)

    flush()
    return lines, heights


def _per_line_heights(est: LineEstimate) -> tuple[int, ...]:
    if est.line_count <= 0:
        return ()
    base = int(est.height) // est.line_count
    rem = int(est.height) - base * est.line_count
    return tuple(base + (1 if i < rem else 0) for i in range(est.line_count))


# ---------------------------------------------------------------------------
# Internal: Table measurement & body block collection
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class _BodyBlock:
    kind: Literal["paragraph", "table"]
    block_index: int
    item_index: int
    section_index: int
    paragraph: Paragraph | None = None
    table: Table | None = None


@dataclass(frozen=True)
class _MeasuredTableRow:
    height: int
    line_count: int
    cant_split: bool
    is_header: bool


@dataclass(frozen=True)
class _MeasuredBlock:
    kind: Literal["paragraph", "table"]
    block_index: int
    item_index: int
    section_index: int
    space_before: int
    space_after: int
    line_heights: tuple[int, ...]
    line_count: int
    total_content_height: int
    keep_with_next: bool
    keep_together: bool
    widow_control: bool
    page_break_before: bool
    inline_page_break: bool
    only_page_break: bool
    table_rows: tuple[_MeasuredTableRow, ...] = ()


def _collect_body_blocks(document: Document, body: Any, num_sections: int) -> list[_BodyBlock]:
    from power_docx.table import Table
    from power_docx.text.paragraph import Paragraph

    blocks: list[_BodyBlock] = []
    sec_idx = 0
    block_idx = 0
    para_idx = 0
    tbl_idx = 0

    for child in body:
        if isinstance(child, CT_P):
            p = Paragraph(child, document._body)  # pyright: ignore[reportPrivateUsage]
            blocks.append(
                _BodyBlock(
                    kind="paragraph",
                    block_index=block_idx,
                    item_index=para_idx,
                    section_index=min(sec_idx, num_sections - 1),
                    paragraph=p,
                )
            )
            block_idx += 1
            para_idx += 1
            if child.pPr is not None and child.pPr.find(qn("w:sectPr")) is not None:
                sec_idx = min(sec_idx + 1, num_sections - 1)
        elif isinstance(child, CT_Tbl):
            tbl = Table(child, document._body)  # pyright: ignore[reportPrivateUsage]
            blocks.append(
                _BodyBlock(
                    kind="table",
                    block_index=block_idx,
                    item_index=tbl_idx,
                    section_index=min(sec_idx, num_sections - 1),
                    table=tbl,
                )
            )
            block_idx += 1
            tbl_idx += 1
    return blocks


def _measure_table_rows(
    *,
    table: Table,
    column_width: int,
    ctx: _DocumentStyleContext,
    strict: bool,
    fallback_fonts: set[str],
) -> list[_MeasuredTableRow]:
    from power_docx.text.paragraph import Paragraph

    tbl = table._tbl  # pyright: ignore[reportPrivateUsage]
    grid = tbl.find(qn("w:tblGrid"))
    grid_widths: list[int] = []
    if grid is not None:
        for gc_elm in grid.findall(qn("w:gridCol")):
            gc = cast("CT_TblGridCol", gc_elm)
            gc_w = gc.w
            grid_widths.append(int(gc_w) if gc_w is not None and int(gc_w) > 0 else 0)

    measured_rows: list[_MeasuredTableRow] = []
    for tr in tbl.tr_lst:
        max_cell_h = 0
        max_cell_lines = 1
        tcs = tr.tc_lst
        fallback_col_w = max(1, column_width // max(1, len(tcs)))

        for tc in tcs:
            # Skip vertical-merge continuation cells (content lives in root cell).
            if tc.vMerge == "continue":
                continue
            cell_w = _tc_width_emu(tc, grid_widths, fallback_col_w)
            inner_w = max(1, cell_w - 2 * _DEFAULT_CELL_PAD_X)
            cell_h = 0
            cell_lines = 0
            prev_after = 0
            p_elms = tc.xpath("./w:p")
            for idx, p_elm in enumerate(p_elms):
                p = Paragraph(cast("CT_P", p_elm), table)
                est, _ = _measure_paragraph_internal(
                    paragraph=p,
                    column_width=inner_w,
                    ctx=ctx,
                    strict=strict,
                    fallback_fonts=fallback_fonts,
                )
                if idx > 0:
                    cell_h += max(prev_after, int(est.space_before))
                cell_h += int(est.height)
                prev_after = int(est.space_after)
                cell_lines += est.line_count

            cell_total_h = cell_h + 2 * _DEFAULT_CELL_PAD_Y
            if cell_total_h > max_cell_h:
                max_cell_h = cell_total_h
            if cell_lines > max_cell_lines:
                max_cell_lines = cell_lines

        # Respect explicit row height rules (w:trHeight).
        tr_h = tr.trHeight_val
        tr_rule = tr.trHeight_hRule
        row_h = max(max_cell_h, int(Pt(14)))
        if tr_h is not None and int(tr_h) > 0:
            row_h = (
                int(tr_h) if tr_rule == WD_ROW_HEIGHT_RULE.EXACTLY else max(row_h, int(tr_h))
            )

        tr_pr = tr.trPr
        cant_split = _tr_on_off(tr_pr, "w:cantSplit")
        is_header = _tr_on_off(tr_pr, "w:tblHeader")
        measured_rows.append(
            _MeasuredTableRow(
                height=row_h,
                line_count=max_cell_lines,
                cant_split=cant_split,
                is_header=is_header,
            )
        )
    return measured_rows


def _tc_width_emu(tc: CT_Tc, grid_widths: list[int], fallback_w: int) -> int:
    if tc.width is not None and int(tc.width) > 0:
        return int(tc.width)
    if grid_widths:
        start = tc.grid_offset
        span = tc.grid_span
        total = sum(grid_widths[i] for i in range(start, min(start + span, len(grid_widths))))
        if total > 0:
            return total
    return fallback_w


def _tr_on_off(tr_pr: Any | None, tag_name: str) -> bool:
    if tr_pr is None:
        return False
    el = tr_pr.find(qn(tag_name))
    if el is None:
        return False
    val = el.get(qn("w:val"))
    if val is None:
        return True
    return str(val).lower() not in ("0", "false", "off")


# ---------------------------------------------------------------------------
# Internal: Flow pagination simulator
# ---------------------------------------------------------------------------


def _simulate_pagination(
    *,
    measured_blocks: list[_MeasuredBlock],
    section_boxes: list[ContentBox],
    section_starts: list[WD_SECTION],
) -> tuple[list[BlockPlacement], int, list[int]]:
    num_sections = len(section_boxes)
    if not measured_blocks:
        return [], max(1, num_sections), [1] * max(1, num_sections)

    page_num = 1
    cursor_y = 0
    prev_after = 0
    cur_sec = measured_blocks[0].section_index
    sec_first_page: dict[int, int] = {cur_sec: 1}
    sec_last_page: dict[int, int] = {cur_sec: 1}
    placements: list[BlockPlacement] = []

    def new_page() -> None:
        nonlocal page_num, cursor_y, prev_after
        page_num += 1
        cursor_y = 0
        prev_after = 0

    def page_height(sec_idx: int) -> int:
        return max(1, int(section_boxes[sec_idx].height))

    def min_kept_height(blk: _MeasuredBlock) -> int:
        if blk.kind == "table":
            return blk.table_rows[0].height if blk.table_rows else 0
        if blk.only_page_break or blk.line_count == 0:
            return 0
        if blk.keep_together or (blk.widow_control and blk.line_count <= 3):
            return blk.total_content_height
        keep_n = 2 if (blk.widow_control and blk.line_count >= 2) else 1
        return sum(blk.line_heights[:keep_n])

    i = 0
    n = len(measured_blocks)
    while i < n:
        blk = measured_blocks[i]

        # Section transition
        if blk.section_index != cur_sec:
            for s in range(cur_sec + 1, blk.section_index + 1):
                start_type = section_starts[s] if s < len(section_starts) else WD_SECTION.NEW_PAGE
                if start_type != WD_SECTION.CONTINUOUS:
                    new_page()
                sec_first_page.setdefault(s, page_num)
                sec_last_page[s] = page_num
            cur_sec = blk.section_index

        sec_first_page.setdefault(cur_sec, page_num)
        max_h = page_height(cur_sec)

        # Standalone page-break paragraph (e.g., doc.add_page_break())
        if blk.only_page_break:
            start_p = page_num
            new_page()
            placements.append(
                BlockPlacement(
                    kind="paragraph",
                    block_index=blk.block_index,
                    item_index=blk.item_index,
                    section_index=blk.section_index,
                    start_page=start_p,
                    end_page=start_p,
                    line_count=0,
                    height=Emu(0),
                    lines_on_start_page=0,
                    lines_on_end_page=0,
                    split_across_pages=False,
                )
            )
            sec_last_page[cur_sec] = page_num
            i += 1
            continue

        # Explicit page_break_before
        if blk.page_break_before and cursor_y > 0:
            new_page()

        # Lookahead for keep_with_next chains (e.g. heading + first body paragraph)
        if blk.kind == "paragraph" and blk.keep_with_next and cursor_y > 0:
            chain_h = _keep_with_next_chain_height(
                measured_blocks,
                start_idx=i,
                cur_sec=cur_sec,
                prev_after=prev_after,
                min_kept_fn=min_kept_height,
            )
            if cursor_y + chain_h > max_h and chain_h <= max_h:
                new_page()

        gap = 0 if cursor_y == 0 else max(prev_after, blk.space_before)

        if blk.kind == "table":
            placement, page_num, cursor_y, prev_after = _place_table(
                blk=blk,
                page_num=page_num,
                cursor_y=cursor_y,
                gap=gap,
                max_h=max_h,
            )
            placements.append(placement)
            sec_last_page[cur_sec] = page_num
            i += 1
            continue

        # Paragraph placement
        placement, page_num, cursor_y, prev_after = _place_paragraph(
            blk=blk,
            page_num=page_num,
            cursor_y=cursor_y,
            gap=gap,
            max_h=max_h,
        )
        placements.append(placement)
        if blk.inline_page_break:
            new_page()
        sec_last_page[cur_sec] = page_num
        i += 1

    # Account for any trailing empty sections beyond the last placed block
    for s in range(cur_sec + 1, num_sections):
        start_type = section_starts[s] if s < len(section_starts) else WD_SECTION.NEW_PAGE
        if start_type != WD_SECTION.CONTINUOUS:
            new_page()
        sec_first_page.setdefault(s, page_num)
        sec_last_page[s] = page_num

    section_counts = [
        max(1, sec_last_page.get(s, 1) - sec_first_page.get(s, 1) + 1)
        for s in range(num_sections)
    ]
    return placements, page_num, section_counts


def _keep_with_next_chain_height(
    blocks: list[_MeasuredBlock],
    *,
    start_idx: int,
    cur_sec: int,
    prev_after: int,
    min_kept_fn: Any,
) -> int:
    total = 0
    running_after = prev_after
    j = start_idx
    n = len(blocks)
    while j < n:
        b = blocks[j]
        if b.section_index != cur_sec:
            break
        if j > start_idx and (b.page_break_before or b.only_page_break):
            break
        gap = max(running_after, b.space_before)
        if b.kind == "paragraph" and b.keep_with_next:
            total += gap + b.total_content_height
            running_after = b.space_after
            j += 1
            if b.inline_page_break:
                break
        else:
            total += gap + int(min_kept_fn(b))
            break
    return total


def _place_paragraph(
    *,
    blk: _MeasuredBlock,
    page_num: int,
    cursor_y: int,
    gap: int,
    max_h: int,
) -> tuple[BlockPlacement, int, int, int]:
    line_heights = blk.line_heights
    total_lines = len(line_heights)
    total_h = sum(line_heights)

    # Fits completely on current page
    if cursor_y + gap + total_h <= max_h:
        cursor_y += gap + total_h
        return (
            BlockPlacement(
                kind="paragraph",
                block_index=blk.block_index,
                item_index=blk.item_index,
                section_index=blk.section_index,
                start_page=page_num,
                end_page=page_num,
                line_count=total_lines,
                height=Emu(total_h),
                lines_on_start_page=total_lines,
                lines_on_end_page=total_lines,
                split_across_pages=False,
            ),
            page_num,
            cursor_y,
            blk.space_after,
        )

    # Doesn't fit completely. If keep_together (or <= 3 lines with widow_control)
    # and we're not already at the top of a page, push whole paragraph to next page.
    cannot_split_nicely = blk.keep_together or (blk.widow_control and total_lines <= 3)
    if cursor_y > 0 and cannot_split_nicely and total_h <= max_h:
        page_num += 1
        cursor_y = total_h
        return (
            BlockPlacement(
                kind="paragraph",
                block_index=blk.block_index,
                item_index=blk.item_index,
                section_index=blk.section_index,
                start_page=page_num,
                end_page=page_num,
                line_count=total_lines,
                height=Emu(total_h),
                lines_on_start_page=total_lines,
                lines_on_end_page=total_lines,
                split_across_pages=False,
            ),
            page_num,
            cursor_y,
            blk.space_after,
        )

    # Split paragraph across pages line-by-line (respecting widow_control).
    remaining_idx = 0
    start_page: int | None = None
    lines_on_start = 0
    lines_on_end = 0
    cur_y = cursor_y
    cur_gap = gap

    while remaining_idx < total_lines:
        avail = max_h - cur_y - cur_gap
        fit_count = 0
        used = 0
        for h in line_heights[remaining_idx:]:
            if used + h <= avail:
                used += h
                fit_count += 1
            else:
                break

        rem_count = total_lines - remaining_idx

        # Apply widow/orphan rules when splitting.
        if fit_count < rem_count:
            if fit_count == 0:
                if cur_y > 0:
                    page_num += 1
                    cur_y = 0
                    cur_gap = 0
                    continue
                # Even on a fresh page, force at least 1 line so loop always progresses.
                fit_count = 1
                used = line_heights[remaining_idx]
            elif blk.widow_control:
                # Orphan check: don't leave a lone first line at the bottom of a page.
                if remaining_idx == 0 and fit_count == 1 and cur_y > 0:
                    page_num += 1
                    cur_y = 0
                    cur_gap = 0
                    continue
                # Widow check: don't push a lone final line onto the next page.
                if rem_count - fit_count == 1:
                    if fit_count >= 3 or (remaining_idx > 0 and fit_count >= 2):
                        fit_count -= 1
                        used = sum(line_heights[remaining_idx : remaining_idx + fit_count])
                    elif cur_y > 0:
                        # Pulling 1 line down would leave an orphan; push whole paragraph.
                        page_num += 1
                        cur_y = 0
                        cur_gap = 0
                        continue

        if start_page is None:
            start_page = page_num
            lines_on_start = fit_count
        lines_on_end = fit_count
        cur_y += cur_gap + used
        remaining_idx += fit_count
        if remaining_idx < total_lines:
            page_num += 1
            cur_y = 0
            cur_gap = 0

    assert start_page is not None
    return (
        BlockPlacement(
            kind="paragraph",
            block_index=blk.block_index,
            item_index=blk.item_index,
            section_index=blk.section_index,
            start_page=start_page,
            end_page=page_num,
            line_count=total_lines,
            height=Emu(total_h),
            lines_on_start_page=lines_on_start,
            lines_on_end_page=lines_on_end,
            split_across_pages=page_num > start_page,
        ),
        page_num,
        cur_y,
        blk.space_after,
    )


def _place_table(
    *,
    blk: _MeasuredBlock,
    page_num: int,
    cursor_y: int,
    gap: int,
    max_h: int,
) -> tuple[BlockPlacement, int, int, int]:
    rows = blk.table_rows
    if not rows:
        return (
            BlockPlacement(
                kind="table",
                block_index=blk.block_index,
                item_index=blk.item_index,
                section_index=blk.section_index,
                start_page=page_num,
                end_page=page_num,
                line_count=0,
                height=Emu(0),
                lines_on_start_page=0,
                lines_on_end_page=0,
                split_across_pages=False,
            ),
            page_num,
            cursor_y,
            0,
        )

    # Leading repeating header rows (w:tblHeader)
    header_height = 0
    for r in rows:
        if r.is_header:
            header_height += r.height
        else:
            break

    start_page: int | None = None
    lines_on_start = 0
    lines_on_end = 0
    cur_y = cursor_y
    cur_gap = gap
    total_h = 0

    for row_idx, row in enumerate(rows):
        if cur_y > 0 and cur_y + cur_gap + row.height > max_h:
            page_num += 1
            has_repeat_hdr = header_height > 0 and row_idx > 0 and not row.is_header
            cur_y = header_height if has_repeat_hdr else 0
            cur_gap = 0
            lines_on_end = 0

        if start_page is None:
            start_page = page_num
        cur_y += cur_gap + row.height
        cur_gap = 0
        total_h += row.height
        if page_num == start_page:
            lines_on_start += row.line_count
        lines_on_end += row.line_count

    assert start_page is not None
    return (
        BlockPlacement(
            kind="table",
            block_index=blk.block_index,
            item_index=blk.item_index,
            section_index=blk.section_index,
            start_page=start_page,
            end_page=page_num,
            line_count=blk.line_count,
            height=Emu(total_h),
            lines_on_start_page=lines_on_start,
            lines_on_end_page=lines_on_end,
            split_across_pages=page_num > start_page,
        ),
        page_num,
        cur_y,
        0,
    )
