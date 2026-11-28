"""Page and geometry model for page-aware Word document authoring.

Word documents use flow layout where every section's usable "canvas" is its
text column: the page rectangle minus margins and binding gutter.  This module
provides immutable geometry value objects (:class:`PageSize`,
:class:`ContentBox`) and pure helpers for computing column widths, clamping
media to the text column, and configuring section page geometry without raw EMU
arithmetic.

Typical usage::

    from power_docx import ContentBox, Document, PageSize
    from power_docx.shared import Inches

    doc = Document()
    doc.sections[0].set_page_size(PageSize.A4).set_margins(all=Inches(1.0))

    box = doc.content_box
    widths = box.column_widths([1, 2, 1])
    table = doc.add_table(rows=2, cols=3, style="Table Grid", col_widths=widths)
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import TYPE_CHECKING, ClassVar, Sequence

from power_docx.enum.section import WD_ORIENTATION
from power_docx.shared import Emu, Inches, Length, Mm, Twips

if TYPE_CHECKING:
    from power_docx.section import Section

__all__ = [
    "ContentBox",
    "DEFAULT_MARGIN",
    "DEFAULT_PAGE_HEIGHT",
    "DEFAULT_PAGE_WIDTH",
    "PAGE_SIZES",
    "PageSize",
    "content_box",
    "distribute_widths",
    "set_margins",
    "set_page_size",
    "set_section_orientation",
]

# Word's implicit defaults when `<w:pgSz>` or `<w:pgMar>` attributes are absent.
DEFAULT_PAGE_WIDTH: Emu = Emu(Inches(8.5))
DEFAULT_PAGE_HEIGHT: Emu = Emu(Inches(11.0))
DEFAULT_MARGIN: Emu = Emu(Inches(1.0))


@dataclass(frozen=True)
class PageSize:
    """Immutable physical page dimensions ``(width, height)`` in EMU.

    Standard paper presets are exposed as class attributes (in portrait
    orientation) and via :meth:`from_name`:

    * ``PageSize.LETTER`` (8.5" × 11.0")
    * ``PageSize.LEGAL`` (8.5" × 14.0")
    * ``PageSize.TABLOID`` (11.0" × 17.0")
    * ``PageSize.EXECUTIVE`` (7.25" × 10.5")
    * ``PageSize.A3`` (297 mm × 420 mm)
    * ``PageSize.A4`` (210 mm × 297 mm)
    * ``PageSize.A5`` (148 mm × 210 mm)

    Use :attr:`landscape` or :attr:`portrait` (or :meth:`for_orientation`) to
    derive oriented dimensions without manually swapping width and height.
    """

    LETTER: ClassVar[PageSize]
    LEGAL: ClassVar[PageSize]
    TABLOID: ClassVar[PageSize]
    EXECUTIVE: ClassVar[PageSize]
    A3: ClassVar[PageSize]
    A4: ClassVar[PageSize]
    A5: ClassVar[PageSize]

    width: Emu
    height: Emu

    def __post_init__(self) -> None:
        w = Emu(int(self.width))
        h = Emu(int(self.height))
        if int(w) <= 0:
            raise ValueError(f"PageSize.width must be > 0, got {int(w)}")
        if int(h) <= 0:
            raise ValueError(f"PageSize.height must be > 0, got {int(h)}")
        object.__setattr__(self, "width", w)
        object.__setattr__(self, "height", h)

    @classmethod
    def from_name(cls, name: str) -> PageSize:
        """Look up a standard paper preset by name (case-insensitive).

        Recognized names: ``letter``, ``legal``, ``tabloid``, ``executive``,
        ``a3``, ``a4``, ``a5`` (plus common aliases like ``us letter``).
        """
        key = name.strip().lower().replace("_", " ").replace("-", " ")
        aliases = {
            "us letter": "letter",
            "us legal": "legal",
            "ledger": "tabloid",
        }
        key = aliases.get(key, key)
        if key not in PAGE_SIZES:
            valid = ", ".join(sorted(PAGE_SIZES))
            raise ValueError(f"unknown page size {name!r}; expected one of: {valid}")
        return PAGE_SIZES[key]

    @property
    def is_landscape(self) -> bool:
        """True when ``width > height``."""
        return int(self.width) > int(self.height)

    @property
    def is_portrait(self) -> bool:
        """True when ``height >= width``."""
        return int(self.height) >= int(self.width)

    @property
    def orientation(self) -> WD_ORIENTATION:
        """Corresponding :class:`WD_ORIENTATION` member."""
        return WD_ORIENTATION.LANDSCAPE if self.is_landscape else WD_ORIENTATION.PORTRAIT

    @property
    def portrait(self) -> PageSize:
        """Return this paper size oriented with ``width <= height``."""
        if self.is_portrait:
            return self
        return PageSize(self.height, self.width)

    @property
    def landscape(self) -> PageSize:
        """Return this paper size oriented with ``width >= height``."""
        if self.is_landscape:
            return self
        return PageSize(self.height, self.width)

    def for_orientation(self, orientation: WD_ORIENTATION) -> PageSize:
        """Return this paper size oriented to match *orientation*."""
        if orientation == WD_ORIENTATION.LANDSCAPE:
            return self.landscape
        if orientation == WD_ORIENTATION.PORTRAIT:
            return self.portrait
        raise ValueError(f"unsupported orientation: {orientation!r}")


PageSize.LETTER = PageSize(Emu(Inches(8.5)), Emu(Inches(11.0)))
PageSize.LEGAL = PageSize(Emu(Inches(8.5)), Emu(Inches(14.0)))
PageSize.TABLOID = PageSize(Emu(Inches(11.0)), Emu(Inches(17.0)))
PageSize.EXECUTIVE = PageSize(Emu(Inches(7.25)), Emu(Inches(10.5)))
PageSize.A3 = PageSize(Emu(Mm(297)), Emu(Mm(420)))
PageSize.A4 = PageSize(Emu(Mm(210)), Emu(Mm(297)))
PageSize.A5 = PageSize(Emu(Mm(148)), Emu(Mm(210)))

PAGE_SIZES: dict[str, PageSize] = {
    "letter": PageSize.LETTER,
    "legal": PageSize.LEGAL,
    "tabloid": PageSize.TABLOID,
    "executive": PageSize.EXECUTIVE,
    "a3": PageSize.A3,
    "a4": PageSize.A4,
    "a5": PageSize.A5,
}


@dataclass(frozen=True)
class ContentBox:
    """Immutable usable text-column geometry for a Word document section.

    Represents the printable area inside page margins and gutter:

    * ``left`` — distance from the left page edge to the text column
      (``left_margin + gutter``).
    * ``top`` — distance from the top page edge to the text column
      (``top_margin``).
    * ``width`` — usable text-column width
      (``page_width - left_margin - right_margin - gutter``).
    * ``height`` — usable text-column height
      (``page_height - top_margin - bottom_margin``).
    * ``page_width``, ``page_height`` — full page dimensions.
    * ``orientation`` — section orientation (:class:`WD_ORIENTATION`).

    All length fields are :class:`~power_docx.shared.Emu` instances so they can
    be passed directly to any ``power_docx`` API and inspected via ``.inches``,
    ``.cm``, ``.mm``, ``.pt``, or ``.twips``.
    """

    left: Emu
    top: Emu
    width: Emu
    height: Emu
    page_width: Emu
    page_height: Emu
    orientation: WD_ORIENTATION = WD_ORIENTATION.PORTRAIT

    def __post_init__(self) -> None:
        for attr in ("left", "top", "width", "height", "page_width", "page_height"):
            object.__setattr__(self, attr, Emu(int(getattr(self, attr))))
        if int(self.width) < 0:
            raise ValueError(f"ContentBox.width must be >= 0, got {int(self.width)}")
        if int(self.height) < 0:
            raise ValueError(f"ContentBox.height must be >= 0, got {int(self.height)}")
        if int(self.page_width) <= 0:
            raise ValueError(f"ContentBox.page_width must be > 0, got {int(self.page_width)}")
        if int(self.page_height) <= 0:
            raise ValueError(f"ContentBox.page_height must be > 0, got {int(self.page_height)}")

    # -------------------------------------------------------------- constructors

    @classmethod
    def from_section(cls, section: Section) -> ContentBox:
        """Compute the :class:`ContentBox` for *section* without mutating XML.

        Falls back to Word's standard Letter dimensions (8.5" × 11.0"), 1.0"
        margins, and 0 gutter whenever an attribute is omitted in ``<w:sectPr>``.
        """
        page_w = section.page_width if section.page_width is not None else DEFAULT_PAGE_WIDTH
        page_h = section.page_height if section.page_height is not None else DEFAULT_PAGE_HEIGHT
        left_m = section.left_margin if section.left_margin is not None else DEFAULT_MARGIN
        right_m = section.right_margin if section.right_margin is not None else DEFAULT_MARGIN
        top_m = section.top_margin if section.top_margin is not None else DEFAULT_MARGIN
        bottom_m = section.bottom_margin if section.bottom_margin is not None else DEFAULT_MARGIN
        gutter = section.gutter if section.gutter is not None else Emu(0)

        usable_w = max(0, int(page_w) - int(left_m) - int(right_m) - int(gutter))
        usable_h = max(0, int(page_h) - int(top_m) - int(bottom_m))
        return cls(
            left=Emu(int(left_m) + int(gutter)),
            top=Emu(int(top_m)),
            width=Emu(usable_w),
            height=Emu(usable_h),
            page_width=Emu(int(page_w)),
            page_height=Emu(int(page_h)),
            orientation=section.orientation,
        )

    @classmethod
    def from_page(
        cls,
        page_width: int | Length,
        page_height: int | Length,
        *,
        margins: int | Length | None = None,
        top: int | Length | None = None,
        bottom: int | Length | None = None,
        left: int | Length | None = None,
        right: int | Length | None = None,
        gutter: int | Length = 0,
        orientation: WD_ORIENTATION | None = None,
    ) -> ContentBox:
        """Compute a :class:`ContentBox` from explicit page dimensions and margins."""
        default_m = margins if margins is not None else DEFAULT_MARGIN
        top_m = top if top is not None else default_m
        bottom_m = bottom if bottom is not None else default_m
        left_m = left if left is not None else default_m
        right_m = right if right is not None else default_m
        resolved_orientation = (
            orientation
            if orientation is not None
            else (
                WD_ORIENTATION.LANDSCAPE
                if int(page_width) > int(page_height)
                else WD_ORIENTATION.PORTRAIT
            )
        )
        usable_w = max(0, int(page_width) - int(left_m) - int(right_m) - int(gutter))
        usable_h = max(0, int(page_height) - int(top_m) - int(bottom_m))
        return cls(
            left=Emu(int(left_m) + int(gutter)),
            top=Emu(int(top_m)),
            width=Emu(usable_w),
            height=Emu(usable_h),
            page_width=Emu(int(page_width)),
            page_height=Emu(int(page_height)),
            orientation=resolved_orientation,
        )

    # -------------------------------------------------------------- properties

    @property
    def right(self) -> Emu:
        """X coordinate of the right edge of the text column (``left + width``)."""
        return Emu(int(self.left) + int(self.width))

    @property
    def bottom(self) -> Emu:
        """Y coordinate of the bottom edge of the text column (``top + height``)."""
        return Emu(int(self.top) + int(self.height))

    @property
    def is_landscape(self) -> bool:
        """True when the section orientation is landscape (or ``page_width > page_height``)."""
        return self.orientation == WD_ORIENTATION.LANDSCAPE or int(self.page_width) > int(
            self.page_height
        )

    @property
    def is_portrait(self) -> bool:
        """True when the section is portrait."""
        return not self.is_landscape

    @property
    def aspect_ratio(self) -> float:
        """Ratio ``width / height`` of the usable text column (``0.0`` if height is 0)."""
        if int(self.height) == 0:
            return 0.0
        return int(self.width) / int(self.height)

    # -------------------------------------------------------------- helpers

    def fraction(self, ratio: float) -> Emu:
        """Return *ratio* of the usable text-column width as an :class:`Emu`."""
        if ratio < 0:
            raise ValueError(f"ratio must be >= 0, got {ratio}")
        return Emu(round(int(self.width) * ratio))

    def column_widths(
        self,
        spec: int | Sequence[float],
        *,
        gap: int | Length = 0,
        align_twips: bool = False,
    ) -> list[Emu]:
        """Partition :attr:`width` into column widths that sum exactly to the available width.

        *spec* may be a positive ``int`` (equal columns) or a sequence of positive
        weights (for example ``[1, 2, 1]``).  Pass ``align_twips=True`` when
        sizing Word tables so every column is an integer number of twips and
        round-trips through ``<w:gridCol>``/``<w:tcW>`` with zero drift.
        """
        return distribute_widths(self.width, spec, gap=gap, align_twips=align_twips)

    def inset(
        self,
        *,
        all: int | Length | None = None,
        x: int | Length | None = None,
        y: int | Length | None = None,
        left: int | Length | None = None,
        top: int | Length | None = None,
        right: int | Length | None = None,
        bottom: int | Length | None = None,
    ) -> ContentBox:
        """Return a new :class:`ContentBox` shrunk inward by the given padding."""
        l_in = _resolve_side(left, x, all, 0)
        r_in = _resolve_side(right, x, all, 0)
        t_in = _resolve_side(top, y, all, 0)
        b_in = _resolve_side(bottom, y, all, 0)
        new_w = max(0, int(self.width) - l_in - r_in)
        new_h = max(0, int(self.height) - t_in - b_in)
        return ContentBox(
            left=Emu(int(self.left) + l_in),
            top=Emu(int(self.top) + t_in),
            width=Emu(new_w),
            height=Emu(new_h),
            page_width=self.page_width,
            page_height=self.page_height,
            orientation=self.orientation,
        )

    def fits_width(self, width: int | Length, *, tol: int | Length = 0) -> bool:
        """True when *width* fits inside :attr:`width` (within optional *tol*)."""
        return int(width) <= int(self.width) + int(tol)

    def fits_height(self, height: int | Length, *, tol: int | Length = 0) -> bool:
        """True when *height* fits inside :attr:`height` (within optional *tol*)."""
        return int(height) <= int(self.height) + int(tol)

    def fits(
        self,
        width: int | Length,
        height: int | Length,
        *,
        tol: int | Length = 0,
    ) -> bool:
        """True when both *width* and *height* fit inside this content box."""
        return self.fits_width(width, tol=tol) and self.fits_height(height, tol=tol)

    def clamp_size(
        self,
        width: int | Length,
        height: int | Length,
        *,
        preserve_aspect: bool = True,
        clamp_height: bool = False,
    ) -> tuple[Emu, Emu]:
        """Clamp ``(width, height)`` so it fits inside this box without upscaling.

        By default only width is bounded (Word flows vertically across pages).
        Pass ``clamp_height=True`` to also bound height to :attr:`height`.
        """
        w, h = int(width), int(height)
        if w <= 0 or h <= 0:
            raise ValueError(f"width and height must be > 0, got ({w}, {h})")
        max_w = int(self.width)
        max_h = int(self.height) if clamp_height else None
        return clamp_dimensions(
            w,
            h,
            max_width=max_w,
            max_height=max_h,
            preserve_aspect=preserve_aspect,
        )


def content_box(section: Section) -> ContentBox:
    """Return the :class:`ContentBox` of *section* without mutating XML."""
    return ContentBox.from_section(section)


def clamp_dimensions(
    width: int | Length,
    height: int | Length,
    *,
    max_width: int | Length | None = None,
    max_height: int | Length | None = None,
    preserve_aspect: bool = True,
) -> tuple[Emu, Emu]:
    """Scale ``(width, height)`` down to stay within *max_width* / *max_height*.

    Never upscales dimensions that already fit.  Raises :class:`ValueError` if
    *width*, *height*, *max_width*, or *max_height* is non-positive.
    """
    w, h = int(width), int(height)
    if w <= 0 or h <= 0:
        raise ValueError(f"width and height must be > 0, got ({w}, {h})")
    if max_width is not None and int(max_width) <= 0:
        raise ValueError(f"max_width must be > 0, got {int(max_width)}")
    if max_height is not None and int(max_height) <= 0:
        raise ValueError(f"max_height must be > 0, got {int(max_height)}")

    if not preserve_aspect:
        new_w = min(w, int(max_width)) if max_width is not None else w
        new_h = min(h, int(max_height)) if max_height is not None else h
        return Emu(new_w), Emu(new_h)

    scale = 1.0
    if max_width is not None and w > int(max_width):
        scale = min(scale, int(max_width) / w)
    if max_height is not None and h > int(max_height):
        scale = min(scale, int(max_height) / h)

    if scale >= 1.0:
        return Emu(w), Emu(h)

    scaled_w = max(1, round(w * scale))
    scaled_h = max(1, round(h * scale))
    if max_width is not None:
        scaled_w = min(scaled_w, int(max_width))
    if max_height is not None:
        scaled_h = min(scaled_h, int(max_height))
    return Emu(scaled_w), Emu(scaled_h)


def distribute_widths(
    total_width: int | Length,
    spec: int | Sequence[float],
    *,
    gap: int | Length = 0,
    align_twips: bool = False,
) -> list[Emu]:
    """Split *total_width* into integer widths according to *spec*.

    *spec* is either a positive integer column count (equal widths) or a
    non-empty sequence of positive weights (e.g. ``[1, 2, 1]``).  Rounding
    remainders are assigned via largest-remainder apportionment so there is no
    cumulative drift.

    When *align_twips* is ``True``, apportionment is performed in integer twips
    (1 twip = 635 EMU) so every returned width round-trips cleanly through
    WordprocessingML ``<w:gridCol>`` and ``<w:tcW>`` attributes without
    exceeding *total_width*.
    """
    if isinstance(spec, bool):
        raise ValueError("spec must be a positive int or sequence of positive weights, not bool")
    if isinstance(spec, int):
        if spec < 1:
            raise ValueError(f"column count must be >= 1, got {spec}")
        weights: list[float] = [1.0] * spec
    else:
        weights = [float(w) for w in spec]
        if not weights:
            raise ValueError("weights sequence must not be empty")
        if any(w <= 0 for w in weights):
            raise ValueError(f"all column weights must be > 0, got {weights!r}")

    total_emu = int(total_width)
    gap_emu = int(gap)
    if total_emu <= 0:
        raise ValueError(f"total_width must be > 0, got {total_emu}")
    if gap_emu < 0:
        raise ValueError(f"gap must be >= 0, got {gap_emu}")

    available_emu = total_emu - gap_emu * (len(weights) - 1)
    if available_emu <= 0:
        raise ValueError(
            f"total_width ({total_emu} EMU) is too small for {len(weights)} columns "
            f"with gap={gap_emu} EMU"
        )

    if align_twips:
        total_units = available_emu // Length._EMUS_PER_TWIP  # pyright: ignore[reportPrivateUsage]
        if total_units < len(weights):
            raise ValueError(
                f"available width ({available_emu} EMU) is too small for {len(weights)} "
                "twip-aligned columns"
            )
        units = _apportion_int(total_units, weights)
        return [Emu(Twips(u)) for u in units]

    units = _apportion_int(available_emu, weights)
    return [Emu(u) for u in units]


def set_section_orientation(section: Section, orientation: WD_ORIENTATION) -> Section:
    """Set *section* to *orientation*, swapping page width/height if needed.

    Idempotent: calling ``set_section_orientation(sec, WD_ORIENT.LANDSCAPE)`` on
    a section that is already landscape keeps its landscape dimensions intact.
    Returns *section*.
    """
    if orientation not in (WD_ORIENTATION.PORTRAIT, WD_ORIENTATION.LANDSCAPE):
        raise ValueError(f"unsupported orientation: {orientation!r}")

    cur_w = section.page_width if section.page_width is not None else DEFAULT_PAGE_WIDTH
    cur_h = section.page_height if section.page_height is not None else DEFAULT_PAGE_HEIGHT
    short_side = Emu(min(int(cur_w), int(cur_h)))
    long_side = Emu(max(int(cur_w), int(cur_h)))

    if orientation == WD_ORIENTATION.LANDSCAPE:
        section.page_width = long_side
        section.page_height = short_side
    else:
        section.page_width = short_side
        section.page_height = long_side

    section.orientation = orientation
    return section


def set_page_size(
    section: Section,
    size: PageSize | str,
    *,
    orientation: WD_ORIENTATION | None = None,
) -> Section:
    """Apply paper *size* (a :class:`PageSize` or preset name) to *section*.

    If *orientation* is given, *size* is oriented to match it; otherwise the
    section's current orientation is preserved when *size* is given by name, or
    *size*'s own orientation is used when a :class:`PageSize` is passed directly.
    Returns *section*.
    """
    if isinstance(size, str):
        resolved = PageSize.from_name(size)
        target_orientation = orientation if orientation is not None else section.orientation
        resolved = resolved.for_orientation(target_orientation)
    else:
        resolved = size.for_orientation(orientation) if orientation is not None else size

    section.page_width = resolved.width
    section.page_height = resolved.height
    section.orientation = resolved.orientation
    return section


def set_margins(
    section: Section,
    *,
    all: int | Length | None = None,
    x: int | Length | None = None,
    y: int | Length | None = None,
    top: int | Length | None = None,
    bottom: int | Length | None = None,
    left: int | Length | None = None,
    right: int | Length | None = None,
    gutter: int | Length | None = None,
) -> Section:
    """Configure margins and optional gutter on *section* in one call.

    Precedence follows CSS/box conventions: per-side kwargs (``top``, ``bottom``,
    ``left``, ``right``) override axis kwargs (``x``, ``y``), which override
    ``all``.  Sides that resolve to ``None`` are left unchanged.  Returns
    *section*.
    """
    resolved_top = _first_not_none(top, y, all)
    resolved_bottom = _first_not_none(bottom, y, all)
    resolved_left = _first_not_none(left, x, all)
    resolved_right = _first_not_none(right, x, all)

    if resolved_top is not None:
        section.top_margin = Emu(int(resolved_top))
    if resolved_bottom is not None:
        section.bottom_margin = Emu(int(resolved_bottom))
    if resolved_left is not None:
        section.left_margin = Emu(int(resolved_left))
    if resolved_right is not None:
        section.right_margin = Emu(int(resolved_right))
    if gutter is not None:
        section.gutter = Emu(int(gutter))
    return section


# ------------------------------------------------------------------ internals


def _first_not_none(*values: int | Length | None) -> int | Length | None:
    for v in values:
        if v is not None:
            return v
    return None


def _resolve_side(
    specific: int | Length | None,
    axis: int | Length | None,
    all_sides: int | Length | None,
    default: int,
) -> int:
    val = _first_not_none(specific, axis, all_sides)
    return int(val) if val is not None else default


def _apportion_int(total: int, weights: Sequence[float]) -> list[int]:
    """Apportion integer *total* across *weights* using largest-remainder method."""
    weight_sum = sum(weights)
    exact = [(total * w) / weight_sum for w in weights]
    floors = [int(x) for x in exact]
    remainder = total - sum(floors)
    if remainder > 0:
        order = sorted(
            range(len(weights)),
            key=lambda i: (exact[i] - floors[i], -i),
            reverse=True,
        )
        for idx in order[:remainder]:
            floors[idx] += 1
    return floors
