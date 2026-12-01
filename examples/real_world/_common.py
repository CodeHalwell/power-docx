"""Shared document styling, TrueType-labeled charts/diagrams, and validation helpers."""

from __future__ import annotations

import functools
import io
import math
import sys
from collections.abc import Mapping, Sequence
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

HERE = Path(__file__).parent
OUT = HERE / "_out"
REPO_ROOT = HERE.parents[1]


def ensure_repo_on_path() -> None:
    """Put the local checkout first on sys.path so scripts run directly without install."""
    for entry in (str(HERE), str(REPO_ROOT), str(REPO_ROOT / "src")):
        if entry not in sys.path:
            sys.path.insert(0, entry)


ensure_repo_on_path()

from power_docx import validate_document  # noqa: E402
from power_docx.design import DesignTokens, add_callout, add_divider  # noqa: E402
from power_docx.design.style import (  # noqa: E402
    set_cell_shading,
    set_paragraph_border,
    set_table_borders,
)
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from power_docx.section import Section  # noqa: E402
from power_docx.shared import Inches, Length, Pt, RGBColor  # noqa: E402
from power_docx.table import Table  # noqa: E402
from power_docx.validation import assert_schema_valid, document_bytes  # noqa: E402

__all__ = [
    "HERE",
    "OUT",
    "REPO_ROOT",
    "STATUS_FILLS",
    "add_callout_box",
    "add_divider",
    "add_footer_with_page_numbers",
    "add_kpi_strip",
    "add_signature_block",
    "add_styled_table",
    "ensure_repo_on_path",
    "finalize_and_validate",
    "make_architecture_diagram_png",
    "make_bar_chart_png",
    "make_dual_line_chart_png",
    "make_horizontal_bar_chart_png",
    "make_product_card_png",
    "make_risk_heatmap_png",
    "pick_rgb",
    "rgb_tuple",
    "save_standalone",
]

STATUS_FILLS: dict[str, tuple[RGBColor, RGBColor]] = {
    "critical": (RGBColor(0xFE, 0xE2, 0xE2), RGBColor(0x99, 0x1B, 0x1B)),
    "high": (RGBColor(0xFF, 0xED, 0xD5), RGBColor(0x9A, 0x34, 0x12)),
    "medium": (RGBColor(0xFE, 0xF3, 0xC7), RGBColor(0x92, 0x40, 0x0E)),
    "low": (RGBColor(0xDC, 0xFC, 0xE7), RGBColor(0x16, 0x65, 0x34)),
    "pass": (RGBColor(0xDC, 0xFC, 0xE7), RGBColor(0x16, 0x65, 0x34)),
    "on track": (RGBColor(0xDC, 0xFC, 0xE7), RGBColor(0x16, 0x65, 0x34)),
    "exceeded": (RGBColor(0xDC, 0xFC, 0xE7), RGBColor(0x16, 0x65, 0x34)),
    "approved": (RGBColor(0xDC, 0xFC, 0xE7), RGBColor(0x16, 0x65, 0x34)),
    "healthy": (RGBColor(0xDC, 0xFC, 0xE7), RGBColor(0x16, 0x65, 0x34)),
    "recommended": (RGBColor(0xDC, 0xFC, 0xE7), RGBColor(0x16, 0x65, 0x34)),
    "complete": (RGBColor(0xDC, 0xFC, 0xE7), RGBColor(0x16, 0x65, 0x34)),
    "at risk": (RGBColor(0xFE, 0xF3, 0xC7), RGBColor(0x92, 0x40, 0x0E)),
    "watch": (RGBColor(0xFE, 0xF3, 0xC7), RGBColor(0x92, 0x40, 0x0E)),
    "in progress": (RGBColor(0xE0, 0xF2, 0xFE), RGBColor(0x07, 0x59, 0x85)),
    "planned": (RGBColor(0xE0, 0xF2, 0xFE), RGBColor(0x07, 0x59, 0x85)),
    "blocked": (RGBColor(0xFE, 0xE2, 0xE2), RGBColor(0x99, 0x1B, 0x1B)),
    "rejected": (RGBColor(0xFE, 0xE2, 0xE2), RGBColor(0x99, 0x1B, 0x1B)),
    "over budget": (RGBColor(0xFE, 0xE2, 0xE2), RGBColor(0x99, 0x1B, 0x1B)),
    "favorable": (RGBColor(0xDC, 0xFC, 0xE7), RGBColor(0x16, 0x65, 0x34)),
    "unfavorable": (RGBColor(0xFE, 0xE2, 0xE2), RGBColor(0x99, 0x1B, 0x1B)),
}

_REGULAR_FONT_CANDIDATES: tuple[str, ...] = (
    "/usr/share/fonts/truetype/crosextra/Carlito-Regular.ttf",
    "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    "/usr/share/fonts/truetype/freefont/FreeSans.ttf",
    "/System/Library/Fonts/Helvetica.ttc",
    "C:/Windows/Fonts/calibri.ttf",
    "C:/Windows/Fonts/arial.ttf",
)

_BOLD_FONT_CANDIDATES: tuple[str, ...] = (
    "/usr/share/fonts/truetype/crosextra/Carlito-Bold.ttf",
    "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    "/usr/share/fonts/truetype/freefont/FreeSansBold.ttf",
    "/System/Library/Fonts/HelveticaNeue.ttc",
    "C:/Windows/Fonts/calibrib.ttf",
    "C:/Windows/Fonts/arialbd.ttf",
)


@functools.lru_cache(maxsize=64)
def _load_font(size: int, *, bold: bool = False) -> ImageFont.ImageFont | ImageFont.FreeTypeFont:
    """Return a crisp TrueType font for chart labels, with graceful fallback."""
    candidates = _BOLD_FONT_CANDIDATES if bold else _REGULAR_FONT_CANDIDATES
    for candidate in candidates:
        if Path(candidate).is_file():
            try:
                return ImageFont.truetype(candidate, size=size)
            except OSError:
                continue
    return ImageFont.load_default()


def _text_size(
    draw: ImageDraw.ImageDraw,
    text: str,
    font: ImageFont.ImageFont | ImageFont.FreeTypeFont,
) -> tuple[int, int]:
    bbox = draw.textbbox((0, 0), text, font=font)
    return int(bbox[2] - bbox[0]), int(bbox[3] - bbox[1])


def _nice_ceiling(value: float) -> float:
    """Round *value* up to a clean chart axis ceiling (1, 2, 2.5, 5, 10 multiples)."""
    if value <= 0:
        return 1.0
    exp = 10.0 ** math.floor(math.log10(value))
    norm = value / exp
    for step in (1.0, 1.2, 1.5, 2.0, 2.5, 3.0, 4.0, 5.0, 6.0, 8.0, 10.0):
        if norm <= step:
            return step * exp
    return 10.0 * exp


def _wrap_chart_text(
    draw: ImageDraw.ImageDraw,
    text: str,
    font: ImageFont.ImageFont | ImageFont.FreeTypeFont,
    max_width: int,
    max_lines: int = 2,
) -> list[str]:
    """Word-wrap *text* to fit *max_width* pixels within *max_lines* lines."""
    words = text.split()
    if not words:
        return []
    lines: list[str] = []
    cur = words[0]
    for w in words[1:]:
        trial = f"{cur} {w}"
        tw, _ = _text_size(draw, trial, font)
        if tw <= max_width:
            cur = trial
        else:
            lines.append(cur)
            cur = w
            if len(lines) >= max_lines - 1:
                break
    remaining_idx = sum(len(line.split()) for line in lines)
    tail = " ".join(words[remaining_idx:])
    if tail:
        # Ellipsize tail if it still overflows
        while len(tail) > 4 and _text_size(draw, tail, font)[0] > max_width:
            tail = tail[:-2].rstrip() + "…"
        lines.append(tail)
    return lines[:max_lines]


def pick_rgb(tokens: DesignTokens, *keys: str, fallback: RGBColor) -> RGBColor:
    """Return the first matching color in *tokens.palette*, or *fallback*."""
    for key in keys:
        rgb = tokens.palette.get(key)
        if rgb is not None:
            return rgb
    return fallback


def rgb_tuple(rgb: RGBColor) -> tuple[int, int, int]:
    """Convert a ``power_docx.shared.RGBColor`` into a Pillow ``(r, g, b)`` tuple."""
    return (int(rgb[0]), int(rgb[1]), int(rgb[2]))


def add_footer_with_page_numbers(
    section: Section,
    left_text: str,
    *,
    tokens: DesignTokens,
    even_page: bool = False,
    page_format: str = "Page {page} of {numpages}",
) -> None:
    """Write a muted running footer with left-aligned text and right-aligned page numbers."""
    muted = pick_rgb(tokens, "muted", fallback=RGBColor(0x47, 0x55, 0x69))
    slots = [section.footer]
    if even_page:
        slots.append(section.even_page_footer)
    for slot in slots:
        p = slot.paragraphs[0]
        p.clear()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.add_right_tab_stop(section.content_width)
        r_left = p.add_run(left_text)
        r_left.font.size = Pt(8.5)
        r_left.font.color.rgb = muted
        p.add_run("\t")
        p.add_page_number(format=page_format, font_size=Pt(8.5), color=muted)


def add_callout_box(
    doc: DocumentObject,
    title: str,
    body: str,
    *,
    tokens: DesignTokens,
    accent_key: str = "primary",
    tone: str | None = None,
) -> None:
    """Insert a shaded callout paragraph with a thick left accent bar."""
    if tone is not None:
        add_callout(doc, body, title=title, tone=tone, tokens=tokens)
        return
    accent = pick_rgb(tokens, accent_key, "primary", fallback=RGBColor(0x1B, 0x36, 0x5D))
    add_callout(doc, body, title=title, tokens=tokens, accent_color=accent)


def add_kpi_strip(
    doc: DocumentObject,
    kpis: Sequence[tuple[str, str, str]],
    *,
    tokens: DesignTokens,
    width: Length | None = None,
) -> Table:
    """Insert a horizontal strip of KPI metric cards fitted exactly to the content column.

    Each item in *kpis* is ``(label, value, delta_note)``.
    """
    primary = pick_rgb(tokens, "primary", fallback=RGBColor(0x1B, 0x36, 0x5D))
    accent = pick_rgb(tokens, "accent", "secondary", fallback=RGBColor(0x0B, 0x7A, 0x57))
    surface = pick_rgb(tokens, "surface", fallback=RGBColor(0xF4, 0xF7, 0xFA))
    border = pick_rgb(tokens, "border", fallback=RGBColor(0xCB, 0xD5, 0xE1))
    muted = pick_rgb(tokens, "muted", fallback=RGBColor(0x47, 0x55, 0x69))

    tbl_w = doc.content_width if width is None else width
    tbl = doc.add_table(
        rows=1,
        cols=len(kpis),
        width=tbl_w,
        col_ratios=[1.0] * len(kpis),
    )
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(
        tbl,
        color=border,
        outer_val="single",
        inner_h_val="none",
        inner_v_val="single",
        sz=4,
    )
    tbl.set_cell_margins(top=Pt(5), bottom=Pt(5), left=Pt(6), right=Pt(6))
    tbl.rows[0].cant_split = True

    for idx, (label, value, delta) in enumerate(kpis):
        cell = tbl.rows[0].cells[idx]
        set_cell_shading(cell, surface)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

        p_val = cell.paragraphs[0]
        p_val.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_val.paragraph_format.space_before = Pt(3)
        p_val.paragraph_format.space_after = Pt(2)
        r_val = p_val.add_run(value)
        r_val.bold = True
        r_val.font.size = Pt(15.5)
        r_val.font.color.rgb = primary

        p_lbl = cell.add_paragraph()
        p_lbl.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_lbl.paragraph_format.space_before = Pt(0)
        p_lbl.paragraph_format.space_after = Pt(2)
        r_lbl = p_lbl.add_run(label)
        r_lbl.bold = True
        r_lbl.font.size = Pt(8.5)
        r_lbl.font.color.rgb = muted

        p_delta = cell.add_paragraph()
        p_delta.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_delta.paragraph_format.space_before = Pt(0)
        p_delta.paragraph_format.space_after = Pt(2)
        r_delta = p_delta.add_run(delta)
        r_delta.font.size = Pt(8.5)
        r_delta.font.color.rgb = accent

    return tbl


def add_styled_table(
    doc: DocumentObject,
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    *,
    tokens: DesignTokens,
    col_ratios: Sequence[float] | None = None,
    col_widths: Sequence[Length] | None = None,
    width: Length | None = None,
    right_align_cols: set[int] | None = None,
    center_align_cols: set[int] | None = None,
    status_col: int | None = None,
    font_size_pt: float = 9.0,
    bold_last_row: bool = False,
    compact: bool = False,
) -> Table:
    """Build a polished, repeating-header, zebra-striped data table fitted to the column."""
    primary = pick_rgb(tokens, "primary", fallback=RGBColor(0x1B, 0x36, 0x5D))
    on_primary = pick_rgb(tokens, "on_primary", fallback=RGBColor(0xFF, 0xFF, 0xFF))
    surface = pick_rgb(tokens, "surface", fallback=RGBColor(0xF5, 0xF7, 0xFA))
    border = pick_rgb(tokens, "border", fallback=RGBColor(0xCB, 0xD5, 0xE1))
    text_rgb = pick_rgb(tokens, "text", "neutral", fallback=RGBColor(0x1E, 0x29, 0x3B))
    align_right = right_align_cols or set()
    align_center = center_align_cols or set()

    if col_widths is not None:
        tbl = doc.add_table(rows=1 + len(rows), cols=len(headers), col_widths=list(col_widths))
    else:
        tbl_w = doc.content_width if width is None else width
        ratios = list(col_ratios) if col_ratios is not None else [1.0] * len(headers)
        tbl = doc.add_table(rows=1 + len(rows), cols=len(headers), width=tbl_w, col_ratios=ratios)

    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(
        tbl,
        color=border,
        outer_val="none",
        inner_h_val="single",
        inner_v_val="none",
        top_val="single",
        bottom_val="single",
        sz=4,
    )
    pad_v = Pt(2.5) if compact else Pt(4)
    pad_h = Pt(4.5) if compact else Pt(6)
    tbl.set_cell_margins(top=pad_v, bottom=pad_v, left=pad_h, right=pad_h)

    def _align_for(col_idx: int) -> WD_ALIGN_PARAGRAPH:
        if col_idx in align_right:
            return WD_ALIGN_PARAGRAPH.RIGHT
        if col_idx in align_center:
            return WD_ALIGN_PARAGRAPH.CENTER
        return WD_ALIGN_PARAGRAPH.LEFT

    # Header row
    hdr_row = tbl.rows[0]
    hdr_row.is_header = True
    hdr_row.cant_split = True
    for col_idx, heading in enumerate(headers):
        cell = hdr_row.cells[col_idx]
        set_cell_shading(cell, primary)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = _align_for(col_idx)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        r = p.add_run(heading)
        r.bold = True
        r.font.size = Pt(font_size_pt)
        r.font.color.rgb = on_primary

    # Data rows
    total_rows = len(rows)
    for row_idx, row_vals in enumerate(rows, start=1):
        row = tbl.rows[row_idx]
        row.cant_split = True
        is_last = bold_last_row and row_idx == total_rows
        is_zebra = (row_idx % 2 == 0) or is_last
        for col_idx, value in enumerate(row_vals):
            cell = row.cells[col_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = _align_for(col_idx)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)

            badge = STATUS_FILLS.get(value.strip().lower()) if col_idx == status_col else None
            if badge is not None:
                set_cell_shading(cell, badge[0])
                r = p.add_run(value)
                r.bold = True
                r.font.size = Pt(font_size_pt)
                r.font.color.rgb = badge[1]
            else:
                if is_zebra:
                    set_cell_shading(cell, surface)
                r = p.add_run(value)
                r.bold = is_last
                r.font.size = Pt(font_size_pt)
                r.font.color.rgb = primary if is_last else text_rgb

    return tbl


def add_signature_block(
    doc: DocumentObject,
    parties: Sequence[tuple[str, str]],
    *,
    tokens: DesignTokens,
) -> Table:
    """Add a clean multi-column signature table with signature rules."""
    border = pick_rgb(tokens, "border", fallback=RGBColor(0x94, 0xA3, 0xB8))
    primary = pick_rgb(tokens, "primary", fallback=RGBColor(0x1B, 0x36, 0x5D))
    muted = pick_rgb(tokens, "muted", fallback=RGBColor(0x47, 0x55, 0x69))

    tbl = doc.add_table(
        rows=1,
        cols=len(parties),
        width=doc.content_width,
        col_ratios=[1.0] * len(parties),
    )
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl, color=border, outer_val="none", inner_h_val="none", inner_v_val="none")
    tbl.set_cell_margins(top=Pt(4), bottom=Pt(4), left=Pt(4), right=Pt(8))
    tbl.rows[0].cant_split = True

    for idx, (org_role, person_title) in enumerate(parties):
        cell = tbl.rows[0].cells[idx]
        p_org = cell.paragraphs[0]
        p_org.paragraph_format.space_before = Pt(6)
        p_org.paragraph_format.space_after = Pt(18)
        r_org = p_org.add_run(org_role)
        r_org.bold = True
        r_org.font.size = Pt(9.5)
        r_org.font.color.rgb = primary

        p_line = cell.add_paragraph()
        p_line.paragraph_format.space_before = Pt(0)
        p_line.paragraph_format.space_after = Pt(3)
        p_line.paragraph_format.right_indent = Inches(0.28)
        set_paragraph_border(p_line, bottom=("single", 6, 1, border))

        p_name = cell.add_paragraph()
        p_name.paragraph_format.space_after = Pt(2)
        r_name = p_name.add_run(person_title)
        r_name.font.size = Pt(9)
        r_name.font.color.rgb = muted

        p_date = cell.add_paragraph()
        p_date.paragraph_format.space_after = Pt(4)
        r_date = p_date.add_run("Date: ___________________")
        r_date.font.size = Pt(9)
        r_date.font.color.rgb = muted

    return tbl


# ---------------------------------------------------------------------------
# TrueType-labeled Pillow chart & diagram generators (zero extra dependencies)
# ---------------------------------------------------------------------------


def make_bar_chart_png(
    values: Sequence[tuple[str, float]],
    *,
    tokens: DesignTokens,
    title: str = "",
    y_unit: str = "",
    value_fmt: str = "{:.1f}",
    width: int = 1080,
    height: int = 440,
) -> bytes:
    """Synthesize a crisp high-DPI labeled column chart PNG matching *tokens*."""
    primary = rgb_tuple(pick_rgb(tokens, "primary", fallback=RGBColor(0x1B, 0x36, 0x5D)))
    accent = rgb_tuple(pick_rgb(tokens, "accent", fallback=RGBColor(0x0B, 0x7A, 0x57)))
    surface = rgb_tuple(pick_rgb(tokens, "surface", fallback=RGBColor(0xF8, 0xFA, 0xFC)))
    border = rgb_tuple(pick_rgb(tokens, "border", fallback=RGBColor(0xCB, 0xD5, 0xE1)))
    ink = rgb_tuple(pick_rgb(tokens, "text", "neutral", fallback=RGBColor(0x1E, 0x29, 0x3B)))
    muted = rgb_tuple(pick_rgb(tokens, "muted", fallback=RGBColor(0x47, 0x55, 0x69)))

    img = Image.new("RGB", (width, height), (255, 255, 255))
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle(
        [2, 2, width - 3, height - 3], radius=10, fill=surface, outline=border, width=2
    )

    f_title = _load_font(22, bold=True)
    f_axis = _load_font(15, bold=False)
    f_val = _load_font(15, bold=True)
    f_cat = _load_font(15, bold=True)

    pad_t = 68 if title else 42
    pad_l, pad_r, pad_b = 96, 40, 62
    if title:
        draw.text((30, 18), title, fill=primary, font=f_title)
        if y_unit:
            uw, _ = _text_size(draw, y_unit, f_axis)
            draw.text((width - pad_r - uw, 23), y_unit, fill=muted, font=f_axis)

    plot_w = width - pad_l - pad_r
    plot_h = height - pad_t - pad_b
    raw_max = max((v for _, v in values), default=1.0)
    ceil_v = _nice_ceiling(raw_max * 1.12)

    # Horizontal gridlines + Y-axis ticks
    for frac in (0.0, 0.25, 0.5, 0.75, 1.0):
        y = int(pad_t + plot_h * (1.0 - frac))
        line_color = primary if frac == 0.0 else border
        line_w = 2 if frac == 0.0 else 1
        draw.line([(pad_l, y), (width - pad_r, y)], fill=line_color, width=line_w)
        tick_v = ceil_v * frac
        tick_txt = f"{tick_v:,.0f}" if ceil_v >= 10 else f"{tick_v:.1f}"
        tw, th = _text_size(draw, tick_txt, f_axis)
        draw.text((pad_l - tw - 12, y - th // 2), tick_txt, fill=muted, font=f_axis)

    count = max(1, len(values))
    slot = plot_w / count
    bar_w = max(28, int(slot * 0.54))
    for idx, (label, val) in enumerate(values):
        bh = max(4, int(plot_h * (val / ceil_v)))
        cx = int(pad_l + (idx + 0.5) * slot)
        x0 = cx - bar_w // 2
        x1 = x0 + bar_w
        y0 = pad_t + plot_h - bh
        color = accent if idx == count - 1 else primary
        draw.rounded_rectangle([x0, y0, x1, pad_t + plot_h - 1], radius=6, fill=color)
        # Square off the bottom corners so bars sit flat on the baseline
        if bh > 8:
            draw.rectangle([x0, pad_t + plot_h - 7, x1, pad_t + plot_h - 1], fill=color)

        val_txt = value_fmt.format(val)
        vw, vh = _text_size(draw, val_txt, f_val)
        draw.text((cx - vw // 2, max(pad_t - 4, y0 - vh - 6)), val_txt, fill=color, font=f_val)

        lw, _ = _text_size(draw, label, f_cat)
        draw.text((cx - lw // 2, pad_t + plot_h + 12), label, fill=ink, font=f_cat)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def make_horizontal_bar_chart_png(
    values: Sequence[tuple[str, float]],
    *,
    tokens: DesignTokens,
    title: str = "",
    value_fmt: str = "{:.0f}%",
    max_val: float | None = None,
    width: int = 1040,
    height: int = 380,
) -> bytes:
    """Synthesize a crisp horizontal bar ranking chart PNG with TrueType labels."""
    primary = rgb_tuple(pick_rgb(tokens, "primary", fallback=RGBColor(0x1B, 0x36, 0x5D)))
    accent = rgb_tuple(pick_rgb(tokens, "accent", fallback=RGBColor(0x0B, 0x7A, 0x57)))
    surface = rgb_tuple(pick_rgb(tokens, "surface", fallback=RGBColor(0xF8, 0xFA, 0xFC)))
    border = rgb_tuple(pick_rgb(tokens, "border", fallback=RGBColor(0xCB, 0xD5, 0xE1)))
    ink = rgb_tuple(pick_rgb(tokens, "text", "neutral", fallback=RGBColor(0x1E, 0x29, 0x3B)))

    img = Image.new("RGB", (width, height), (255, 255, 255))
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle(
        [2, 2, width - 3, height - 3], radius=10, fill=surface, outline=border, width=2
    )

    f_title = _load_font(21, bold=True)
    f_lbl = _load_font(16, bold=True)
    f_val = _load_font(16, bold=True)

    pad_t = 64 if title else 28
    if title:
        draw.text((28, 18), title, fill=primary, font=f_title)

    pad_l, pad_r, pad_b = 260, 100, 26
    plot_w = width - pad_l - pad_r
    plot_h = height - pad_t - pad_b
    n = max(1, len(values))
    row_h = plot_h / n
    bar_h = max(18, min(36, int(row_h * 0.56)))
    ceil_v = (
        max_val if max_val is not None else _nice_ceiling(max((v for _, v in values), default=1.0))
    )

    for idx, (label, val) in enumerate(values):
        cy = int(pad_t + (idx + 0.5) * row_h)
        y0 = cy - bar_h // 2
        y1 = y0 + bar_h
        # Track background
        draw.rounded_rectangle([pad_l, y0, pad_l + plot_w, y1], radius=6, fill=(226, 232, 240))
        bw = max(8, int(plot_w * min(1.0, val / ceil_v)))
        color = accent if idx == 0 else primary
        draw.rounded_rectangle([pad_l, y0, pad_l + bw, y1], radius=6, fill=color)

        lw, lh = _text_size(draw, label, f_lbl)
        draw.text((pad_l - lw - 16, cy - lh // 2), label, fill=ink, font=f_lbl)

        vt = value_fmt.format(val)
        _, vh = _text_size(draw, vt, f_val)
        draw.text((pad_l + plot_w + 14, cy - vh // 2), vt, fill=color, font=f_val)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def make_dual_line_chart_png(
    series_a: Sequence[float],
    series_b: Sequence[float],
    *,
    tokens: DesignTokens,
    x_labels: Sequence[str] | None = None,
    label_a: str = "Series A",
    label_b: str = "Series B",
    title: str = "",
    y_unit: str = "",
    width: int = 1080,
    height: int = 430,
) -> bytes:
    """Synthesize a clean labeled two-series trend chart PNG with legend matching *tokens*."""
    primary = rgb_tuple(pick_rgb(tokens, "primary", fallback=RGBColor(0x5B, 0x1A, 0x2B)))
    accent = rgb_tuple(pick_rgb(tokens, "accent", fallback=RGBColor(0x1D, 0x4E, 0xD8)))
    surface = rgb_tuple(pick_rgb(tokens, "surface", fallback=RGBColor(0xFA, 0xF7, 0xF5)))
    border = rgb_tuple(pick_rgb(tokens, "border", fallback=RGBColor(0xD6, 0xD3, 0xD1)))
    ink = rgb_tuple(pick_rgb(tokens, "text", "neutral", fallback=RGBColor(0x1C, 0x19, 0x17)))
    muted = rgb_tuple(pick_rgb(tokens, "muted", fallback=RGBColor(0x57, 0x53, 0x4E)))

    img = Image.new("RGB", (width, height), (255, 255, 255))
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle(
        [2, 2, width - 3, height - 3], radius=10, fill=surface, outline=border, width=2
    )

    f_title = _load_font(21, bold=True)
    f_legend = _load_font(15, bold=True)
    f_axis = _load_font(14, bold=False)
    f_val = _load_font(13, bold=True)

    pad_l, pad_r, pad_t, pad_b = 96, 48, 86, 62
    if title:
        draw.text((28, 16), title, fill=primary, font=f_title)

    # Top-right legend
    lx = width - pad_r
    for lbl, col in ((label_b, accent), (label_a, primary)):
        tw, th = _text_size(draw, lbl, f_legend)
        lx -= tw
        draw.text((lx, 20), lbl, fill=ink, font=f_legend)
        lx -= 28
        draw.rounded_rectangle([lx, 24, lx + 20, 34], radius=3, fill=col)
        lx -= 22

    if y_unit:
        draw.text((28, 48), y_unit, fill=muted, font=f_axis)

    plot_w = width - pad_l - pad_r
    plot_h = height - pad_t - pad_b
    all_vals = [*series_a, *series_b]
    min_v = min(all_vals, default=0.0)
    max_v = max(all_vals, default=1.0)
    if min_v >= 0.0 and max_v > 0.0 and min_v > 0.55 * max_v:
        lo = math.floor(min_v * 0.85 / 5.0) * 5.0
        hi = math.ceil(max_v * 1.06 / 2.0) * 2.0
    else:
        lo = 0.0 if min_v >= 0.0 else min_v
        hi = _nice_ceiling(max_v * 1.08)
    span = (hi - lo) or 1.0

    for frac in (0.0, 0.25, 0.5, 0.75, 1.0):
        y = int(pad_t + plot_h * (1.0 - frac))
        draw.line(
            [(pad_l, y), (width - pad_r, y)],
            fill=primary if frac == 0.0 else border,
            width=2 if frac == 0.0 else 1,
        )
        tv = lo + span * frac
        t_txt = f"{tv:,.0f}" if span >= 20 else f"{tv:.1f}"
        tw, th = _text_size(draw, t_txt, f_axis)
        draw.text((pad_l - tw - 12, y - th // 2), t_txt, fill=muted, font=f_axis)

    count = max(len(series_a), len(series_b), 1)
    labels = list(x_labels) if x_labels is not None else [f"T{i + 1}" for i in range(count)]

    def _pts(seq: Sequence[float]) -> list[tuple[int, int]]:
        denom = max(1, len(seq) - 1)
        out: list[tuple[int, int]] = []
        for i, v in enumerate(seq):
            x = int(pad_l + (plot_w * i) / denom)
            y = int(pad_t + plot_h - ((v - lo) / span) * plot_h)
            out.append((x, y))
        return out

    # X-axis category labels
    denom = max(1, count - 1)
    for i, xl in enumerate(labels):
        x = int(pad_l + (plot_w * i) / denom)
        draw.line([(x, pad_t + plot_h), (x, pad_t + plot_h + 6)], fill=muted, width=1)
        lw, _ = _text_size(draw, xl, f_axis)
        draw.text((x - lw // 2, pad_t + plot_h + 12), xl, fill=ink, font=f_axis)

    placed_boxes: list[tuple[int, int, int, int]] = []
    for seq, color, dy_sign in ((series_a, primary, -1), (series_b, accent, 1)):
        pts = _pts(seq)
        if len(pts) >= 2:
            draw.line(pts, fill=color, width=5)
        for idx, (x, y) in enumerate(pts):
            draw.ellipse([x - 7, y - 7, x + 7, y + 7], fill=color, outline=(255, 255, 255), width=2)
            # Label start, peak, and end points without overlapping previously drawn labels
            if idx in (0, len(pts) - 1) or seq[idx] == max(seq):
                vt = f"{seq[idx]:,.0f}" if span >= 50 else f"{seq[idx]:.1f}"
                vw, vh = _text_size(draw, vt, f_val)
                lx_txt = max(pad_l, min(width - pad_r - vw, x - vw // 2))
                ly = y - vh - 12 if dy_sign < 0 else y + 11
                ly = max(pad_t - 2, min(pad_t + plot_h - vh - 2, ly))
                box = (lx_txt, ly, lx_txt + vw, ly + vh)
                if any(
                    not (box[2] < b[0] or box[0] > b[2] or box[3] < b[1] or box[1] > b[3])
                    for b in placed_boxes
                ):
                    ly = y + 12 if dy_sign < 0 else y - vh - 12
                    ly = max(pad_t - 2, min(pad_t + plot_h - vh - 2, ly))
                    box = (lx_txt, ly, lx_txt + vw, ly + vh)
                placed_boxes.append(box)
                draw.text((lx_txt, ly), vt, fill=color, font=f_val)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def make_architecture_diagram_png(
    boxes: Sequence[str | tuple[str, str]],
    *,
    tokens: DesignTokens,
    title: str = "",
    width: int = 1120,
    height: int = 310,
) -> bytes:
    """Synthesize a crisp labeled stage/architecture diagram PNG (zero blank wireframes)."""
    primary = rgb_tuple(pick_rgb(tokens, "primary", fallback=RGBColor(0x25, 0x63, 0xEB)))
    accent = rgb_tuple(pick_rgb(tokens, "accent", fallback=RGBColor(0x0F, 0x76, 0x6E)))
    surface = rgb_tuple(pick_rgb(tokens, "surface", fallback=RGBColor(0xF8, 0xFA, 0xFC)))
    border = rgb_tuple(pick_rgb(tokens, "border", fallback=RGBColor(0xCB, 0xD5, 0xE1)))

    img = Image.new("RGB", (width, height), (255, 255, 255))
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle(
        [2, 2, width - 3, height - 3], radius=10, fill=surface, outline=border, width=2
    )

    f_header = _load_font(20, bold=True)
    f_step = _load_font(13, bold=True)
    f_title = _load_font(17, bold=True)
    f_sub = _load_font(13, bold=False)

    top_offset = 54 if title else 24
    if title:
        draw.text((28, 16), title, fill=primary, font=f_header)

    n = max(1, len(boxes))
    margin = 34
    gap = 34
    box_w = (width - 2 * margin - gap * (n - 1)) // n
    box_h = height - top_offset - 34
    y0 = top_offset

    for idx, item in enumerate(boxes):
        if isinstance(item, tuple):
            stage_title, stage_sub = item
        elif "\n" in item:
            stage_title, stage_sub = item.split("\n", 1)
        else:
            stage_title, stage_sub = item, f"Stage {idx + 1}"

        x0 = margin + idx * (box_w + gap)
        x1 = x0 + box_w
        fill = accent if idx == n - 1 else primary
        draw.rounded_rectangle([x0, y0, x1, y0 + box_h], radius=12, fill=fill)

        # Step badge pill
        step_txt = f"STEP {idx + 1:02d}"
        sw, sh = _text_size(draw, step_txt, f_step)
        pill_x1 = x0 + 14 + sw + 14
        draw.rounded_rectangle(
            [x0 + 14, y0 + 14, pill_x1, y0 + 14 + sh + 8], radius=6, fill=(255, 255, 255)
        )
        draw.text((x0 + 21, y0 + 17), step_txt, fill=fill, font=f_step)

        # Stage title (1-2 lines bold white)
        t_lines = _wrap_chart_text(draw, stage_title, f_title, box_w - 28, max_lines=2)
        ty = y0 + 54
        for line in t_lines:
            draw.text((x0 + 14, ty), line, fill=(255, 255, 255), font=f_title)
            ty += 22

        # Subtle divider + readable light subtitle
        div_y = max(ty + 6, y0 + box_h - 62)
        draw.line([(x0 + 14, div_y), (x1 - 14, div_y)], fill=(255, 255, 255), width=1)
        s_lines = _wrap_chart_text(draw, stage_sub, f_sub, box_w - 28, max_lines=2)
        sy = div_y + 10
        for line in s_lines:
            draw.text((x0 + 14, sy), line, fill=(241, 245, 249), font=f_sub)
            sy += 18

        if idx < n - 1:
            ay = y0 + box_h // 2
            draw.line([(x1 + 4, ay), (x1 + gap - 8, ay)], fill=primary, width=4)
            draw.polygon(
                [(x1 + gap - 3, ay), (x1 + gap - 15, ay - 8), (x1 + gap - 15, ay + 8)],
                fill=primary,
            )

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def make_risk_heatmap_png(
    matrix: Sequence[Sequence[int]],
    *,
    tokens: DesignTokens,
    row_labels: Sequence[str] | None = None,
    col_labels: Sequence[str] | None = None,
    cell_labels: Sequence[Sequence[str]] | None = None,
    title: str = "Residual Risk Matrix (Likelihood vs. Impact)",
    width: int = 980,
    height: int = 410,
) -> bytes:
    """Synthesize a labeled 4x4 likelihood-vs-impact security risk heatmap PNG."""
    primary = rgb_tuple(pick_rgb(tokens, "primary", fallback=RGBColor(0x18, 0x18, 0x1B)))
    surface = rgb_tuple(pick_rgb(tokens, "surface", fallback=RGBColor(0xF4, 0xF4, 0xF5)))
    border = rgb_tuple(pick_rgb(tokens, "border", fallback=RGBColor(0xD4, 0xD4, 0xD8)))
    ink = rgb_tuple(pick_rgb(tokens, "text", "neutral", fallback=RGBColor(0x1E, 0x29, 0x3B)))
    muted = rgb_tuple(pick_rgb(tokens, "muted", fallback=RGBColor(0x52, 0x52, 0x5B)))

    palette_heat: Mapping[int, tuple[tuple[int, int, int], tuple[int, int, int]]] = {
        0: ((220, 252, 231), (22, 101, 52)),
        1: ((254, 243, 199), (146, 64, 14)),
        2: ((255, 237, 213), (154, 52, 18)),
        3: ((254, 202, 202), (153, 27, 27)),
        4: ((185, 28, 28), (255, 255, 255)),
    }
    level_names = {0: "Low", 1: "Guarded", 2: "Medium", 3: "High", 4: "Critical"}

    img = Image.new("RGB", (width, height), (255, 255, 255))
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle(
        [2, 2, width - 3, height - 3], radius=10, fill=surface, outline=border, width=2
    )

    f_title = _load_font(20, bold=True)
    f_axis = _load_font(14, bold=True)
    f_cell = _load_font(15, bold=True)
    f_leg = _load_font(13, bold=True)

    draw.text((28, 16), title, fill=primary, font=f_title)

    # Legend top-right
    lx = width - 26
    for lvl in (4, 3, 2, 0):
        name = level_names[lvl]
        bg, _ = palette_heat[lvl]
        tw, _ = _text_size(draw, name, f_leg)
        lx -= tw
        draw.text((lx, 20), name, fill=muted, font=f_leg)
        lx -= 20
        draw.rounded_rectangle([lx, 22, lx + 14, 36], radius=3, fill=bg, outline=border)
        lx -= 14

    rows = max(1, len(matrix))
    cols = max(1, len(matrix[0])) if matrix else 1
    r_lbls = (
        list(row_labels)
        if row_labels
        else ["Almost Certain", "Likely", "Possible", "Unlikely"][:rows]
    )
    c_lbls = list(col_labels) if col_labels else ["Minor", "Moderate", "Major", "Severe"][:cols]

    pad_l, pad_r, pad_t, pad_b = 158, 30, 62, 54
    cw = (width - pad_l - pad_r) // cols
    ch = (height - pad_t - pad_b) // rows

    for r_idx, row in enumerate(matrix):
        rl = r_lbls[r_idx] if r_idx < len(r_lbls) else f"Row {r_idx + 1}"
        rw, rh = _text_size(draw, rl, f_axis)
        draw.text((pad_l - rw - 14, pad_t + r_idx * ch + (ch - rh) // 2), rl, fill=ink, font=f_axis)
        for c_idx, level in enumerate(row):
            x0 = pad_l + c_idx * cw + 5
            y0 = pad_t + r_idx * ch + 5
            x1 = x0 + cw - 10
            y1 = y0 + ch - 10
            bg, fg = palette_heat.get(level, ((226, 232, 240), ink))
            draw.rounded_rectangle([x0, y0, x1, y1], radius=8, fill=bg)
            txt = (
                cell_labels[r_idx][c_idx]
                if cell_labels is not None
                and r_idx < len(cell_labels)
                and c_idx < len(cell_labels[r_idx])
                else level_names.get(level, str(level))
            )
            tw, th = _text_size(draw, txt, f_cell)
            draw.text(
                (x0 + (x1 - x0 - tw) // 2, y0 + (y1 - y0 - th) // 2), txt, fill=fg, font=f_cell
            )

    for c_idx, cl in enumerate(c_lbls):
        tw, _ = _text_size(draw, cl, f_axis)
        cx = pad_l + c_idx * cw + cw // 2
        draw.text((cx - tw // 2, pad_t + rows * ch + 14), cl, fill=ink, font=f_axis)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def make_product_card_png(
    sku: str,
    name: str,
    tagline: str,
    accent_rgb: RGBColor,
    *,
    width: int = 400,
    height: int = 240,
) -> bytes:
    """Synthesize a crisp high-DPI product tile PNG suitable for embedding inside table cells."""
    accent = rgb_tuple(accent_rgb)
    dark = (max(0, accent[0] - 35), max(0, accent[1] - 35), max(0, accent[2] - 35))
    img = Image.new("RGB", (width, height), (255, 255, 255))
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle([4, 4, width - 5, height - 5], radius=16, fill=accent)
    draw.rounded_rectangle([18, 18, width - 19, height - 19], radius=12, fill=dark)

    f_sku = _load_font(14, bold=True)
    f_name = _load_font(24, bold=True)
    f_tag = _load_font(15, bold=False)

    sw, sh = _text_size(draw, sku, f_sku)
    draw.rounded_rectangle([32, 32, 54 + sw, 42 + sh], radius=6, fill=(255, 255, 255))
    draw.text((43, 36), sku, fill=dark, font=f_sku)

    lines = _wrap_chart_text(draw, name, f_name, width - 68, max_lines=2)
    ny = 86
    for ln in lines:
        draw.text((34, ny), ln, fill=(255, 255, 255), font=f_name)
        ny += 30

    draw.line([(34, height - 66), (width - 34, height - 66)], fill=(203, 213, 225), width=2)
    draw.text((34, height - 54), tagline, fill=(226, 232, 240), font=f_tag)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def finalize_and_validate(doc: DocumentObject) -> DocumentObject:
    """Apply pagination defaults and assert 0 lint errors, 0 XSD issues, and 0 round-trip diffs."""
    doc.apply_pagination_defaults(keep_table_rows_together=True)
    raw = document_bytes(doc)
    assert_schema_valid(raw)
    report = validate_document(doc)
    if not report.is_valid:
        raise AssertionError(
            f"Showcase document failed validation: "
            f"schema={report.schema_violations}, "
            f"roundtrip={report.roundtrip_changed_parts}, "
            f"errors={report.errors}"
        )
    return doc


def save_standalone(doc: DocumentObject, script_file: str) -> Path:
    """Save a standalone showcase script's output to ``examples/real_world/_out/``."""
    OUT.mkdir(parents=True, exist_ok=True)
    dest = OUT / f"{Path(script_file).stem}.docx"
    doc.save(str(dest))
    return dest
