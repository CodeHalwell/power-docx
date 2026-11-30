"""Shared document styling, chart/diagram synthesis, and validation helpers for real_world/."""

from __future__ import annotations

import io
import sys
from collections.abc import Mapping, Sequence
from pathlib import Path

from PIL import Image, ImageDraw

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
from power_docx.design import DesignTokens  # noqa: E402
from power_docx.design.style import (  # noqa: E402
    set_cell_shading,
    set_paragraph_border,
    set_paragraph_shading,
    set_table_borders,
)
from power_docx.document import Document as DocumentObject  # noqa: E402
from power_docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT  # noqa: E402
from power_docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from power_docx.shared import Inches, Length, Pt, RGBColor  # noqa: E402
from power_docx.table import Table  # noqa: E402
from power_docx.validation import assert_schema_valid, document_bytes  # noqa: E402

STATUS_FILLS: dict[str, tuple[RGBColor, RGBColor]] = {
    "critical": (RGBColor(0xFE, 0xE2, 0xE2), RGBColor(0x99, 0x1B, 0x1B)),
    "high": (RGBColor(0xFF, 0xED, 0xD5), RGBColor(0x9A, 0x34, 0x12)),
    "medium": (RGBColor(0xFE, 0xF3, 0xC7), RGBColor(0x92, 0x40, 0x0E)),
    "low": (RGBColor(0xDC, 0xFC, 0xE7), RGBColor(0x16, 0x65, 0x34)),
    "pass": (RGBColor(0xDC, 0xFC, 0xE7), RGBColor(0x16, 0x65, 0x34)),
    "on track": (RGBColor(0xDC, 0xFC, 0xE7), RGBColor(0x16, 0x65, 0x34)),
    "exceeded": (RGBColor(0xDC, 0xFC, 0xE7), RGBColor(0x16, 0x65, 0x34)),
    "approved": (RGBColor(0xDC, 0xFC, 0xE7), RGBColor(0x16, 0x65, 0x34)),
    "at risk": (RGBColor(0xFE, 0xF3, 0xC7), RGBColor(0x92, 0x40, 0x0E)),
    "in progress": (RGBColor(0xE0, 0xF2, 0xFE), RGBColor(0x07, 0x59, 0x85)),
    "blocked": (RGBColor(0xFE, 0xE2, 0xE2), RGBColor(0x99, 0x1B, 0x1B)),
}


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


def add_callout_box(
    doc: DocumentObject,
    title: str,
    body: str,
    *,
    tokens: DesignTokens,
    accent_key: str = "primary",
) -> None:
    """Insert a shaded callout paragraph with a thick left accent bar."""
    accent = pick_rgb(tokens, accent_key, "primary", fallback=RGBColor(0x1B, 0x36, 0x5D))
    surface = pick_rgb(tokens, "surface", fallback=RGBColor(0xF1, 0xF5, 0xF9))
    text_rgb = pick_rgb(tokens, "text", "neutral", fallback=RGBColor(0x1E, 0x29, 0x3B))

    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.right_indent = Inches(0.12)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.keep_together = True
    p.paragraph_format.widow_control = True
    set_paragraph_shading(p, surface)
    set_paragraph_border(p, left=("single", 24, 8, accent))

    r_title = p.add_run(f"{title}: ")
    r_title.bold = True
    r_title.font.color.rgb = accent
    r_title.font.size = Pt(10)

    r_body = p.add_run(body)
    r_body.font.color.rgb = text_rgb
    r_body.font.size = Pt(10)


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
    tbl.rows[0].cant_split = True

    for idx, (label, value, delta) in enumerate(kpis):
        cell = tbl.rows[0].cells[idx]
        set_cell_shading(cell, surface)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

        p_val = cell.paragraphs[0]
        p_val.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_val.paragraph_format.space_before = Pt(6)
        p_val.paragraph_format.space_after = Pt(2)
        r_val = p_val.add_run(value)
        r_val.bold = True
        r_val.font.size = Pt(16)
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
        p_delta.paragraph_format.space_after = Pt(6)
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
    status_col: int | None = None,
    font_size_pt: float = 9.5,
) -> Table:
    """Build a polished, repeating-header, zebra-striped data table fitted to the column."""
    primary = pick_rgb(tokens, "primary", fallback=RGBColor(0x1B, 0x36, 0x5D))
    on_primary = pick_rgb(tokens, "on_primary", fallback=RGBColor(0xFF, 0xFF, 0xFF))
    surface = pick_rgb(tokens, "surface", fallback=RGBColor(0xF5, 0xF7, 0xFA))
    border = pick_rgb(tokens, "border", fallback=RGBColor(0xCB, 0xD5, 0xE1))
    text_rgb = pick_rgb(tokens, "text", "neutral", fallback=RGBColor(0x1E, 0x29, 0x3B))
    align_right = right_align_cols or set()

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

    # Header row
    hdr_row = tbl.rows[0]
    hdr_row.is_header = True
    hdr_row.cant_split = True
    for col_idx, heading in enumerate(headers):
        cell = hdr_row.cells[col_idx]
        set_cell_shading(cell, primary)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = (
            WD_ALIGN_PARAGRAPH.RIGHT if col_idx in align_right else WD_ALIGN_PARAGRAPH.LEFT
        )
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(heading)
        r.bold = True
        r.font.size = Pt(font_size_pt)
        r.font.color.rgb = on_primary

    # Data rows
    for row_idx, row_vals in enumerate(rows, start=1):
        row = tbl.rows[row_idx]
        row.cant_split = True
        is_zebra = row_idx % 2 == 0
        for col_idx, value in enumerate(row_vals):
            cell = row.cells[col_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = (
                WD_ALIGN_PARAGRAPH.RIGHT if col_idx in align_right else WD_ALIGN_PARAGRAPH.LEFT
            )
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(3)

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
                r.font.size = Pt(font_size_pt)
                r.font.color.rgb = text_rgb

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
    tbl.rows[0].cant_split = True

    for idx, (org_role, person_title) in enumerate(parties):
        cell = tbl.rows[0].cells[idx]
        p_org = cell.paragraphs[0]
        p_org.paragraph_format.space_before = Pt(8)
        p_org.paragraph_format.space_after = Pt(18)
        r_org = p_org.add_run(org_role)
        r_org.bold = True
        r_org.font.size = Pt(9.5)
        r_org.font.color.rgb = primary

        p_line = cell.add_paragraph()
        p_line.paragraph_format.space_after = Pt(2)
        r_line = p_line.add_run("_" * 34)
        r_line.font.color.rgb = border

        p_name = cell.add_paragraph()
        p_name.paragraph_format.space_after = Pt(2)
        r_name = p_name.add_run(person_title)
        r_name.font.size = Pt(9)
        r_name.font.color.rgb = muted

        p_date = cell.add_paragraph()
        p_date.paragraph_format.space_after = Pt(4)
        r_date = p_date.add_run("Date: _______________________")
        r_date.font.size = Pt(9)
        r_date.font.color.rgb = muted

    return tbl


# ---------------------------------------------------------------------------
# Deterministic Pillow chart & diagram generators (zero extra dependencies)
# ---------------------------------------------------------------------------


def make_bar_chart_png(
    values: Sequence[tuple[str, float]],
    *,
    tokens: DesignTokens,
    width: int = 1000,
    height: int = 380,
) -> bytes:
    """Synthesize a crisp high-DPI column chart PNG matching *tokens*."""
    primary = rgb_tuple(pick_rgb(tokens, "primary", fallback=RGBColor(0x1B, 0x36, 0x5D)))
    accent = rgb_tuple(pick_rgb(tokens, "accent", fallback=RGBColor(0x0B, 0x7A, 0x57)))
    surface = rgb_tuple(pick_rgb(tokens, "surface", fallback=RGBColor(0xF8, 0xFA, 0xFC)))
    border = rgb_tuple(pick_rgb(tokens, "border", fallback=RGBColor(0xCB, 0xD5, 0xE1)))

    img = Image.new("RGB", (width, height), surface)
    draw = ImageDraw.Draw(img)
    draw.rectangle([1, 1, width - 2, height - 2], outline=border, width=2)

    pad_l, pad_r, pad_t, pad_b = 70, 50, 40, 55
    plot_w = width - pad_l - pad_r
    plot_h = height - pad_t - pad_b
    max_v = max((v for _, v in values), default=1.0) or 1.0

    # Horizontal gridlines
    for frac in (0.25, 0.5, 0.75, 1.0):
        y = int(pad_t + plot_h * (1.0 - frac))
        draw.line([(pad_l, y), (width - pad_r, y)], fill=border, width=1)
    draw.line([(pad_l, pad_t + plot_h), (width - pad_r, pad_t + plot_h)], fill=primary, width=2)

    count = max(1, len(values))
    slot = plot_w // count
    bar_w = max(24, int(slot * 0.55))
    for idx, (_label, val) in enumerate(values):
        bh = int(plot_h * (val / max_v) * 0.92)
        x0 = pad_l + idx * slot + (slot - bar_w) // 2
        y0 = pad_t + plot_h - bh
        color = accent if idx == count - 1 else primary
        draw.rectangle([x0, y0, x0 + bar_w, pad_t + plot_h - 1], fill=color)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def make_dual_line_chart_png(
    series_a: Sequence[float],
    series_b: Sequence[float],
    *,
    tokens: DesignTokens,
    width: int = 1000,
    height: int = 360,
) -> bytes:
    """Synthesize a clean two-series trend chart PNG matching *tokens*."""
    primary = rgb_tuple(pick_rgb(tokens, "primary", fallback=RGBColor(0x5B, 0x1A, 0x2B)))
    accent = rgb_tuple(pick_rgb(tokens, "accent", fallback=RGBColor(0x1D, 0x4E, 0xD8)))
    surface = rgb_tuple(pick_rgb(tokens, "surface", fallback=RGBColor(0xFA, 0xF7, 0xF5)))
    border = rgb_tuple(pick_rgb(tokens, "border", fallback=RGBColor(0xD6, 0xD3, 0xD1)))

    img = Image.new("RGB", (width, height), surface)
    draw = ImageDraw.Draw(img)
    draw.rectangle([1, 1, width - 2, height - 2], outline=border, width=2)

    pad_l, pad_r, pad_t, pad_b = 70, 50, 38, 48
    plot_w = width - pad_l - pad_r
    plot_h = height - pad_t - pad_b
    all_vals = [*series_a, *series_b]
    lo, hi = min(all_vals, default=0.0), max(all_vals, default=1.0)
    span = (hi - lo) or 1.0

    for frac in (0.0, 0.33, 0.66, 1.0):
        y = int(pad_t + plot_h * (1.0 - frac))
        draw.line([(pad_l, y), (width - pad_r, y)], fill=border, width=1)

    def _pts(seq: Sequence[float]) -> list[tuple[int, int]]:
        n = max(1, len(seq) - 1)
        out: list[tuple[int, int]] = []
        for i, v in enumerate(seq):
            x = int(pad_l + (plot_w * i) / n)
            y = int(pad_t + plot_h - ((v - lo) / span) * (plot_h * 0.88) - plot_h * 0.06)
            out.append((x, y))
        return out

    for seq, color in ((series_a, primary), (series_b, accent)):
        pts = _pts(seq)
        if len(pts) >= 2:
            draw.line(pts, fill=color, width=5)
        for x, y in pts:
            draw.ellipse([x - 7, y - 7, x + 7, y + 7], fill=color, outline=(255, 255, 255))

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def make_architecture_diagram_png(
    boxes: Sequence[str],
    *,
    tokens: DesignTokens,
    width: int = 1040,
    height: int = 300,
) -> bytes:
    """Synthesize a horizontal block-architecture diagram PNG."""
    primary = rgb_tuple(pick_rgb(tokens, "primary", fallback=RGBColor(0x25, 0x63, 0xEB)))
    accent = rgb_tuple(pick_rgb(tokens, "accent", fallback=RGBColor(0x0F, 0x76, 0x6E)))
    surface = rgb_tuple(pick_rgb(tokens, "surface", fallback=RGBColor(0xF8, 0xFA, 0xFC)))
    border = rgb_tuple(pick_rgb(tokens, "border", fallback=RGBColor(0xCB, 0xD5, 0xE1)))

    img = Image.new("RGB", (width, height), surface)
    draw = ImageDraw.Draw(img)
    draw.rectangle([1, 1, width - 2, height - 2], outline=border, width=2)

    n = max(1, len(boxes))
    margin = 44
    gap = 36
    box_w = (width - 2 * margin - gap * (n - 1)) // n
    box_h = 128
    y0 = (height - box_h) // 2

    for idx, _label in enumerate(boxes):
        x0 = margin + idx * (box_w + gap)
        x1 = x0 + box_w
        fill = accent if idx == n - 1 else primary
        draw.rounded_rectangle([x0, y0, x1, y0 + box_h], radius=12, fill=fill)
        draw.rounded_rectangle([x0 + 10, y0 + 14, x1 - 10, y0 + 36], radius=4, fill=(255, 255, 255))
        draw.rectangle([x0 + 14, y0 + 54, x1 - 32, y0 + 68], fill=(226, 232, 240))
        draw.rectangle([x0 + 14, y0 + 80, x1 - 54, y0 + 94], fill=(203, 213, 225))
        if idx < n - 1:
            ay = y0 + box_h // 2
            draw.line([(x1 + 4, ay), (x1 + gap - 6, ay)], fill=primary, width=4)
            draw.polygon(
                [(x1 + gap - 4, ay), (x1 + gap - 14, ay - 7), (x1 + gap - 14, ay + 7)],
                fill=primary,
            )

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def make_risk_heatmap_png(
    matrix: Sequence[Sequence[int]],
    *,
    tokens: DesignTokens,
    width: int = 860,
    height: int = 340,
) -> bytes:
    """Synthesize a 4x4 likelihood-vs-impact security risk heatmap PNG."""
    surface = rgb_tuple(pick_rgb(tokens, "surface", fallback=RGBColor(0xF4, 0xF4, 0xF5)))
    border = rgb_tuple(pick_rgb(tokens, "border", fallback=RGBColor(0xD4, 0xD4, 0xD8)))
    palette_heat: Mapping[int, tuple[int, int, int]] = {
        0: (220, 252, 231),
        1: (254, 243, 199),
        2: (255, 237, 213),
        3: (254, 202, 202),
        4: (185, 28, 28),
    }

    img = Image.new("RGB", (width, height), surface)
    draw = ImageDraw.Draw(img)
    draw.rectangle([1, 1, width - 2, height - 2], outline=border, width=2)

    rows = max(1, len(matrix))
    cols = max(1, len(matrix[0])) if matrix else 1
    pad_x, pad_y = 64, 34
    cw = (width - 2 * pad_x) // cols
    ch = (height - 2 * pad_y) // rows

    for r_idx, row in enumerate(matrix):
        for c_idx, level in enumerate(row):
            x0 = pad_x + c_idx * cw + 4
            y0 = pad_y + r_idx * ch + 4
            fill = palette_heat.get(level, (226, 232, 240))
            draw.rounded_rectangle([x0, y0, x0 + cw - 8, y0 + ch - 8], radius=8, fill=fill)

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
