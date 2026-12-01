"""Token-to-style mapping for WordprocessingML documents.

Maps a :class:`~power_docx.design.tokens.DesignTokens` set onto named Word
styles (``Normal``, ``Body``, ``Body Text``, ``Title``, ``Subtitle``,
``Heading 1``–``Heading 3``, ``Caption``, ``Quote``, ``Code``, and
``Code Char``) and optionally synchronizes ``word/theme/theme1.xml`` colors
and major/minor typefaces.
"""

from __future__ import annotations

from typing import TYPE_CHECKING, Any, cast

from power_docx.design.tokens import DesignTokens, TypographyToken
from power_docx.enum.style import WD_STYLE_TYPE
from power_docx.oxml.ns import qn
from power_docx.oxml.parser import OxmlElement
from power_docx.shared import Inches, Length, Pt, RGBColor
from power_docx.styles.style import CharacterStyle, ParagraphStyle

if TYPE_CHECKING:
    from power_docx.document import Document as DocumentObject
    from power_docx.oxml.xmlchemy import BaseOxmlElement
    from power_docx.table import Table, _Cell  # pyright: ignore[reportPrivateUsage]
    from power_docx.text.paragraph import Paragraph

# Exact ECMA-376 CT_PPrBase + CT_PPr child sequence for schema-valid insertion.
_PPR_TAG_ORDER: tuple[str, ...] = (
    "pStyle",
    "keepNext",
    "keepLines",
    "pageBreakBefore",
    "framePr",
    "widowControl",
    "numPr",
    "suppressLineNumbers",
    "pBdr",
    "shd",
    "tabs",
    "suppressAutoHyphens",
    "kinsoku",
    "wordWrap",
    "overflowPunct",
    "topLinePunct",
    "autoSpaceDE",
    "autoSpaceDN",
    "bidi",
    "adjustRightInd",
    "snapToGrid",
    "spacing",
    "ind",
    "contextualSpacing",
    "mirrorIndents",
    "suppressOverlap",
    "jc",
    "textDirection",
    "textAlignment",
    "textboxTightWrap",
    "outlineLvl",
    "divId",
    "cnfStyle",
    "rPr",
    "sectPr",
    "pPrChange",
)

# Exact ECMA-376 CT_PBdr child sequence.
_PBDR_SIDES: tuple[str, ...] = ("top", "left", "bottom", "right", "between", "bar")

# Exact ECMA-376 CT_TcPrBase child sequence (for cell shading / borders).
_TCPR_TAG_ORDER: tuple[str, ...] = (
    "cnfStyle",
    "tcW",
    "gridSpan",
    "hMerge",
    "vMerge",
    "tcBorders",
    "shd",
    "noWrap",
    "tcMar",
    "textDirection",
    "tcFitText",
    "vAlign",
    "hideMark",
    "headers",
)

# Exact ECMA-376 CT_TblPrBase child sequence (for table borders).
_TBLPR_TAG_ORDER: tuple[str, ...] = (
    "tblStyle",
    "tblpPr",
    "tblOverlap",
    "bidiVisual",
    "tblStyleRowBandSize",
    "tblStyleColBandSize",
    "tblW",
    "jc",
    "tblCellSpacing",
    "tblInd",
    "tblBorders",
    "shd",
    "tblLayout",
    "tblCellMar",
    "tblLook",
    "tblCaption",
    "tblDescription",
)

_THEME_FONT_ATTRS: tuple[str, ...] = (
    "w:asciiTheme",
    "w:hAnsiTheme",
    "w:eastAsiaTheme",
    "w:cstheme",
)


def _insert_in_order(
    parent: Any, child: Any, local_name: str, order: tuple[str, ...]
) -> None:
    """Insert *child* into *parent* at its ECMA-376 schema sequence position."""
    target_idx = order.index(local_name)
    for existing in list(parent):
        tag = existing.tag.rsplit("}", 1)[-1]
        if tag in order and order.index(tag) > target_idx:
            existing.addprevious(child)
            return
    parent.append(child)


def _hex6(rgb: RGBColor) -> str:
    return f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"


def _set_pPr_border(
    pPr: Any,
    *,
    sides: dict[str, tuple[str, int, int, RGBColor]],
) -> None:
    """Replace ``<w:pBdr>`` on *pPr* with *sides* (side -> ``(val, sz_eighths, space_pt, rgb)``)."""
    existing = pPr.find(qn("w:pBdr"))
    if existing is not None:
        pPr.remove(existing)
    if not sides:
        return
    pBdr = OxmlElement("w:pBdr")
    for side in _PBDR_SIDES:
        spec = sides.get(side)
        if spec is None:
            continue
        val, sz, space, color = spec
        bdr = OxmlElement(f"w:{side}")
        bdr.set(qn("w:val"), val)
        bdr.set(qn("w:sz"), str(sz))
        bdr.set(qn("w:space"), str(space))
        bdr.set(qn("w:color"), _hex6(color))
        pBdr.append(bdr)
    _insert_in_order(pPr, pBdr, "pBdr", _PPR_TAG_ORDER)


def _set_pPr_shading(pPr: Any, fill: RGBColor) -> None:
    """Set ``<w:shd w:val="clear" w:color="auto" w:fill="..."/>`` on *pPr*."""
    existing = pPr.find(qn("w:shd"))
    if existing is not None:
        pPr.remove(existing)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), _hex6(fill))
    _insert_in_order(pPr, shd, "shd", _PPR_TAG_ORDER)


def set_paragraph_border(
    paragraph: Paragraph,
    *,
    top: tuple[str, int, int, RGBColor] | None = None,
    left: tuple[str, int, int, RGBColor] | None = None,
    bottom: tuple[str, int, int, RGBColor] | None = None,
    right: tuple[str, int, int, RGBColor] | None = None,
) -> None:
    """Set schema-valid ``<w:pBdr>`` borders on *paragraph*."""
    sides: dict[str, tuple[str, int, int, RGBColor]] = {}
    if top is not None:
        sides["top"] = top
    if left is not None:
        sides["left"] = left
    if bottom is not None:
        sides["bottom"] = bottom
    if right is not None:
        sides["right"] = right
    pPr = paragraph._p.get_or_add_pPr()  # pyright: ignore[reportPrivateUsage]
    _set_pPr_border(pPr, sides=sides)


def set_paragraph_shading(paragraph: Paragraph, fill: RGBColor) -> None:
    """Apply a solid background shading ``fill`` to *paragraph*."""
    pPr = paragraph._p.get_or_add_pPr()  # pyright: ignore[reportPrivateUsage]
    _set_pPr_shading(pPr, fill)


def set_cell_shading(cell: _Cell, fill: RGBColor) -> None:
    """Apply solid background shading ``fill`` to a table *cell*."""
    tcPr = cell._tc.get_or_add_tcPr()  # pyright: ignore[reportPrivateUsage]
    existing = tcPr.find(qn("w:shd"))
    if existing is not None:
        tcPr.remove(existing)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), _hex6(fill))
    _insert_in_order(tcPr, shd, "shd", _TCPR_TAG_ORDER)


def set_table_borders(
    table: Table,
    *,
    color: RGBColor,
    outer_val: str = "none",
    inner_h_val: str = "single",
    inner_v_val: str = "none",
    top_val: str | None = None,
    bottom_val: str | None = None,
    sz: int = 4,
) -> None:
    """Set clean, schema-valid ``<w:tblBorders>`` on *table*."""
    tblPr = table._tbl.tblPr  # pyright: ignore[reportPrivateUsage]
    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)
    borders = OxmlElement("w:tblBorders")
    hex_color = _hex6(color)
    spec = (
        ("top", top_val if top_val is not None else outer_val),
        ("left", outer_val),
        ("bottom", bottom_val if bottom_val is not None else outer_val),
        ("right", outer_val),
        ("insideH", inner_h_val),
        ("insideV", inner_v_val),
    )
    for side, val in spec:
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), val)
        if val != "none":
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), hex_color)
        borders.append(el)
    _insert_in_order(tblPr, borders, "tblBorders", _TBLPR_TAG_ORDER)


def _clear_theme_font_attrs(style_elm: BaseOxmlElement) -> None:
    """Strip ``w:*Theme`` attrs from ``<w:rFonts>`` so explicit font names win in Word."""
    rPr = style_elm.find(qn("w:rPr"))
    if rPr is None:
        return
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        return
    for attr in _THEME_FONT_ATTRS:
        clark = qn(attr)
        if clark in rFonts.attrib:
            del rFonts.attrib[clark]


def _sync_szCs(style_elm: BaseOxmlElement, size: Length) -> None:
    """Keep existing ``<w:szCs>`` synchronized with ``<w:sz>`` when size is changed."""
    rPr = style_elm.find(qn("w:rPr"))
    if rPr is None:
        return
    szCs = rPr.find(qn("w:szCs"))
    if szCs is not None:
        szCs.set(qn("w:val"), str(round(size.pt * 2)))


def _get_or_create_paragraph_style(
    doc: DocumentObject,
    name: str,
    *,
    create_missing: bool,
    base_name: str = "Normal",
) -> ParagraphStyle | None:
    if name in doc.styles:
        style = doc.styles[name]
        if isinstance(style, ParagraphStyle):
            return style
        return None
    if not create_missing:
        return None
    styles_obj: Any = doc.styles
    created = cast(ParagraphStyle, styles_obj.add_style(name, WD_STYLE_TYPE.PARAGRAPH))
    if base_name in doc.styles and base_name != name:
        base_style = doc.styles[base_name]
        if isinstance(base_style, ParagraphStyle):
            created.base_style = base_style
    created.hidden = False
    created.quick_style = True
    return created


def _get_or_create_character_style(
    doc: DocumentObject,
    name: str,
    *,
    create_missing: bool,
) -> CharacterStyle | None:
    if name in doc.styles:
        style = doc.styles[name]
        if isinstance(style, CharacterStyle) and not isinstance(style, ParagraphStyle):
            return style
        return None
    if not create_missing:
        return None
    styles_obj: Any = doc.styles
    created = cast(CharacterStyle, styles_obj.add_style(name, WD_STYLE_TYPE.CHARACTER))
    created.hidden = False
    created.quick_style = True
    return created


def _style_pPr(style: ParagraphStyle) -> Any:
    """Return ``<w:pPr>`` on *style*'s ``<w:style>`` element, creating it if absent."""
    elm: Any = style._style_elm  # pyright: ignore[reportPrivateUsage]
    return elm.get_or_add_pPr()


def _apply_font_fields(
    style: CharacterStyle,
    *,
    family: str | None = None,
    size: Length | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    color: RGBColor | None = None,
) -> None:
    font = style.font
    style_elm = style._style_elm  # pyright: ignore[reportPrivateUsage]
    if family is not None:
        font.name = family
        _clear_theme_font_attrs(style_elm)
    if size is not None:
        font.size = size
        _sync_szCs(style_elm, size)
    if bold is not None:
        font.bold = bold
    if italic is not None:
        font.italic = italic
    if color is not None:
        font.color.rgb = color


def _apply_paragraph_rhythm(
    style: ParagraphStyle,
    *,
    space_before: Length | None = None,
    space_after: Length | None = None,
    line_spacing: float | Length | None = None,
    keep_with_next: bool | None = None,
    keep_together: bool | None = None,
    left_indent: Length | None = None,
    right_indent: Length | None = None,
) -> None:
    pfmt = style.paragraph_format
    if space_before is not None:
        pfmt.space_before = space_before
    if space_after is not None:
        pfmt.space_after = space_after
    if line_spacing is not None:
        pfmt.line_spacing = line_spacing
    if keep_with_next is not None:
        pfmt.keep_with_next = keep_with_next
    if keep_together is not None:
        pfmt.keep_together = keep_together
    if left_indent is not None:
        pfmt.left_indent = left_indent
    if right_indent is not None:
        pfmt.right_indent = right_indent


def _pick_color(tokens: DesignTokens, *keys: str) -> RGBColor | None:
    for key in keys:
        rgb = tokens.palette.get(key)
        if rgb is not None:
            return rgb
    return None


def _pick_spacing(tokens: DesignTokens, key: str, fallback: Length) -> Length:
    val = tokens.spacings.get(key)
    return val if val is not None else fallback


def _resolve_typography(
    tokens: DesignTokens,
    *keys: str,
) -> TypographyToken | None:
    for key in keys:
        tok = tokens.typography.get(key)
        if tok is not None:
            return tok
    return None


def _sync_theme(doc: DocumentObject, tokens: DesignTokens) -> None:
    """Synchronize ``word/theme/theme1.xml`` colors and major/minor fonts from *tokens*."""
    theme = doc.get_or_add_theme()

    # Palette -> <a:clrScheme> slots
    theme_palette_map: tuple[tuple[str, tuple[str, ...]], ...] = (
        ("dk1", ("text", "neutral")),
        ("lt1", ("background", "lt1")),
        ("dk2", ("secondary", "neutral", "text")),
        ("lt2", ("surface", "lt2")),
        ("accent1", ("primary",)),
        ("accent2", ("secondary", "accent")),
        ("accent3", ("accent", "secondary")),
        ("accent4", ("positive", "success")),
        ("accent5", ("negative", "danger")),
        ("accent6", ("muted",)),
        ("hlink", ("primary", "accent")),
    )
    for slot, candidate_keys in theme_palette_map:
        rgb = _pick_color(tokens, *candidate_keys)
        if rgb is not None:
            theme.colors[slot] = rgb

    # Typography -> <a:fontScheme> major/minor
    heading_tok = _resolve_typography(tokens, "heading_1", "heading", "title")
    body_tok = _resolve_typography(tokens, "body")
    if heading_tok is not None and heading_tok.family:
        theme.fonts.major = heading_tok.family
    if body_tok is not None and body_tok.family:
        theme.fonts.minor = body_tok.family


def apply_tokens(
    doc: DocumentObject,
    tokens: DesignTokens,
    *,
    update_theme: bool = True,
    create_missing: bool = True,
) -> list[str]:
    """Map *tokens* onto *doc*'s named Word styles and (optionally) ``theme1.xml``.

    Creates or updates the core document style hierarchy:

    * ``Normal``, ``Body``, and ``Body Text`` (if present)
    * ``Title`` and ``Subtitle``
    * ``Heading 1``, ``Heading 2``, and ``Heading 3`` (with ``keep_with_next``
      and ``keep_together`` enabled so headings never orphan)
    * ``Caption`` (unhidden, muted italic)
    * ``Quote`` (indented with left accent border and optional surface shading)
    * ``Code`` (monospace paragraph style with subtle surface shading and border)
      and ``Code Char`` (inline monospace character style)

    Returns the ordered list of style names created or updated.
    """
    if not isinstance(tokens, DesignTokens):  # pyright: ignore[reportUnnecessaryIsInstance]
        raise TypeError(f"tokens must be a DesignTokens instance; got {type(tokens).__name__}")

    updated: list[str] = []

    if update_theme:
        _sync_theme(doc, tokens)

    # Resolve palette defaults once.
    primary = _pick_color(tokens, "primary")
    secondary = _pick_color(tokens, "secondary", "primary")
    accent = _pick_color(tokens, "accent", "primary")
    text_color = _pick_color(tokens, "text", "neutral")
    muted = _pick_color(tokens, "muted", "neutral", "text")
    surface = _pick_color(tokens, "surface", "lt2")
    code_bg = _pick_color(tokens, "code_bg", "surface", "lt2")
    border_color = _pick_color(tokens, "border", "lt2", "muted")

    # Resolve spacing rhythm defaults.
    sp_xs = _pick_spacing(tokens, "xs", Pt(4))
    sp_sm = _pick_spacing(tokens, "sm", Pt(6))
    sp_md = _pick_spacing(tokens, "md", Pt(12))

    # Resolve typography tokens.
    body_tok = _resolve_typography(tokens, "body")
    heading_fallback = _resolve_typography(tokens, "heading", "heading_1", "title", "body")
    title_tok = _resolve_typography(tokens, "title")
    subtitle_tok = _resolve_typography(tokens, "subtitle")
    h1_tok = _resolve_typography(tokens, "heading_1")
    h2_tok = _resolve_typography(tokens, "heading_2")
    h3_tok = _resolve_typography(tokens, "heading_3")
    caption_tok = _resolve_typography(tokens, "caption")
    quote_tok = _resolve_typography(tokens, "quote")
    code_tok = _resolve_typography(tokens, "code")

    body_family = body_tok.family if body_tok is not None else None
    heading_family = heading_fallback.family if heading_fallback is not None else body_family

    # 1. Normal, Body, Body Text
    body_size = body_tok.size if body_tok and body_tok.size is not None else Pt(11)
    body_color = body_tok.color if body_tok and body_tok.color is not None else text_color
    body_after = body_tok.space_after if body_tok and body_tok.space_after is not None else sp_sm
    body_ls = body_tok.line_spacing if body_tok and body_tok.line_spacing is not None else 1.15

    normal_style = _get_or_create_paragraph_style(doc, "Normal", create_missing=False)
    if normal_style is not None:
        _apply_font_fields(
            normal_style,
            family=body_family,
            size=body_size,
            bold=body_tok.bold if body_tok else None,
            italic=body_tok.italic if body_tok else None,
            color=body_color,
        )
        _apply_paragraph_rhythm(
            normal_style,
            space_before=body_tok.space_before if body_tok else None,
            space_after=body_after,
            line_spacing=body_ls,
        )
        updated.append("Normal")

    body_style = _get_or_create_paragraph_style(
        doc, "Body", create_missing=create_missing, base_name="Normal"
    )
    if body_style is not None:
        _apply_font_fields(
            body_style,
            family=body_family,
            size=body_size,
            bold=body_tok.bold if body_tok else None,
            italic=body_tok.italic if body_tok else None,
            color=body_color,
        )
        _apply_paragraph_rhythm(
            body_style,
            space_before=body_tok.space_before if body_tok else None,
            space_after=body_after,
            line_spacing=body_ls,
        )
        updated.append("Body")

    if "Body Text" in doc.styles:
        body_text_style = doc.styles["Body Text"]
        if isinstance(body_text_style, ParagraphStyle):
            _apply_font_fields(
                body_text_style,
                family=body_family,
                size=body_size,
                color=body_color,
            )
            _apply_paragraph_rhythm(
                body_text_style,
                space_after=body_after,
                line_spacing=body_ls,
            )
            updated.append("Body Text")

    # 2. Title & Subtitle
    title_style = _get_or_create_paragraph_style(
        doc, "Title", create_missing=create_missing, base_name="Normal"
    )
    if title_style is not None:
        title_color = (
            title_tok.color if title_tok and title_tok.color is not None else primary or text_color
        )
        _apply_font_fields(
            title_style,
            family=title_tok.family if title_tok else heading_family,
            size=title_tok.size if title_tok and title_tok.size is not None else Pt(24),
            bold=title_tok.bold if title_tok and title_tok.bold is not None else True,
            italic=title_tok.italic if title_tok else None,
            color=title_color,
        )
        _apply_paragraph_rhythm(
            title_style,
            space_before=title_tok.space_before if title_tok else Pt(0),
            space_after=title_tok.space_after if title_tok and title_tok.space_after else sp_sm,
            line_spacing=title_tok.line_spacing if title_tok else None,
            keep_with_next=True,
        )
        if primary is not None:
            _set_pPr_border(_style_pPr(title_style), sides={"bottom": ("single", 12, 6, primary)})
        updated.append("Title")

    subtitle_style = _get_or_create_paragraph_style(
        doc, "Subtitle", create_missing=create_missing, base_name="Normal"
    )
    if subtitle_style is not None:
        sub_color = (
            subtitle_tok.color
            if subtitle_tok and subtitle_tok.color is not None
            else muted or secondary or text_color
        )
        sub_italic = (
            subtitle_tok.italic if subtitle_tok and subtitle_tok.italic is not None else False
        )
        _apply_font_fields(
            subtitle_style,
            family=subtitle_tok.family if subtitle_tok else body_family,
            size=subtitle_tok.size if subtitle_tok and subtitle_tok.size is not None else Pt(13),
            bold=subtitle_tok.bold if subtitle_tok else False,
            italic=sub_italic,
            color=sub_color,
        )
        _apply_paragraph_rhythm(
            subtitle_style,
            space_before=subtitle_tok.space_before if subtitle_tok else Pt(0),
            space_after=(
                subtitle_tok.space_after if subtitle_tok and subtitle_tok.space_after else sp_md
            ),
            keep_with_next=True,
        )
        updated.append("Subtitle")

    # 3. Heading 1, Heading 2, Heading 3
    heading_specs: tuple[
        tuple[str, TypographyToken | None, Length, RGBColor | None, Length, Length], ...
    ] = (
        ("Heading 1", h1_tok, Pt(18), primary or text_color, Pt(16), sp_sm),
        ("Heading 2", h2_tok, Pt(14), secondary or primary or text_color, sp_md, sp_xs),
        ("Heading 3", h3_tok, Pt(12), text_color or primary, Pt(8), Pt(2)),
    )
    for (
        style_name,
        tok,
        default_size,
        default_color,
        default_before,
        default_after,
    ) in heading_specs:
        h_style = _get_or_create_paragraph_style(
            doc, style_name, create_missing=create_missing, base_name="Normal"
        )
        if h_style is None:
            continue
        h_style.hidden = False
        h_style.quick_style = True
        _apply_font_fields(
            h_style,
            family=tok.family if tok else heading_family,
            size=tok.size if tok and tok.size is not None else default_size,
            bold=tok.bold if tok and tok.bold is not None else True,
            italic=tok.italic if tok else False,
            color=tok.color if tok and tok.color is not None else default_color,
        )
        _apply_paragraph_rhythm(
            h_style,
            space_before=(
                tok.space_before if tok and tok.space_before is not None else default_before
            ),
            space_after=(
                tok.space_after if tok and tok.space_after is not None else default_after
            ),
            line_spacing=tok.line_spacing if tok else None,
            keep_with_next=True,
            keep_together=True,
        )
        updated.append(style_name)

    # 4. Caption
    caption_style = _get_or_create_paragraph_style(
        doc, "Caption", create_missing=create_missing, base_name="Normal"
    )
    if caption_style is not None:
        caption_style.hidden = False
        caption_style.quick_style = True
        _apply_font_fields(
            caption_style,
            family=caption_tok.family if caption_tok else body_family,
            size=caption_tok.size if caption_tok and caption_tok.size is not None else Pt(9),
            bold=caption_tok.bold if caption_tok and caption_tok.bold is not None else False,
            italic=caption_tok.italic if caption_tok and caption_tok.italic is not None else True,
            color=(
                caption_tok.color
                if caption_tok and caption_tok.color is not None
                else muted or text_color
            ),
        )
        _apply_paragraph_rhythm(
            caption_style,
            space_before=(
                caption_tok.space_before if caption_tok and caption_tok.space_before else sp_xs
            ),
            space_after=(
                caption_tok.space_after if caption_tok and caption_tok.space_after else Pt(8)
            ),
            line_spacing=caption_tok.line_spacing if caption_tok else 1.1,
        )
        updated.append("Caption")

    # 5. Quote
    quote_style = _get_or_create_paragraph_style(
        doc, "Quote", create_missing=create_missing, base_name="Normal"
    )
    if quote_style is not None:
        quote_style.hidden = False
        quote_style.quick_style = True
        _apply_font_fields(
            quote_style,
            family=quote_tok.family if quote_tok else body_family,
            size=quote_tok.size if quote_tok and quote_tok.size is not None else Pt(10.5),
            bold=quote_tok.bold if quote_tok else False,
            italic=quote_tok.italic if quote_tok and quote_tok.italic is not None else True,
            color=(
                quote_tok.color
                if quote_tok and quote_tok.color is not None
                else muted or text_color
            ),
        )
        _apply_paragraph_rhythm(
            quote_style,
            space_before=quote_tok.space_before if quote_tok and quote_tok.space_before else sp_sm,
            space_after=quote_tok.space_after if quote_tok and quote_tok.space_after else sp_sm,
            line_spacing=quote_tok.line_spacing if quote_tok else 1.15,
            left_indent=Inches(0.35),
            right_indent=Inches(0.25),
        )
        quote_pPr = _style_pPr(quote_style)
        quote_bar = accent or primary or muted
        if quote_bar is not None:
            _set_pPr_border(quote_pPr, sides={"left": ("single", 18, 10, quote_bar)})
        if surface is not None:
            _set_pPr_shading(quote_pPr, surface)
        updated.append("Quote")

    # 6. Code (paragraph style) & Code Char (inline character style)
    code_family = code_tok.family if code_tok is not None else "Consolas"
    code_size = code_tok.size if code_tok and code_tok.size is not None else Pt(9.5)
    code_color = code_tok.color if code_tok and code_tok.color is not None else text_color

    code_style = _get_or_create_paragraph_style(
        doc, "Code", create_missing=create_missing, base_name="Normal"
    )
    if code_style is not None:
        code_style.hidden = False
        code_style.quick_style = True
        _apply_font_fields(
            code_style,
            family=code_family,
            size=code_size,
            bold=code_tok.bold if code_tok else False,
            italic=code_tok.italic if code_tok else False,
            color=code_color,
        )
        _apply_paragraph_rhythm(
            code_style,
            space_before=code_tok.space_before if code_tok and code_tok.space_before else sp_xs,
            space_after=code_tok.space_after if code_tok and code_tok.space_after else sp_sm,
            line_spacing=code_tok.line_spacing if code_tok else 1.15,
            keep_together=True,
            left_indent=Inches(0.15),
            right_indent=Inches(0.15),
        )
        code_pPr = _style_pPr(code_style)
        if border_color is not None:
            _set_pPr_border(
                code_pPr,
                sides={
                    "top": ("single", 4, 4, border_color),
                    "left": ("single", 4, 6, border_color),
                    "bottom": ("single", 4, 4, border_color),
                    "right": ("single", 4, 6, border_color),
                },
            )
        if code_bg is not None:
            _set_pPr_shading(code_pPr, code_bg)
        updated.append("Code")

    code_char_style = _get_or_create_character_style(
        doc, "Code Char", create_missing=create_missing
    )
    if code_char_style is not None:
        _apply_font_fields(
            code_char_style,
            family=code_family,
            size=code_size,
            color=code_color,
        )
        updated.append("Code Char")

    return updated


_CALLOUT_TONES: dict[str, tuple[RGBColor, RGBColor]] = {
    "info": (RGBColor(0x1D, 0x4E, 0xD8), RGBColor(0xEF, 0xF6, 0xFF)),
    "success": (RGBColor(0x0B, 0x7A, 0x57), RGBColor(0xEC, 0xFD, 0xF5)),
    "warning": (RGBColor(0xB4, 0x53, 0x09), RGBColor(0xFF, 0xFB, 0xEB)),
    "danger": (RGBColor(0xB9, 0x1C, 0x1C), RGBColor(0xFE, 0xF2, 0xF2)),
}


def set_table_cell_margins(
    table: Table,
    *,
    top: int | Length | None = None,
    bottom: int | Length | None = None,
    left: int | Length | None = None,
    right: int | Length | None = None,
    all: int | Length | None = None,
) -> Table:
    """Set default cell padding on *table* via ``<w:tblCellMar>`` and return *table*."""
    return table.set_cell_margins(top=top, bottom=bottom, left=left, right=right, all=all)


def add_divider(
    doc: DocumentObject,
    *,
    color: RGBColor | None = None,
    tokens: DesignTokens | None = None,
    thickness_pt: float = 0.75,
    space_before: Length | None = None,
    space_after: Length | None = None,
) -> Paragraph:
    """Append a crisp horizontal rule paragraph styled with a bottom border."""
    rule_color = color
    if rule_color is None and tokens is not None:
        rule_color = _pick_color(tokens, "border", "lt2", "muted")
    if rule_color is None:
        rule_color = RGBColor(0xCB, 0xD2, 0xD9)

    sz = max(2, round(thickness_pt * 8))
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4) if space_before is None else space_before
    p.paragraph_format.space_after = Pt(8) if space_after is None else space_after
    set_paragraph_border(p, bottom=("single", sz, 4, rule_color))
    return p


def add_callout(
    doc: DocumentObject,
    text: str,
    *,
    title: str | None = None,
    tone: str | None = None,
    tokens: DesignTokens | None = None,
    accent_color: RGBColor | None = None,
    fill_color: RGBColor | None = None,
    font_size: Length | None = None,
) -> Paragraph:
    """Append a shaded callout paragraph with a thick left accent border.

    *tone* may be ``"info"``, ``"success"``, ``"warning"``, or ``"danger"``.
    When *tone* is omitted, derives colors from *tokens* (or neutral blue defaults).
    """
    if tone is not None:
        key = tone.strip().lower()
        if key not in _CALLOUT_TONES:
            raise ValueError(
                f"unknown callout tone {tone!r}; choose from {sorted(_CALLOUT_TONES)}"
            )
        tone_accent, tone_fill = _CALLOUT_TONES[key]
    else:
        tone_accent = (
            _pick_color(tokens, "primary", "accent") if tokens is not None else None
        ) or RGBColor(0x1B, 0x36, 0x5D)
        tone_fill = (
            _pick_color(tokens, "surface", "lt2") if tokens is not None else None
        ) or RGBColor(0xF1, 0xF5, 0xF9)

    resolved_accent = tone_accent if accent_color is None else accent_color
    resolved_fill = tone_fill if fill_color is None else fill_color
    text_rgb = (
        (_pick_color(tokens, "text", "neutral") if tokens is not None else None)
        or RGBColor(0x1E, 0x29, 0x3B)
    )
    resolved_size = Pt(10) if font_size is None else font_size

    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.16)
    p.paragraph_format.right_indent = Inches(0.12)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.keep_together = True
    p.paragraph_format.widow_control = True
    set_paragraph_shading(p, resolved_fill)
    set_paragraph_border(p, left=("single", 24, 8, resolved_accent))

    if title:
        r_title = p.add_run(f"{title}: ")
        r_title.bold = True
        r_title.font.color.rgb = resolved_accent
        r_title.font.size = resolved_size

    r_body = p.add_run(text)
    r_body.font.color.rgb = text_rgb
    r_body.font.size = resolved_size
    return p


def style_table(
    table: Table,
    *,
    tokens: DesignTokens | None = None,
    header_fill: RGBColor | None = None,
    header_text_color: RGBColor | None = None,
    stripe_fill: RGBColor | None = None,
    border_color: RGBColor | None = None,
    header_rows: int = 1,
    repeat_header: bool = True,
    cant_split: bool = True,
    cell_padding_v: Length = Pt(4),
    cell_padding_h: Length = Pt(6),
    compact_paragraphs: bool = True,
) -> Table:
    """Apply cohesive publication styling to *table* in one call and return *table*.

    Sets crisp horizontal rules, table-wide cell margins (``<w:tblCellMar>``),
    shaded bold header row(s), alternating zebra row striping, vertical
    centering, repeating header flags, and ``cant_split`` on every row.
    """
    from power_docx.enum.table import WD_ALIGN_VERTICAL

    resolved_header = (
        header_fill
        or (_pick_color(tokens, "primary") if tokens is not None else None)
        or RGBColor(0x1B, 0x36, 0x5D)
    )
    resolved_header_text = (
        header_text_color
        or (_pick_color(tokens, "on_primary") if tokens is not None else None)
        or RGBColor(0xFF, 0xFF, 0xFF)
    )
    resolved_stripe = (
        stripe_fill
        or (_pick_color(tokens, "surface", "lt2") if tokens is not None else None)
        or RGBColor(0xF5, 0xF7, 0xFA)
    )
    resolved_border = (
        border_color
        or (_pick_color(tokens, "border", "lt2") if tokens is not None else None)
        or RGBColor(0xCB, 0xD2, 0xD9)
    )

    set_table_borders(
        table,
        color=resolved_border,
        outer_val="none",
        top_val="single",
        bottom_val="single",
        inner_h_val="single",
        inner_v_val="none",
        sz=4,
    )
    table.set_cell_margins(
        top=cell_padding_v,
        bottom=cell_padding_v,
        left=cell_padding_h,
        right=cell_padding_h,
    )

    for row_idx, row in enumerate(table.rows):
        if cant_split:
            row.cant_split = True
        is_hdr = row_idx < header_rows
        if is_hdr and repeat_header:
            row.is_header = True
        is_zebra = (not is_hdr) and ((row_idx - header_rows) % 2 == 1)

        seen_tcs: set[Any] = set()
        for cell in row.cells:
            tc = cell._tc  # pyright: ignore[reportPrivateUsage]
            if tc in seen_tcs:
                continue
            seen_tcs.add(tc)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if compact_paragraphs:
                for p in cell.paragraphs:
                    p.paragraph_format.space_before = Pt(1)
                    p.paragraph_format.space_after = Pt(1)
            if is_hdr:
                set_cell_shading(cell, resolved_header)
                for p in cell.paragraphs:
                    for run in p.runs:
                        run.bold = True
                        run.font.color.rgb = resolved_header_text
            elif is_zebra:
                set_cell_shading(cell, resolved_stripe)

    return table

