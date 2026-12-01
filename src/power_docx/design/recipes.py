"""Document skeleton recipes (``report``, ``memo``, ``letter``, ``article``).

Each recipe builds a complete, page-aware, lint-clean
:class:`~power_docx.document.Document` styled with a
:class:`~power_docx.design.tokens.DesignTokens` set (or built-in preset name),
ready either to save immediately or for an agent to append additional sections,
tables, figures, and paragraphs.

Example::

    from power_docx.design import DesignTokens, report

    doc = report(
        title="Q4 Operations Review",
        subtitle="Regional Throughput & Reliability",
        author="Platform Engineering",
        date="2026-11-30",
        executive_summary="Throughput grew 24% YoY while p99 latency fell 18%.",
        key_metrics=[("Throughput", "+24%"), ("p99 Latency", "-18%"), ("Uptime", "99.98%")],
        sections=[
            ("Capacity Highlights", "All three regions stayed below 65% peak CPU."),
            ("Next Quarter Priorities", ["Automate regional failover", "Roll out v2.6"]),
        ],
        tokens=DesignTokens.from_preset("corporate_navy"),
    )
    assert doc.lint().is_clean
    doc.save("q4-review.docx")
"""

from __future__ import annotations

from collections.abc import Callable, Mapping, Sequence
from typing import TYPE_CHECKING, Any

from power_docx.api import Document as create_document
from power_docx.design.style import (
    apply_tokens,
    set_cell_shading,
    set_paragraph_border,
    set_table_borders,
)
from power_docx.design.tokens import DesignTokens
from power_docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from power_docx.enum.text import WD_ALIGN_PARAGRAPH
from power_docx.layout import PageSize
from power_docx.shared import Inches, Length, Pt, RGBColor

if TYPE_CHECKING:
    from power_docx.document import Document as DocumentObject

SectionSpec = tuple[str, str | Sequence[str]]


def _resolve_tokens(tokens: DesignTokens | str | None, default_preset: str) -> DesignTokens:
    if tokens is None:
        return DesignTokens.from_preset(default_preset)
    if isinstance(tokens, str):
        return DesignTokens.from_preset(tokens)
    if isinstance(tokens, DesignTokens):  # pyright: ignore[reportUnnecessaryIsInstance]
        return tokens
    raise TypeError(
        f"tokens must be a DesignTokens instance, preset name str, or None; "
        f"got {type(tokens).__name__}"
    )


def _resolve_page_size(page_size: str | PageSize) -> PageSize:
    if isinstance(page_size, PageSize):
        return page_size
    if isinstance(page_size, str):  # pyright: ignore[reportUnnecessaryIsInstance]
        return PageSize.from_name(page_size)
    raise TypeError(
        f"page_size must be a PageSize or preset name str; got {type(page_size).__name__}"
    )


def _prepare_document(
    doc: DocumentObject | None,
    tokens: DesignTokens,
    *,
    page_size: str | PageSize,
    margins: Length | tuple[Length, Length, Length, Length] = Inches(1.0),
) -> DocumentObject:
    document = create_document() if doc is None else doc
    section = document.sections[0]
    section.set_page_size(_resolve_page_size(page_size))
    if isinstance(margins, tuple):
        top, right, bottom, left = margins
        section.set_margins(top=top, right=right, bottom=bottom, left=left)
    else:
        section.set_margins(all=margins)
    apply_tokens(document, tokens)
    return document


def _as_paragraphs(body: str | Sequence[str]) -> list[str]:
    if isinstance(body, str):
        return [line for line in body.split("\n\n") if line.strip()] or [body]
    return [str(p) for p in body]


def _pick_rgb(tokens: DesignTokens, *keys: str, fallback: RGBColor) -> RGBColor:
    for key in keys:
        rgb = tokens.palette.get(key)
        if rgb is not None:
            return rgb
    return fallback


def _add_running_header_footer(
    doc: DocumentObject,
    tokens: DesignTokens,
    *,
    header_text: str | None = None,
    footer_text: str | None = None,
    different_first_page: bool = True,
) -> None:
    section = doc.sections[0]
    section.different_first_page_header_footer = different_first_page
    muted = _pick_rgb(tokens, "muted", "neutral", fallback=RGBColor(0x52, 0x60, 0x6D))
    border = _pick_rgb(tokens, "border", "lt2", fallback=RGBColor(0xCB, 0xD2, 0xD9))
    body_tok = tokens.typography.get("body")
    font_family = body_tok.family if body_tok is not None else "Calibri"

    if header_text:
        hp = section.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hp.paragraph_format.space_after = Pt(4)
        run = hp.add_run(header_text)
        run.font.name = font_family
        run.font.size = Pt(9)
        run.font.color.rgb = muted
        set_paragraph_border(hp, bottom=("single", 4, 4, border))

    if footer_text:
        fp = section.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fp.paragraph_format.space_before = Pt(4)
        run = fp.add_run(footer_text)
        run.font.name = font_family
        run.font.size = Pt(9)
        run.font.color.rgb = muted
        set_paragraph_border(fp, top=("single", 4, 4, border))


def _add_styled_sections(
    doc: DocumentObject,
    sections: Sequence[SectionSpec],
    *,
    heading_level: int = 1,
) -> None:
    for heading_text, body in sections:
        doc.add_heading(heading_text, level=heading_level, keep_with_next=True)
        paragraphs = _as_paragraphs(body)
        if not paragraphs:
            doc.add_paragraph("", style="Body")
        else:
            for para_text in paragraphs:
                doc.add_paragraph(para_text, style="Body")


def _add_metrics_table(
    doc: DocumentObject,
    metrics: Sequence[Sequence[str]],
    tokens: DesignTokens,
    *,
    headers: Sequence[str] = ("Metric", "Value"),
) -> None:
    """Add a column-fitted, header-shaded summary table for key metrics."""
    rows_list = [list(row) for row in metrics if row]
    if not rows_list:
        return
    ncols = max(len(headers), max(len(r) for r in rows_list))
    norm_headers = list(headers) + [""] * (ncols - len(headers))

    primary = _pick_rgb(tokens, "primary", fallback=RGBColor(0x0B, 0x25, 0x45))
    on_primary = _pick_rgb(tokens, "on_primary", fallback=RGBColor(0xFF, 0xFF, 0xFF))
    surface = _pick_rgb(tokens, "surface", "lt2", fallback=RGBColor(0xF2, 0xF5, 0xF8))
    border = _pick_rgb(tokens, "border", "lt2", fallback=RGBColor(0xCB, 0xD2, 0xD9))
    text_rgb = _pick_rgb(tokens, "text", "neutral", fallback=RGBColor(0x1C, 0x28, 0x33))
    body_tok = tokens.typography.get("body")
    font_family = body_tok.family if body_tok is not None else "Calibri"

    tbl = doc.add_table(rows=1 + len(rows_list), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(
        tbl,
        color=border,
        outer_val="none",
        top_val="single",
        bottom_val="single",
        inner_h_val="single",
        inner_v_val="none",
        sz=4,
    )

    # Header row
    hdr_row = tbl.rows[0]
    hdr_row.is_header = True
    hdr_row.cant_split = True
    for c_idx, label in enumerate(norm_headers):
        cell = hdr_row.cells[c_idx]
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, primary)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(str(label))
        run.bold = True
        run.font.name = font_family
        run.font.size = Pt(10)
        run.font.color.rgb = on_primary

    # Data rows with subtle zebra striping
    for r_idx, row_vals in enumerate(rows_list):
        row = tbl.rows[r_idx + 1]
        row.cant_split = True
        use_tint = r_idx % 2 == 1
        for c_idx in range(ncols):
            val = str(row_vals[c_idx]) if c_idx < len(row_vals) else ""
            cell = row.cells[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if use_tint:
                set_cell_shading(cell, surface)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(3)
            run = p.add_run(val)
            run.font.name = font_family
            run.font.size = Pt(10)
            run.font.color.rgb = text_rgb
            if c_idx == 0:
                run.bold = True

    # Fit cleanly to the active section's text column with comfortable cell padding.
    tbl.set_cell_margins(top=Pt(4), bottom=Pt(4), left=Pt(6), right=Pt(6))
    if ncols == 2:
        tbl.fit_to_width(doc.content_width, ratios=[0.55, 0.45])
    else:
        tbl.fit_to_width(doc.content_width)


# ---------------------------------------------------------------------------
# Public document recipes
# ---------------------------------------------------------------------------


def report(
    *,
    title: str = "Report Title",
    subtitle: str | None = None,
    author: str | None = None,
    date: str | None = None,
    organization: str | None = None,
    executive_summary: str | Sequence[str] | None = None,
    sections: Sequence[SectionSpec] | None = None,
    key_metrics: Sequence[Sequence[str]] | None = None,
    metrics_headers: Sequence[str] = ("Metric", "Value"),
    tokens: DesignTokens | str | None = None,
    page_size: str | PageSize = "letter",
    cover_page: bool = True,
    running_header: str | None = None,
    running_footer: str | None = None,
    doc: DocumentObject | None = None,
) -> DocumentObject:
    """Build a structured formal report skeleton styled with *tokens*.

    Includes a title/cover block, running header/footer (suppressed on the cover
    page), optional executive summary and column-fitted key-metrics table, and
    structured body sections (defaulting to Introduction, Findings & Analysis,
    and Recommendations when *sections* is omitted).
    """
    resolved = _resolve_tokens(tokens, default_preset="corporate_navy")
    document = _prepare_document(doc, resolved, page_size=page_size, margins=Inches(1.0))

    document.core_properties.title = title
    if author:
        document.core_properties.author = author
    if subtitle:
        document.core_properties.subject = subtitle

    header_label = running_header if running_header is not None else title
    footer_parts = [p for p in (running_footer, organization, author) if p]
    footer_label = running_footer if running_footer is not None else (
        "  |  ".join(footer_parts) if footer_parts else None
    )
    _add_running_header_footer(
        document,
        resolved,
        header_text=header_label,
        footer_text=footer_label,
        different_first_page=cover_page,
    )

    muted = _pick_rgb(resolved, "muted", "neutral", fallback=RGBColor(0x51, 0x60, 0x6E))

    # Cover / title block
    title_p = document.add_paragraph(title, style="Title")
    if cover_page:
        title_p.paragraph_format.space_before = Pt(72)
    if subtitle:
        document.add_paragraph(subtitle, style="Subtitle")

    meta_items = [item for item in (author, organization, date) if item]
    if meta_items:
        meta_p = document.add_paragraph(style="Body")
        meta_p.paragraph_format.space_before = Pt(8)
        meta_p.paragraph_format.space_after = Pt(18)
        run = meta_p.add_run("  |  ".join(meta_items))
        run.font.size = Pt(10)
        run.font.color.rgb = muted

    default_sections: list[SectionSpec] = [
        ("Introduction", "Outline the scope, objectives, and context of this report."),
        ("Findings & Analysis", "Present key evidence, metrics, and supporting observations."),
        ("Recommendations", "Summarize prioritized next steps, owners, and timelines."),
    ]
    resolved_sections = default_sections if sections is None else list(sections)

    has_body = bool(executive_summary or key_metrics or resolved_sections)
    if cover_page and has_body:
        document.add_page_break()

    if executive_summary is not None or key_metrics:
        document.add_heading("Executive Summary", level=1, keep_with_next=True)
        if executive_summary is not None:
            for para_text in _as_paragraphs(executive_summary):
                document.add_paragraph(para_text, style="Body")
        if key_metrics:
            _add_metrics_table(document, key_metrics, resolved, headers=metrics_headers)

    if resolved_sections:
        _add_styled_sections(document, resolved_sections, heading_level=1)

    return document


def memo(
    *,
    to: str | Sequence[str] = "Recipient",
    from_: str = "Author",
    date: str | None = None,
    subject: str = "Memorandum Subject",
    cc: str | Sequence[str] | None = None,
    summary: str | None = None,
    sections: Sequence[SectionSpec] | None = None,
    action_items: Sequence[str] | None = None,
    tokens: DesignTokens | str | None = None,
    page_size: str | PageSize = "letter",
    doc: DocumentObject | None = None,
) -> DocumentObject:
    """Build a crisp internal memorandum skeleton styled with *tokens*.

    Includes a ``MEMORANDUM`` header, a column-fitted To/From/Date/Subject/(CC)
    metadata block, an optional callout summary, structured sections, and an
    optional bulleted Action Items list.
    """
    resolved = _resolve_tokens(tokens, default_preset="modern_light")
    document = _prepare_document(doc, resolved, page_size=page_size, margins=Inches(0.85))

    document.core_properties.title = subject
    document.core_properties.author = from_

    primary = _pick_rgb(resolved, "primary", fallback=RGBColor(0x2B, 0x4A, 0xCB))
    text_rgb = _pick_rgb(resolved, "text", "neutral", fallback=RGBColor(0x1F, 0x29, 0x33))
    muted = _pick_rgb(resolved, "muted", "neutral", fallback=RGBColor(0x52, 0x60, 0x6D))
    border = _pick_rgb(resolved, "border", "lt2", fallback=RGBColor(0xCB, 0xD2, 0xD9))
    body_tok = resolved.typography.get("body")
    font_family = body_tok.family if body_tok is not None else "Calibri"

    banner = document.add_paragraph("MEMORANDUM", style="Title")
    banner.paragraph_format.space_after = Pt(10)

    to_text = ", ".join(to) if not isinstance(to, str) else to
    meta_rows: list[tuple[str, str]] = [
        ("TO:", to_text),
        ("FROM:", from_),
    ]
    if date:
        meta_rows.append(("DATE:", date))
    meta_rows.append(("SUBJECT:", subject))
    if cc:
        cc_text = ", ".join(cc) if not isinstance(cc, str) else cc
        meta_rows.append(("CC:", cc_text))

    tbl = document.add_table(rows=len(meta_rows), cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(
        tbl,
        color=border,
        outer_val="none",
        top_val="none",
        bottom_val="single",
        inner_h_val="none",
        inner_v_val="none",
        sz=8,
    )
    for idx, (label, val) in enumerate(meta_rows):
        row = tbl.rows[idx]
        row.cant_split = True
        lbl_cell, val_cell = row.cells[0], row.cells[1]
        lp = lbl_cell.paragraphs[0]
        lp.paragraph_format.space_before = Pt(2)
        lp.paragraph_format.space_after = Pt(3)
        lr = lp.add_run(label)
        lr.bold = True
        lr.font.name = font_family
        lr.font.size = Pt(10)
        lr.font.color.rgb = muted

        vp = val_cell.paragraphs[0]
        vp.paragraph_format.space_before = Pt(2)
        vp.paragraph_format.space_after = Pt(3)
        vr = vp.add_run(val)
        vr.font.name = font_family
        vr.font.size = Pt(10.5)
        vr.font.color.rgb = primary if label == "SUBJECT:" else text_rgb
        if label == "SUBJECT:":
            vr.bold = True

    tbl.set_cell_margins(top=Pt(2), bottom=Pt(2), left=Pt(0), right=Pt(4))
    tbl.fit_to_width(document.content_width, ratios=[0.13, 0.87])

    if summary:
        quote_p = document.add_paragraph(summary, style="Quote")
        quote_p.paragraph_format.space_before = Pt(10)
        quote_p.paragraph_format.space_after = Pt(8)

    default_sections: list[SectionSpec] = [
        ("Background", "Provide the context and decision trigger concisely."),
        ("Discussion", "Detail the analysis, trade-offs, and recommended path."),
    ]
    resolved_sections = default_sections if sections is None else list(sections)
    if resolved_sections:
        _add_styled_sections(document, resolved_sections, heading_level=2)

    if action_items:
        document.add_heading("Action Items", level=2, keep_with_next=True)
        for item in action_items:
            document.add_paragraph(str(item), style="List Bullet")

    return document


def letter(
    *,
    sender_name: str = "Sender Name",
    sender_address: str | Sequence[str] | None = None,
    date: str | None = None,
    recipient_name: str = "Recipient Name",
    recipient_address: str | Sequence[str] | None = None,
    subject: str | None = None,
    salutation: str | None = None,
    body: str | Sequence[str] | None = None,
    closing: str = "Sincerely,",
    signature_title: str | None = None,
    tokens: DesignTokens | str | None = None,
    page_size: str | PageSize = "letter",
    doc: DocumentObject | None = None,
) -> DocumentObject:
    """Build a formal business letter skeleton styled with *tokens*.

    Includes a letterhead sender block, date, recipient inside-address block
    (kept together with ``keep_with_next``), optional ``Re:`` subject line,
    salutation, body paragraphs, and a signature block.
    """
    resolved = _resolve_tokens(tokens, default_preset="editorial")
    document = _prepare_document(doc, resolved, page_size=page_size, margins=Inches(1.0))

    document.core_properties.author = sender_name
    document.core_properties.title = subject or f"Letter to {recipient_name}"

    primary = _pick_rgb(resolved, "primary", fallback=RGBColor(0x7C, 0x1D, 0x2F))
    muted = _pick_rgb(resolved, "muted", "neutral", fallback=RGBColor(0x55, 0x55, 0x55))
    border = _pick_rgb(resolved, "border", "lt2", fallback=RGBColor(0xD4, 0xCC, 0xC1))

    # Sender letterhead
    hdr_p = document.add_paragraph(style="Body")
    hdr_p.paragraph_format.space_before = Pt(0)
    hdr_p.paragraph_format.space_after = Pt(2)
    hdr_p.paragraph_format.keep_with_next = True
    name_run = hdr_p.add_run(sender_name)
    name_run.bold = True
    name_run.font.size = Pt(14)
    name_run.font.color.rgb = primary

    sender_lines = (
        [sender_address] if isinstance(sender_address, str) else list(sender_address or ())
    )
    if sender_lines:
        addr_p = document.add_paragraph(style="Body")
        addr_p.paragraph_format.space_before = Pt(0)
        addr_p.paragraph_format.space_after = Pt(12)
        for idx, line in enumerate(sender_lines):
            if idx:
                addr_p.add_run("\n")
            r = addr_p.add_run(line)
            r.font.size = Pt(9.5)
            r.font.color.rgb = muted
        set_paragraph_border(addr_p, bottom=("single", 6, 6, border))
    else:
        hdr_p.paragraph_format.space_after = Pt(12)
        set_paragraph_border(hdr_p, bottom=("single", 6, 6, border))

    # Date
    if date:
        date_p = document.add_paragraph(date, style="Body")
        date_p.paragraph_format.space_before = Pt(6)
        date_p.paragraph_format.space_after = Pt(12)
        date_p.paragraph_format.keep_with_next = True

    # Recipient inside address
    recip_lines = [recipient_name]
    if recipient_address:
        if isinstance(recipient_address, str):
            recip_lines.extend(line for line in recipient_address.splitlines() if line.strip())
        else:
            recip_lines.extend(str(line) for line in recipient_address)

    recip_p = document.add_paragraph(style="Body")
    recip_p.paragraph_format.space_after = Pt(12)
    recip_p.paragraph_format.keep_with_next = True
    recip_p.paragraph_format.keep_together = True
    for idx, line in enumerate(recip_lines):
        if idx:
            recip_p.add_run("\n")
        r = recip_p.add_run(line)
        if idx == 0:
            r.bold = True

    # Optional Re: subject line
    if subject:
        subj_p = document.add_paragraph(style="Body")
        subj_p.paragraph_format.space_after = Pt(10)
        subj_p.paragraph_format.keep_with_next = True
        sr = subj_p.add_run(f"Re: {subject}")
        sr.bold = True
        sr.font.color.rgb = primary

    # Salutation
    sal_text = salutation if salutation is not None else f"Dear {recipient_name},"
    sal_p = document.add_paragraph(sal_text, style="Body")
    sal_p.paragraph_format.space_after = Pt(8)
    sal_p.paragraph_format.keep_with_next = True

    # Body paragraphs
    body_paras = (
        ["Write the body of your correspondence here."]
        if body is None
        else _as_paragraphs(body)
    )
    for para_text in body_paras:
        document.add_paragraph(para_text, style="Body")

    # Closing & signature block
    close_p = document.add_paragraph(closing, style="Body")
    close_p.paragraph_format.space_before = Pt(12)
    close_p.paragraph_format.space_after = Pt(28)
    close_p.paragraph_format.keep_with_next = True

    sig_p = document.add_paragraph(style="Body")
    sig_p.paragraph_format.space_after = Pt(0)
    sig_p.paragraph_format.keep_together = True
    sig_run = sig_p.add_run(sender_name)
    sig_run.bold = True
    if signature_title:
        sig_p.add_run("\n")
        title_run = sig_p.add_run(signature_title)
        title_run.font.size = Pt(10)
        title_run.font.color.rgb = muted

    return document


def article(
    *,
    title: str = "Article Title",
    subtitle: str | None = None,
    authors: str | Sequence[str] | None = None,
    date: str | None = None,
    abstract: str | None = None,
    keywords: Sequence[str] | None = None,
    sections: Sequence[SectionSpec] | None = None,
    references: Sequence[str] | None = None,
    tokens: DesignTokens | str | None = None,
    page_size: str | PageSize = "letter",
    doc: DocumentObject | None = None,
) -> DocumentObject:
    """Build an editorial or technical article skeleton styled with *tokens*.

    Includes a title & subtitle header, author/date byline, optional abstract
    callout and keywords, structured sections, and an optional hanging-indent
    references section.
    """
    resolved = _resolve_tokens(tokens, default_preset="editorial")
    document = _prepare_document(doc, resolved, page_size=page_size, margins=Inches(1.0))

    document.core_properties.title = title
    author_line: str | None = None
    if authors:
        author_line = authors if isinstance(authors, str) else ", ".join(authors)
        document.core_properties.author = author_line
    if keywords:
        document.core_properties.keywords = ", ".join(keywords)

    _add_running_header_footer(
        document,
        resolved,
        header_text=title,
        footer_text=author_line,
        different_first_page=True,
    )

    muted = _pick_rgb(resolved, "muted", "neutral", fallback=RGBColor(0x55, 0x55, 0x55))

    # Title block
    document.add_paragraph(title, style="Title")
    if subtitle:
        document.add_paragraph(subtitle, style="Subtitle")

    byline_parts = [part for part in (author_line, date) if part]
    if byline_parts:
        by_p = document.add_paragraph(style="Body")
        by_p.paragraph_format.space_before = Pt(2)
        by_p.paragraph_format.space_after = Pt(12)
        by_r = by_p.add_run("  —  ".join(byline_parts))
        by_r.italic = True
        by_r.font.size = Pt(10)
        by_r.font.color.rgb = muted

    # Abstract + Keywords
    if abstract:
        document.add_heading("Abstract", level=2, keep_with_next=True)
        document.add_paragraph(abstract, style="Quote")
    if keywords:
        kw_p = document.add_paragraph(style="Body")
        kw_p.paragraph_format.space_after = Pt(12)
        lbl = kw_p.add_run("Keywords: ")
        lbl.bold = True
        lbl.font.size = Pt(9.5)
        lbl.font.color.rgb = muted
        val = kw_p.add_run(", ".join(keywords))
        val.italic = True
        val.font.size = Pt(9.5)
        val.font.color.rgb = muted

    default_sections: list[SectionSpec] = [
        ("Introduction", "Frame the research question or thesis and explain why it matters."),
        ("Analysis", "Develop the main argument, methodology, and supporting evidence."),
        ("Conclusion", "Synthesize key takeaways and open questions."),
    ]
    resolved_sections = default_sections if sections is None else list(sections)
    if resolved_sections:
        _add_styled_sections(document, resolved_sections, heading_level=1)

    if references:
        document.add_heading("References", level=1, keep_with_next=True)
        for ref in references:
            rp = document.add_paragraph(str(ref), style="Body")
            rp.paragraph_format.left_indent = Inches(0.35)
            rp.paragraph_format.first_line_indent = Inches(-0.35)
            rp.paragraph_format.space_after = Pt(4)

    return document


RECIPES: Mapping[str, Callable[..., DocumentObject]] = {
    "article": article,
    "letter": letter,
    "memo": memo,
    "report": report,
}


def available_recipes() -> tuple[str, ...]:
    """Return sorted names of built-in document recipes."""
    return tuple(sorted(RECIPES))


def build_recipe(name: str, /, **kwargs: Any) -> DocumentObject:
    """Dispatch a built-in recipe by *name* (``report``, ``memo``, ``letter``, ``article``)."""
    fn = RECIPES.get(name)
    if fn is None:
        raise ValueError(f"unknown recipe {name!r}; choose from {list(available_recipes())}")
    return fn(**kwargs)
