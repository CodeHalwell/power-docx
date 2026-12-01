"""Declarative JSON/YAML document composer for ``power-docx``.

Supports building complete Word documents from plain dicts, JSON files, or YAML
files: core properties, templates, styles, multi-section page setup, headers
and footers, headings, paragraphs with inline formatted runs, nested bulleted
and numbered lists, column-fitted tables with spans and repeating headers,
column-safe images with captions, deliberate page breaks, review comments,
variable interpolation, and optional post-build ``tidy`` / ``lint`` gates.

Untrusted specs
---------------

``safe=True`` is the default.  In safe mode:

* Every file path named by the spec (``template``, image ``path``) is resolved
  against ``base_dir`` (or ``Path.cwd()`` if omitted) and rejected after
  symlink resolution if it escapes that directory.
* :func:`from_yaml` rejects YAML aliases (``*name``) before loading to prevent
  exponential alias-expansion ("billion laughs") attacks.
"""

from __future__ import annotations

import datetime as dt
import difflib
import json
import logging
import math
import os
import re
from dataclasses import dataclass
from pathlib import Path
from typing import TYPE_CHECKING, Any, Iterable, Mapping, cast

from power_docx.api import Document
from power_docx.enum.section import WD_ORIENT, WD_SECTION
from power_docx.enum.style import WD_STYLE_TYPE
from power_docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from power_docx.enum.text import (
    WD_ALIGN_PARAGRAPH,
    WD_COLOR_INDEX,
    WD_LINE_SPACING,
    WD_UNDERLINE,
)
from power_docx.exceptions import LintError, SpecError
from power_docx.layout import PAGE_SIZES, PageSize
from power_docx.shared import Cm, Emu, Inches, Length, Mm, Pt, RGBColor, Twips
from power_docx.styles.style import CharacterStyle, ParagraphStyle

if TYPE_CHECKING:
    from power_docx.design.tokens import DesignTokens
    from power_docx.document import Document as DocumentObject
    from power_docx.section import Section
    from power_docx.text.paragraph import Paragraph
    from power_docx.text.run import Run

__all__ = [
    "SpecError",
    "from_json",
    "from_spec",
    "from_yaml",
]

logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Key schemas & enum lookup tables
# ---------------------------------------------------------------------------

_VALID_TOP_KEYS: frozenset[str] = frozenset(
    {
        "blocks",
        "comments",
        "design",
        "even_page_footer",
        "even_page_header",
        "first_page_footer",
        "first_page_header",
        "footer",
        "header",
        "interpolate",
        "lint",
        "page_setup",
        "pagination_defaults",
        "properties",
        "sections",
        "styles",
        "template",
        "tidy",
        "vars",
    }
)

_SINGLE_SECTION_ONLY_KEYS: frozenset[str] = frozenset(
    {
        "blocks",
        "even_page_footer",
        "even_page_header",
        "first_page_footer",
        "first_page_header",
        "footer",
        "header",
        "page_setup",
    }
)

_VALID_LINT_MODES: frozenset[str] = frozenset({"off", "warn", "raise"})

_VALID_PROP_STR_KEYS: frozenset[str] = frozenset(
    {
        "author",
        "category",
        "comments",
        "content_status",
        "identifier",
        "keywords",
        "language",
        "last_modified_by",
        "subject",
        "title",
        "version",
    }
)
_VALID_PROP_DT_KEYS: frozenset[str] = frozenset({"created", "last_printed", "modified"})
_VALID_PROP_KEYS: frozenset[str] = _VALID_PROP_STR_KEYS | _VALID_PROP_DT_KEYS | {"revision"}

_VALID_PAGE_SETUP_KEYS: frozenset[str] = frozenset(
    {
        "different_first_page_header_footer",
        "footer_distance",
        "header_distance",
        "margins",
        "orientation",
        "page_size",
    }
)

_VALID_MARGIN_KEYS: frozenset[str] = frozenset(
    {"all", "bottom", "gutter", "left", "right", "top", "x", "y"}
)

_VALID_CELL_PADDING_KEYS: frozenset[str] = frozenset(
    {"all", "bottom", "left", "right", "top", "x", "y"}
)

_VALID_SECTION_KEYS: frozenset[str] = (
    _VALID_PAGE_SETUP_KEYS
    | {
        "blocks",
        "even_page_footer",
        "even_page_header",
        "first_page_footer",
        "first_page_header",
        "footer",
        "header",
        "link_headers_and_footers",
        "page_setup",
        "start_type",
    }
)

_VALID_HDRFTR_KEYS: frozenset[str] = frozenset(
    {"alignment", "blocks", "linked", "page_numbers", "paragraphs", "runs", "text"}
)

_VALID_STYLE_KEYS: frozenset[str] = frozenset(
    {
        "alignment",
        "base_style",
        "bold",
        "color",
        "font",
        "italic",
        "keep_together",
        "keep_with_next",
        "line_spacing",
        "size",
        "space_after",
        "space_before",
        "type",
        "widow_control",
    }
)

_VALID_PAGINATION_DEFAULT_KEYS: frozenset[str] = frozenset(
    {"keep_headings_with_next", "keep_table_rows_together", "widow_control"}
)

_VALID_BLOCK_TYPES: frozenset[str] = frozenset(
    {"callout", "divider", "heading", "image", "list", "page_break", "paragraph", "table"}
)

_VALID_CALLOUT_KEYS: frozenset[str] = frozenset(
    {"accent_color", "fill_color", "font_size", "interpolate", "text", "title", "tone", "type"}
)

_VALID_DIVIDER_KEYS: frozenset[str] = frozenset(
    {"color", "space_after", "space_before", "thickness_pt", "type"}
)

_VALID_PARAGRAPH_KEYS: frozenset[str] = frozenset(
    {
        "alignment",
        "comments",
        "first_line_indent",
        "interpolate",
        "keep_together",
        "keep_with_next",
        "left_indent",
        "line_spacing",
        "line_spacing_rule",
        "page_break_before",
        "right_indent",
        "runs",
        "space_after",
        "space_before",
        "style",
        "text",
        "type",
        "widow_control",
    }
)

_VALID_HEADING_KEYS: frozenset[str] = frozenset(
    {
        "alignment",
        "comments",
        "interpolate",
        "keep_together",
        "keep_with_next",
        "level",
        "page_break_before",
        "runs",
        "space_after",
        "space_before",
        "text",
        "type",
    }
)

_VALID_RUN_KEYS: frozenset[str] = frozenset(
    {
        "all_caps",
        "bold",
        "color",
        "comment",
        "font",
        "highlight",
        "italic",
        "size",
        "small_caps",
        "strike",
        "style",
        "subscript",
        "superscript",
        "text",
        "underline",
        "url",
    }
)

_VALID_LIST_KEYS: frozenset[str] = frozenset(
    {"interpolate", "items", "ordered", "restart", "start", "style", "type"}
)

_VALID_LIST_ITEM_KEYS: frozenset[str] = frozenset(
    {"alignment", "comments", "items", "level", "runs", "text"}
)

_VALID_TABLE_KEYS: frozenset[str] = frozenset(
    {
        "alignment",
        "autofit",
        "border_color",
        "cant_split",
        "cell_padding",
        "col_alignments",
        "col_ratios",
        "col_widths",
        "header_fill",
        "header_text_color",
        "headers",
        "interpolate",
        "repeat_header",
        "rows",
        "stripe_fill",
        "style",
        "styled",
        "type",
        "width",
    }
)

_VALID_CELL_KEYS: frozenset[str] = frozenset(
    {"alignment", "col_span", "paragraphs", "row_span", "runs", "text", "vertical_alignment"}
)

_VALID_IMAGE_KEYS: frozenset[str] = frozenset(
    {
        "alignment",
        "caption",
        "fit_to_width",
        "height",
        "interpolate",
        "keep_with_next",
        "max_height",
        "max_width",
        "path",
        "type",
        "width",
    }
)

_VALID_PAGE_BREAK_KEYS: frozenset[str] = frozenset({"type"})

_VALID_INLINE_COMMENT_KEYS: frozenset[str] = frozenset({"author", "initials", "text"})
_VALID_PARA_COMMENT_KEYS: frozenset[str] = frozenset(
    {"author", "initials", "run", "runs", "text"}
)
_VALID_TOP_COMMENT_KEYS: frozenset[str] = frozenset(
    {"author", "initials", "paragraph", "run", "runs", "text"}
)

_ALIGN_PARAGRAPH_MAP: dict[str, WD_ALIGN_PARAGRAPH] = {
    m.name.lower(): m for m in WD_ALIGN_PARAGRAPH
}
_ALIGN_TABLE_MAP: dict[str, WD_TABLE_ALIGNMENT] = {
    m.name.lower(): m for m in WD_TABLE_ALIGNMENT
}
_ALIGN_VERTICAL_MAP: dict[str, WD_ALIGN_VERTICAL] = {
    m.name.lower(): m for m in WD_ALIGN_VERTICAL
}
_SECTION_START_MAP: dict[str, WD_SECTION] = {m.name.lower(): m for m in WD_SECTION}
_ORIENTATION_MAP: dict[str, WD_ORIENT] = {m.name.lower(): m for m in WD_ORIENT}
_LINE_SPACING_RULE_MAP: dict[str, WD_LINE_SPACING] = {
    m.name.lower(): m for m in WD_LINE_SPACING
}
_HIGHLIGHT_MAP: dict[str, WD_COLOR_INDEX] = {m.name.lower(): m for m in WD_COLOR_INDEX}
_UNDERLINE_MAP: dict[str, WD_UNDERLINE] = {m.name.lower(): m for m in WD_UNDERLINE}

_LENGTH_RE = re.compile(
    r"^\s*([+-]?(?:\d+(?:\.\d+)?|\.\d+))\s*(in|inch|inches|cm|mm|pt|pts|point|points|twip|twips|emu)\s*$",
    re.IGNORECASE,
)
_HEX_COLOR_RE = re.compile(r"^#?([0-9a-fA-F]{6}|[0-9a-fA-F]{3})$")
_VAR_PLACEHOLDER_RE = re.compile(r"\{\{\s*([a-zA-Z_][a-zA-Z0-9_.-]*)\s*\}\}")


# ---------------------------------------------------------------------------
# Context & error helpers
# ---------------------------------------------------------------------------


def _spec_error(path: str, detail: str) -> SpecError:
    return SpecError(f"{path}: {detail}" if path else detail, path=path)


def _did_you_mean(word: Any, candidates: Iterable[str]) -> str:
    if not isinstance(word, str):
        return ""
    matches = difflib.get_close_matches(word, list(candidates), n=1, cutoff=0.6)
    return f" (did you mean {matches[0]!r}?)" if matches else ""


def _describe(value: Any) -> str:
    if value is None:
        return "null"
    text = repr(value)
    if len(text) > 60:
        text = text[:57] + "..."
    return f"{type(value).__name__} {text}"


def _join_path(parent: str, key: str) -> str:
    return f"{parent}.{key}" if parent else key


def _reject_unknown_keys(
    mapping: Mapping[str, Any], valid: frozenset[str], path: str
) -> None:
    unknown = sorted(set(mapping) - valid, key=str)
    if not unknown:
        return
    first = str(unknown[0])
    offending_path = _join_path(path, first)
    rendered = "; ".join(f"{k!r}{_did_you_mean(k, valid)}" for k in unknown)
    raise _spec_error(
        offending_path,
        f"unknown key(s): {rendered}. Valid keys: {sorted(valid)}",
    )


def _require_mapping(value: Any, path: str) -> Mapping[str, Any]:
    if not isinstance(value, Mapping):
        raise _spec_error(path, f"expected a mapping; got {_describe(value)}")
    return cast("Mapping[str, Any]", value)


def _require_list(value: Any, path: str) -> list[Any]:
    if not isinstance(value, list):
        raise _spec_error(path, f"expected a list; got {_describe(value)}")
    return cast("list[Any]", value)


def _require_str(value: Any, path: str, *, allow_empty: bool = True) -> str:
    if not isinstance(value, str):
        raise _spec_error(path, f"expected a string; got {_describe(value)}")
    if not allow_empty and not value:
        raise _spec_error(path, "must be a non-empty string")
    return value


def _require_bool(value: Any, path: str) -> bool:
    if not isinstance(value, bool):
        raise _spec_error(path, f"expected a boolean; got {_describe(value)}")
    return value


def _require_int(
    value: Any,
    path: str,
    *,
    minimum: int | None = None,
    maximum: int | None = None,
) -> int:
    if isinstance(value, bool) or not isinstance(value, int):
        raise _spec_error(path, f"expected an integer; got {_describe(value)}")
    if minimum is not None and value < minimum:
        raise _spec_error(path, f"must be >= {minimum}; got {value}")
    if maximum is not None and value > maximum:
        raise _spec_error(path, f"must be <= {maximum}; got {value}")
    return value


def _require_number(
    value: Any,
    path: str,
    *,
    positive: bool = False,
    non_negative: bool = False,
) -> float:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise _spec_error(path, f"expected a number; got {_describe(value)}")
    num = float(value)
    if not math.isfinite(num):
        raise _spec_error(path, f"must be finite; got {value!r}")
    if positive and num <= 0:
        raise _spec_error(path, f"must be > 0; got {value!r}")
    if non_negative and num < 0:
        raise _spec_error(path, f"must be >= 0; got {value!r}")
    return num


def _parse_enum(value: Any, mapping: Mapping[str, Any], path: str) -> Any:
    if not isinstance(value, str):
        raise _spec_error(
            path,
            f"expected one of {sorted(mapping)!r}; got {_describe(value)}",
        )
    key = value.strip().lower().replace("-", "_").replace(" ", "_")
    if key not in mapping:
        raise _spec_error(
            path,
            f"unknown value {value!r}{_did_you_mean(key, mapping)}; "
            f"expected one of {sorted(mapping)!r}",
        )
    return mapping[key]


def _parse_length(
    value: Any,
    path: str,
    *,
    default_unit: str = "in",
    allow_zero: bool = False,
    allow_negative: bool = False,
) -> Length:
    """Parse a Length from a ``Length``, number, or unit string (e.g. ``'1.5in'``, ``'12pt'``)."""
    if isinstance(value, Length):
        length = value
    elif isinstance(value, (int, float)) and not isinstance(value, bool):
        num = float(value)
        if not math.isfinite(num):
            raise _spec_error(path, f"length must be finite; got {value!r}")
        length = Pt(num) if default_unit == "pt" else Inches(num)
    elif isinstance(value, str):
        match = _LENGTH_RE.match(value)
        if match is None:
            raise _spec_error(
                path,
                f"invalid length {value!r}; use a number or unit string like "
                "'1in', '2.5cm', '20mm', '12pt', or '240twips'",
            )
        num = float(match.group(1))
        unit = match.group(2).lower()
        if unit in ("in", "inch", "inches"):
            length = Inches(num)
        elif unit == "cm":
            length = Cm(num)
        elif unit == "mm":
            length = Mm(num)
        elif unit in ("pt", "pts", "point", "points"):
            length = Pt(num)
        elif unit in ("twip", "twips"):
            length = Twips(num)
        else:
            length = Emu(int(round(num)))
    else:
        raise _spec_error(
            path,
            f"expected a length (number, unit string, or Length); got {_describe(value)}",
        )

    if not allow_negative and int(length) < 0:
        raise _spec_error(path, f"length must be >= 0; got {value!r}")
    if not allow_negative and not allow_zero and int(length) <= 0:
        raise _spec_error(path, f"length must be > 0; got {value!r}")
    return length


def _parse_color(value: Any, path: str) -> RGBColor:
    if isinstance(value, RGBColor):
        return value
    if isinstance(value, str):
        match = _HEX_COLOR_RE.match(value.strip())
        if match is None:
            raise _spec_error(
                path,
                f"invalid color {value!r}; expected hex '#RRGGBB' (or '#RGB') or [r, g, b]",
            )
        hex_digits = match.group(1)
        if len(hex_digits) == 3:
            hex_digits = "".join(ch * 2 for ch in hex_digits)
        return RGBColor.from_string(hex_digits)
    if isinstance(value, (list, tuple)):
        seq = cast("list[Any] | tuple[Any, ...]", value)
        if len(seq) == 3:
            channels: list[int] = []
            for idx, ch in enumerate(seq):
                channels.append(_require_int(ch, f"{path}[{idx}]", minimum=0, maximum=255))
            return RGBColor(channels[0], channels[1], channels[2])
    raise _spec_error(
        path,
        f"invalid color {_describe(value)}; expected hex '#RRGGBB' or [r, g, b]",
    )


def _parse_datetime(value: Any, path: str) -> dt.datetime:
    if isinstance(value, dt.datetime):
        return value
    if isinstance(value, str):
        try:
            text = value.strip()
            if text.endswith("Z"):
                text = text[:-1] + "+00:00"
            return dt.datetime.fromisoformat(text)
        except ValueError as exc:
            raise _spec_error(
                path, f"invalid ISO-8601 datetime {value!r}: {exc}"
            ) from exc
    raise _spec_error(path, f"expected an ISO-8601 datetime string; got {_describe(value)}")


@dataclass(frozen=True)
class _Context:
    """Per-call execution settings threaded through spec builders."""

    safe: bool = True
    base_dir: Path | None = None
    variables: Mapping[str, Any] = ()  # type: ignore[assignment]
    interpolate: bool = True
    design_tokens: DesignTokens | None = None

    def resolve_file(self, value: Any, path: str) -> str:
        """Resolve *value* to an existing file path, enforcing ``safe`` confinement."""
        try:
            raw: object = cast("object", os.fspath(value))
        except TypeError:
            raise _spec_error(path, f"expected a file path; got {_describe(value)}") from None
        if not isinstance(raw, str) or not raw or "\x00" in raw:
            raise _spec_error(path, f"expected a file path; got {_describe(value)}")

        candidate = Path(raw)
        if self.base_dir is not None and not candidate.is_absolute():
            candidate = self.base_dir / candidate

        if self.safe:
            root = (self.base_dir if self.base_dir is not None else Path.cwd()).resolve()
            try:
                resolved = candidate.resolve()
            except (OSError, RuntimeError) as exc:
                raise _spec_error(path, f"cannot resolve path {raw!r}: {exc}") from exc
            if resolved != root and root not in resolved.parents:
                raise _spec_error(
                    path,
                    f"path {raw!r} resolves outside base_dir {str(root)!r}; "
                    "with safe=True a spec may only read files inside base_dir",
                )
            candidate = resolved

        if not candidate.is_file():
            raise _spec_error(path, f"file not found: {raw!r}")
        return str(candidate)

    def render_str(self, text: str, path: str, *, interpolate: bool | None = None) -> str:
        """Interpolate ``{{var}}`` placeholders in *text* when interpolation is enabled."""
        active = self.interpolate if interpolate is None else interpolate
        if not active or "{{" not in text:
            return text

        def _replace(match: re.Match[str]) -> str:
            key = match.group(1)
            if key not in self.variables:
                hint = _did_you_mean(key, self.variables.keys())
                available = sorted(self.variables.keys())
                raise _spec_error(
                    path,
                    f"unknown template variable {key!r}{hint}; available vars: {available}",
                )
            return str(self.variables[key])

        return _VAR_PLACEHOLDER_RE.sub(_replace, text)


# ---------------------------------------------------------------------------
# Public entry points: from_spec, from_json, from_yaml
# ---------------------------------------------------------------------------


def from_spec(
    spec: Mapping[str, Any],
    *,
    vars: Mapping[str, Any] | None = None,
    safe: bool = True,
    base_dir: str | os.PathLike[str] | None = None,
) -> DocumentObject:
    """Build a :class:`~power_docx.document.Document` from a declarative dict *spec*.

    Parameters
    ----------
    spec:
        Top-level mapping describing the document. Recognized keys:
        ``template``, ``properties``, ``styles``, ``page_setup``, ``header``,
        ``footer``, ``first_page_header``, ``first_page_footer``,
        ``even_page_header``, ``even_page_footer``, ``blocks``, ``sections``,
        ``comments``, ``vars``, ``interpolate``, ``pagination_defaults``,
        ``tidy``, ``lint``.
    vars:
        Optional mapping of template variables substituted into ``{{name}}``
        placeholders (overrides any defaults in ``spec["vars"]``).
    safe:
        When ``True`` *(default)*, all file paths referenced by the spec
        (``template``, image ``path``) must resolve inside *base_dir* (or the
        current working directory if *base_dir* is ``None``). Pass
        ``safe=False`` only for trusted specs.
    base_dir:
        Base directory for resolving relative paths and enforcing ``safe=True``
        confinement.

    Raises
    ------
    SpecError
        If any key is unknown, a value has the wrong type or range, a file is
        missing or escapes ``base_dir``, or a template variable is undefined.
        :attr:`SpecError.path` pinpoints the offending field.
    LintError
        If ``spec["lint"] == "raise"`` and the built document has
        error-severity lint issues.
    """
    if not isinstance(spec, Mapping):  # pyright: ignore[reportUnnecessaryIsInstance]
        raise _spec_error("", f"spec must be a mapping; got {_describe(spec)}")
    _reject_unknown_keys(spec, _VALID_TOP_KEYS, "")

    if "sections" in spec and any(k in spec for k in _SINGLE_SECTION_ONLY_KEYS):
        conflict = sorted(k for k in _SINGLE_SECTION_ONLY_KEYS if k in spec)[0]
        raise _spec_error(
            conflict,
            "cannot combine top-level single-section keys "
            f"({conflict!r}) with top-level 'sections'; put them inside each section entry",
        )

    # Validate top-level flags & variable map.
    lint_mode = spec.get("lint", "off")
    if not isinstance(lint_mode, str) or lint_mode not in _VALID_LINT_MODES:
        raise _spec_error(
            "lint",
            f"lint must be one of {sorted(_VALID_LINT_MODES)!r}; got {_describe(lint_mode)}"
            f"{_did_you_mean(lint_mode, _VALID_LINT_MODES)}",
        )
    tidy_flag = _require_bool(spec["tidy"], "tidy") if "tidy" in spec else False
    interpolate_flag = (
        _require_bool(spec["interpolate"], "interpolate") if "interpolate" in spec else True
    )

    merged_vars: dict[str, Any] = {}
    if "vars" in spec:
        spec_vars = _require_mapping(spec["vars"], "vars")
        merged_vars.update(spec_vars)
    if vars is not None:
        merged_vars.update(vars)

    resolved_base = Path(os.fspath(base_dir)) if base_dir is not None else None
    ctx = _Context(
        safe=safe,
        base_dir=resolved_base,
        variables=merged_vars,
        interpolate=interpolate_flag,
    )

    # 1. Open template or blank Document
    if "template" in spec and spec["template"] is not None:
        template_path = ctx.resolve_file(spec["template"], "template")
        try:
            doc = Document(template_path)
        except Exception as exc:
            raise _spec_error("template", f"cannot open template {template_path!r}: {exc}") from exc
    else:
        doc = Document()

    # 2. Core properties
    if "properties" in spec and spec["properties"] is not None:
        _apply_properties(doc, spec["properties"], ctx)

    # 2.5 Design tokens (applied before custom `styles` so styles can refine them)
    if "design" in spec and spec["design"] is not None:
        tokens = _apply_design(doc, spec["design"], ctx)
        ctx = _Context(
            safe=ctx.safe,
            base_dir=ctx.base_dir,
            variables=ctx.variables,
            interpolate=ctx.interpolate,
            design_tokens=tokens,
        )

    # 3. Styles
    if "styles" in spec and spec["styles"] is not None:
        _apply_styles(doc, spec["styles"], ctx)

    # 4. Sections & blocks
    if "sections" in spec:
        sections_spec = _require_list(spec["sections"], "sections")
        if not sections_spec:
            raise _spec_error("sections", "sections list must not be empty")
        for idx, sec_spec in enumerate(sections_spec):
            _build_section(doc, sec_spec, index=idx, ctx=ctx)
    else:
        sec = doc.sections[0]
        if "page_setup" in spec and spec["page_setup"] is not None:
            _apply_page_setup(sec, spec["page_setup"], "page_setup")
        _apply_section_headers_footers(doc, sec, spec, "", is_first_section=True, ctx=ctx)
        if "blocks" in spec and spec["blocks"] is not None:
            blocks = _require_list(spec["blocks"], "blocks")
            _build_blocks(doc, blocks, "blocks", ctx=ctx)

    # 5. Top-level comments
    if "comments" in spec and spec["comments"] is not None:
        _apply_top_comments(doc, spec["comments"], ctx)

    # 6. Optional pagination defaults
    if "pagination_defaults" in spec and spec["pagination_defaults"] is not None:
        _apply_pagination_defaults(doc, spec["pagination_defaults"])

    # 7. Optional tidy and lint gate
    if tidy_flag:
        doc.tidy()

    if lint_mode != "off":
        report = doc.lint()
        if report.has_errors:
            if lint_mode == "raise":
                raise LintError(report.summary(), report=report)
            for issue in report.errors:
                logger.warning("%s", issue)

    return doc


def from_json(
    path: str | os.PathLike[str],
    *,
    vars: Mapping[str, Any] | None = None,
    safe: bool = True,
    base_dir: str | os.PathLike[str] | None = None,
) -> DocumentObject:
    """Load a JSON document spec from *path* and build it with :func:`from_spec`.

    When *base_dir* is ``None``, relative asset paths inside the spec resolve
    against ``Path(path).parent`` (which also serves as the ``safe=True``
    confinement directory).
    """
    spec_path = Path(os.fspath(path))
    try:
        raw_text = spec_path.read_text(encoding="utf-8")
    except OSError as exc:
        raise _spec_error("", f"cannot read JSON spec {str(spec_path)!r}: {exc}") from exc
    try:
        parsed = json.loads(raw_text)
    except json.JSONDecodeError as exc:
        raise _spec_error("", f"invalid JSON in {str(spec_path)!r}: {exc}") from exc
    if not isinstance(parsed, dict):
        raise _spec_error(
            "", f"JSON spec at {str(spec_path)!r} must parse to a top-level object"
        )
    effective_base = base_dir if base_dir is not None else spec_path.resolve().parent
    return from_spec(
        cast("dict[str, Any]", parsed), vars=vars, safe=safe, base_dir=effective_base
    )


def from_yaml(
    path: str | os.PathLike[str],
    *,
    vars: Mapping[str, Any] | None = None,
    safe: bool = True,
    base_dir: str | os.PathLike[str] | None = None,
) -> DocumentObject:
    """Load a YAML document spec from *path* and build it with :func:`from_spec`.

    Requires ``PyYAML`` (``pip install power-docx[yaml]`` or
    ``pip install pyyaml``).  When ``safe=True`` *(default)*, YAML aliases
    (``*name``) are rejected to prevent exponential alias-expansion attacks.
    When *base_dir* is ``None``, relative asset paths resolve against
    ``Path(path).parent``.
    """
    try:
        import yaml
    except ImportError as exc:  # pragma: no cover - tested via monkeypatch
        raise ImportError(
            "from_yaml requires PyYAML; install with `pip install power-docx[yaml]`"
        ) from exc

    spec_path = Path(os.fspath(path))
    try:
        raw_text = spec_path.read_text(encoding="utf-8")
    except OSError as exc:
        raise _spec_error("", f"cannot read YAML spec {str(spec_path)!r}: {exc}") from exc

    yaml_mod = cast("Any", yaml)
    try:
        if safe and any(
            isinstance(event, yaml_mod.AliasEvent) for event in yaml_mod.parse(raw_text)
        ):
            raise _spec_error(
                "",
                f"YAML spec at {str(spec_path)!r} uses an alias (*name); "
                "with safe=True aliases are disallowed to prevent unbounded expansion",
            )
        parsed = yaml_mod.safe_load(raw_text)
    except SpecError:
        raise
    except Exception as exc:
        raise _spec_error("", f"invalid YAML in {str(spec_path)!r}: {exc}") from exc

    if parsed is None:
        parsed = {}
    if not isinstance(parsed, dict):
        raise _spec_error(
            "", f"YAML spec at {str(spec_path)!r} must parse to a top-level mapping"
        )
    effective_base = base_dir if base_dir is not None else spec_path.resolve().parent
    return from_spec(
        cast("dict[str, Any]", parsed), vars=vars, safe=safe, base_dir=effective_base
    )


# ---------------------------------------------------------------------------
# Builders: properties, styles, sections, headers/footers
# ---------------------------------------------------------------------------


def _apply_properties(doc: DocumentObject, raw: Any, ctx: _Context) -> None:
    props = _require_mapping(raw, "properties")
    _reject_unknown_keys(props, _VALID_PROP_KEYS, "properties")
    cp = doc.core_properties
    for key, value in props.items():
        field_path = f"properties.{key}"
        if value is None:
            continue
        if key in _VALID_PROP_STR_KEYS:
            text = ctx.render_str(_require_str(value, field_path), field_path)
            setattr(cp, key, text)
        elif key == "revision":
            cp.revision = _require_int(value, field_path, minimum=1)
        elif key in _VALID_PROP_DT_KEYS:
            setattr(cp, key, _parse_datetime(value, field_path))


_VALID_DESIGN_KEYS: frozenset[str] = frozenset(
    {
        "body_font",
        "code_font",
        "harmony",
        "heading_font",
        "overrides",
        "palette",
        "preset",
        "seed",
        "spacings",
        "typography",
        "update_theme",
    }
)


def _apply_design(doc: DocumentObject, raw: Any, ctx: _Context) -> DesignTokens:
    from power_docx.design import DesignTokens, apply_tokens

    update_theme = True
    if isinstance(raw, DesignTokens):
        tokens = raw
    elif isinstance(raw, str):
        preset_name = ctx.render_str(raw, "design")
        try:
            tokens = DesignTokens.from_preset(preset_name)
        except (ValueError, TypeError) as exc:
            raise _spec_error("design", str(exc)) from exc
    elif isinstance(raw, Mapping):
        design_map = _require_mapping(raw, "design")
        _reject_unknown_keys(design_map, _VALID_DESIGN_KEYS, "design")
        if "update_theme" in design_map:
            update_theme = _require_bool(design_map["update_theme"], "design.update_theme")

        has_preset = "preset" in design_map and design_map["preset"] is not None
        has_seed = "seed" in design_map and design_map["seed"] is not None
        if has_preset and has_seed:
            raise _spec_error("design", "cannot specify both 'preset' and 'seed'")

        try:
            if has_preset:
                preset_str = ctx.render_str(
                    _require_str(design_map["preset"], "design.preset", allow_empty=False),
                    "design.preset",
                )
                tokens = DesignTokens.from_preset(preset_str)
            elif has_seed:
                seed_raw = design_map["seed"]
                seed_val: Any = (
                    ctx.render_str(seed_raw, "design.seed")
                    if isinstance(seed_raw, str)
                    else seed_raw
                )
                harmony = (
                    ctx.render_str(
                        _require_str(design_map["harmony"], "design.harmony", allow_empty=False),
                        "design.harmony",
                    )
                    if "harmony" in design_map and design_map["harmony"] is not None
                    else "complementary"
                )
                heading_font = (
                    ctx.render_str(
                        _require_str(
                            design_map["heading_font"], "design.heading_font", allow_empty=False
                        ),
                        "design.heading_font",
                    )
                    if "heading_font" in design_map and design_map["heading_font"] is not None
                    else None
                )
                body_font = (
                    ctx.render_str(
                        _require_str(
                            design_map["body_font"], "design.body_font", allow_empty=False
                        ),
                        "design.body_font",
                    )
                    if "body_font" in design_map and design_map["body_font"] is not None
                    else None
                )
                code_font = (
                    ctx.render_str(
                        _require_str(
                            design_map["code_font"], "design.code_font", allow_empty=False
                        ),
                        "design.code_font",
                    )
                    if "code_font" in design_map and design_map["code_font"] is not None
                    else None
                )
                tokens = DesignTokens.from_seed(
                    seed_val,
                    harmony=harmony,
                    heading_font=heading_font,
                    body_font=body_font,
                    code_font=code_font,
                )
            else:
                tokens = DesignTokens()

            token_sections = {
                k: design_map[k]
                for k in ("palette", "typography", "spacings")
                if k in design_map and design_map[k] is not None
            }
            if token_sections:
                tokens = tokens.merge(DesignTokens.from_dict(token_sections))

            if "overrides" in design_map and design_map["overrides"] is not None:
                overrides_map = _require_mapping(design_map["overrides"], "design.overrides")
                tokens = tokens.with_overrides(overrides_map)
        except (ValueError, TypeError) as exc:
            raise _spec_error("design", str(exc)) from exc
    else:
        raise _spec_error(
            "design",
            f"expected preset string, DesignTokens, or mapping; got {_describe(raw)}",
        )

    apply_tokens(doc, tokens, update_theme=update_theme)
    return tokens


def _apply_styles(doc: DocumentObject, raw: Any, ctx: _Context) -> None:
    styles_map = _require_mapping(raw, "styles")
    for style_name, style_spec_raw in styles_map.items():
        style_path = f"styles.{style_name}"
        if not style_name:
            raise _spec_error(style_path, "style name must be a non-empty string")
        style_spec = _require_mapping(style_spec_raw, style_path)
        _reject_unknown_keys(style_spec, _VALID_STYLE_KEYS, style_path)

        style_type_str = style_spec.get("type", "paragraph")
        style_type_map = {
            "paragraph": WD_STYLE_TYPE.PARAGRAPH,
            "character": WD_STYLE_TYPE.CHARACTER,
        }
        style_type: WD_STYLE_TYPE = _parse_enum(
            style_type_str, style_type_map, f"{style_path}.type"
        )

        # Look up existing style or create a new custom style.
        if style_name in doc.styles:
            style_obj: Any = doc.styles[style_name]
        else:
            styles_any = cast("Any", doc.styles)
            style_obj = styles_any.add_style(style_name, style_type)
            if style_type == WD_STYLE_TYPE.PARAGRAPH and "base_style" not in style_spec:
                cast("ParagraphStyle", style_obj).base_style = doc.styles["Normal"]

        if "base_style" in style_spec and style_spec["base_style"] is not None:
            base_name = _require_str(
                style_spec["base_style"], f"{style_path}.base_style", allow_empty=False
            )
            if base_name not in doc.styles:
                raise _spec_error(
                    f"{style_path}.base_style",
                    f"unknown base style {base_name!r}",
                )
            cast("ParagraphStyle | CharacterStyle", style_obj).base_style = doc.styles[base_name]

        font = cast("ParagraphStyle | CharacterStyle", style_obj).font
        if "font" in style_spec and style_spec["font"] is not None:
            font.name = ctx.render_str(
                _require_str(style_spec["font"], f"{style_path}.font", allow_empty=False),
                f"{style_path}.font",
            )
        if "size" in style_spec and style_spec["size"] is not None:
            font.size = _parse_length(style_spec["size"], f"{style_path}.size", default_unit="pt")
        if "bold" in style_spec and style_spec["bold"] is not None:
            font.bold = _require_bool(style_spec["bold"], f"{style_path}.bold")
        if "italic" in style_spec and style_spec["italic"] is not None:
            font.italic = _require_bool(style_spec["italic"], f"{style_path}.italic")
        if "color" in style_spec and style_spec["color"] is not None:
            font.color.rgb = _parse_color(style_spec["color"], f"{style_path}.color")

        if isinstance(style_obj, ParagraphStyle):
            pfmt = style_obj.paragraph_format
            if "alignment" in style_spec and style_spec["alignment"] is not None:
                pfmt.alignment = _parse_enum(
                    style_spec["alignment"], _ALIGN_PARAGRAPH_MAP, f"{style_path}.alignment"
                )
            if "space_before" in style_spec and style_spec["space_before"] is not None:
                pfmt.space_before = _parse_length(
                    style_spec["space_before"],
                    f"{style_path}.space_before",
                    default_unit="pt",
                    allow_zero=True,
                )
            if "space_after" in style_spec and style_spec["space_after"] is not None:
                pfmt.space_after = _parse_length(
                    style_spec["space_after"],
                    f"{style_path}.space_after",
                    default_unit="pt",
                    allow_zero=True,
                )
            if "line_spacing" in style_spec and style_spec["line_spacing"] is not None:
                _apply_line_spacing(
                    pfmt, style_spec["line_spacing"], None, f"{style_path}.line_spacing"
                )
            if "keep_with_next" in style_spec and style_spec["keep_with_next"] is not None:
                pfmt.keep_with_next = _require_bool(
                    style_spec["keep_with_next"], f"{style_path}.keep_with_next"
                )
            if "keep_together" in style_spec and style_spec["keep_together"] is not None:
                pfmt.keep_together = _require_bool(
                    style_spec["keep_together"], f"{style_path}.keep_together"
                )
            if "widow_control" in style_spec and style_spec["widow_control"] is not None:
                pfmt.widow_control = _require_bool(
                    style_spec["widow_control"], f"{style_path}.widow_control"
                )


def _apply_page_setup(section: Section, raw: Any, path: str) -> None:
    setup = _require_mapping(raw, path)
    _reject_unknown_keys(setup, _VALID_PAGE_SETUP_KEYS, path)

    orientation: WD_ORIENT | None = None
    if "orientation" in setup and setup["orientation"] is not None:
        orientation = _parse_enum(setup["orientation"], _ORIENTATION_MAP, f"{path}.orientation")

    if "page_size" in setup and setup["page_size"] is not None:
        ps_raw = setup["page_size"]
        ps_path = f"{path}.page_size"
        if isinstance(ps_raw, str):
            key = ps_raw.strip().lower().replace("_", " ").replace("-", " ")
            aliases = {"us letter": "letter", "us legal": "legal", "ledger": "tabloid"}
            resolved_key = aliases.get(key, key)
            if resolved_key not in PAGE_SIZES:
                raise _spec_error(
                    ps_path,
                    f"unknown page_size {ps_raw!r}{_did_you_mean(resolved_key, PAGE_SIZES)}; "
                    f"expected one of {sorted(PAGE_SIZES)!r} or {{'width': ..., 'height': ...}}",
                )
            section.set_page_size(PAGE_SIZES[resolved_key], orientation=orientation)
        elif isinstance(ps_raw, Mapping):
            ps_map = cast("Mapping[str, Any]", ps_raw)
            _reject_unknown_keys(ps_map, frozenset({"width", "height"}), ps_path)
            if "width" not in ps_map or "height" not in ps_map:
                raise _spec_error(ps_path, "page_size mapping must have 'width' and 'height'")
            w = _parse_length(ps_map["width"], f"{ps_path}.width")
            h = _parse_length(ps_map["height"], f"{ps_path}.height")
            section.set_page_size(PageSize(Emu(int(w)), Emu(int(h))), orientation=orientation)
        else:
            raise _spec_error(
                ps_path,
                f"expected a preset name or {{'width', 'height'}} mapping; got {_describe(ps_raw)}",
            )
    elif orientation is not None:
        section.set_orientation(orientation)

    if "margins" in setup and setup["margins"] is not None:
        m_raw = setup["margins"]
        m_path = f"{path}.margins"
        if isinstance(m_raw, Mapping):
            m_map = cast("Mapping[str, Any]", m_raw)
            _reject_unknown_keys(m_map, _VALID_MARGIN_KEYS, m_path)
            kwargs: dict[str, Length] = {}
            for side, val in m_map.items():
                if val is not None:
                    kwargs[side] = _parse_length(val, f"{m_path}.{side}", allow_zero=True)
            section.set_margins(**kwargs)
        else:
            all_m = _parse_length(m_raw, m_path, allow_zero=True)
            section.set_margins(all=all_m)

    if (
        "different_first_page_header_footer" in setup
        and setup["different_first_page_header_footer"] is not None
    ):
        section.different_first_page_header_footer = _require_bool(
            setup["different_first_page_header_footer"],
            f"{path}.different_first_page_header_footer",
        )
    if "header_distance" in setup and setup["header_distance"] is not None:
        section.header_distance = _parse_length(
            setup["header_distance"], f"{path}.header_distance", allow_zero=True
        )
    if "footer_distance" in setup and setup["footer_distance"] is not None:
        section.footer_distance = _parse_length(
            setup["footer_distance"], f"{path}.footer_distance", allow_zero=True
        )


def _build_section(doc: DocumentObject, raw: Any, *, index: int, ctx: _Context) -> None:
    sec_path = f"sections[{index}]"
    sec_spec = _require_mapping(raw, sec_path)
    _reject_unknown_keys(sec_spec, _VALID_SECTION_KEYS, sec_path)

    link_hf = True
    if "link_headers_and_footers" in sec_spec and sec_spec["link_headers_and_footers"] is not None:
        link_hf = _require_bool(
            sec_spec["link_headers_and_footers"], f"{sec_path}.link_headers_and_footers"
        )

    if index == 0:
        sec = doc.sections[0]
        if "start_type" in sec_spec and sec_spec["start_type"] is not None:
            sec.start_type = _parse_enum(
                sec_spec["start_type"], _SECTION_START_MAP, f"{sec_path}.start_type"
            )
    else:
        start_type = WD_SECTION.NEW_PAGE
        if "start_type" in sec_spec and sec_spec["start_type"] is not None:
            start_type = _parse_enum(
                sec_spec["start_type"], _SECTION_START_MAP, f"{sec_path}.start_type"
            )
        sec = doc.add_section(start_type, link_headers_and_footers=link_hf)

        # `add_section()` clones the previous section's `<w:sectPr>`, which would
        # silently inherit `<w:titlePg/>` (different_first_page_header_footer) and
        # hide newly specified `header`/`footer` slots on single-page sections.
        page_setup_raw = sec_spec.get("page_setup")
        explicit_dfp = (
            sec_spec.get("different_first_page_header_footer") is not None
            or (
                isinstance(page_setup_raw, Mapping)
                and cast("Mapping[str, Any]", page_setup_raw).get(
                    "different_first_page_header_footer"
                )
                is not None
            )
        )
        has_first_page_slot = (
            sec_spec.get("first_page_header") is not None
            or sec_spec.get("first_page_footer") is not None
        )
        has_primary_slot = (
            sec_spec.get("header") is not None or sec_spec.get("footer") is not None
        )
        if not explicit_dfp and not has_first_page_slot and (not link_hf or has_primary_slot):
            sec.different_first_page_header_footer = False

    # Support either nested `page_setup: {...}` or direct page_setup keys on the section.
    if "page_setup" in sec_spec and sec_spec["page_setup"] is not None:
        _apply_page_setup(sec, sec_spec["page_setup"], f"{sec_path}.page_setup")
    inline_setup = {k: sec_spec[k] for k in _VALID_PAGE_SETUP_KEYS if k in sec_spec}
    if inline_setup:
        _apply_page_setup(sec, inline_setup, sec_path)

    _apply_section_headers_footers(
        doc, sec, sec_spec, sec_path, is_first_section=(index == 0), ctx=ctx
    )

    if "blocks" in sec_spec and sec_spec["blocks"] is not None:
        blocks = _require_list(sec_spec["blocks"], f"{sec_path}.blocks")
        _build_blocks(doc, blocks, f"{sec_path}.blocks", ctx=ctx)


def _apply_section_headers_footers(
    doc: DocumentObject,
    section: Section,
    container: Mapping[str, Any],
    base_path: str,
    *,
    is_first_section: bool,
    ctx: _Context,
) -> None:
    slots: tuple[tuple[str, str], ...] = (
        ("header", "header"),
        ("footer", "footer"),
        ("first_page_header", "first_page_header"),
        ("first_page_footer", "first_page_footer"),
        ("even_page_header", "even_page_header"),
        ("even_page_footer", "even_page_footer"),
    )
    for spec_key, attr in slots:
        if spec_key not in container or container[spec_key] is None:
            continue
        slot_path = _join_path(base_path, spec_key)
        if spec_key.startswith("first_page_"):
            section.different_first_page_header_footer = True
        if spec_key.startswith("even_page_"):
            doc.settings.odd_and_even_pages_header_footer = True

        hdr_ftr = getattr(section, attr)
        raw = container[spec_key]
        if isinstance(raw, str):
            if not is_first_section:
                hdr_ftr.is_linked_to_previous = False
            p = hdr_ftr.paragraphs[0]
            p.text = ctx.render_str(raw, slot_path)
            continue

        hf_map = _require_mapping(raw, slot_path)
        _reject_unknown_keys(hf_map, _VALID_HDRFTR_KEYS, slot_path)
        linked = hf_map.get("linked")
        if linked is not None:
            hdr_ftr.is_linked_to_previous = _require_bool(linked, f"{slot_path}.linked")
            if hdr_ftr.is_linked_to_previous:
                continue
        elif not is_first_section:
            # Automatically unlink when defining custom content on section 2+.
            hdr_ftr.is_linked_to_previous = False

        if "paragraphs" in hf_map and hf_map["paragraphs"] is not None:
            paras = _require_list(hf_map["paragraphs"], f"{slot_path}.paragraphs")
            for p_idx, p_raw in enumerate(paras):
                p_path = f"{slot_path}.paragraphs[{p_idx}]"
                p = hdr_ftr.paragraphs[0] if p_idx == 0 else hdr_ftr.add_paragraph()
                _populate_simple_paragraph(doc, p, p_raw, p_path, ctx=ctx, allow_comments=False)
        elif "blocks" in hf_map and hf_map["blocks"] is not None:
            blocks = _require_list(hf_map["blocks"], f"{slot_path}.blocks")
            _build_header_footer_blocks(doc, section, hdr_ftr, blocks, f"{slot_path}.blocks", ctx)
        else:
            p = hdr_ftr.paragraphs[0]
            has_prefix = False
            if "runs" in hf_map and hf_map["runs"] is not None:
                p.clear()
                _add_runs(
                    doc, p, hf_map["runs"], f"{slot_path}.runs", ctx=ctx, allow_comments=False
                )
                has_prefix = True
            elif "text" in hf_map and hf_map["text"] is not None:
                txt = _require_str(hf_map["text"], f"{slot_path}.text")
                p.text = ctx.render_str(txt, f"{slot_path}.text")
                has_prefix = bool(txt)

            if "page_numbers" in hf_map and hf_map["page_numbers"] is not None:
                pn_raw = hf_map["page_numbers"]
                pn_path = f"{slot_path}.page_numbers"
                if isinstance(pn_raw, bool):
                    pn_fmt: str | None = "Page {page} of {numpages}" if pn_raw else None
                elif isinstance(pn_raw, str):
                    pn_fmt = ctx.render_str(pn_raw, pn_path)
                else:
                    raise _spec_error(
                        pn_path,
                        f"expected a boolean or format string; got {_describe(pn_raw)}",
                    )
                if pn_fmt is not None:
                    pn_color: RGBColor | None = None
                    pn_size: Length | None = None
                    if p.runs:
                        last_font = p.runs[-1].font
                        if last_font.color.rgb is not None:
                            pn_color = last_font.color.rgb
                        if last_font.size is not None:
                            pn_size = last_font.size
                    elif ctx.design_tokens is not None:
                        pn_color = ctx.design_tokens.palette.get("muted")
                    if has_prefix:
                        p.add_right_tab_stop(section.content_width)
                        p.add_run("\t")
                    p.add_page_number(format=pn_fmt, font_size=pn_size, color=pn_color)

            if "alignment" in hf_map and hf_map["alignment"] is not None:
                p.alignment = _parse_enum(
                    hf_map["alignment"], _ALIGN_PARAGRAPH_MAP, f"{slot_path}.alignment"
                )


def _build_header_footer_blocks(
    doc: DocumentObject,
    section: Section,
    hdr_ftr: Any,
    blocks: list[Any],
    path: str,
    ctx: _Context,
) -> None:
    used_first_para = False
    for idx, raw_blk in enumerate(blocks):
        b_path = f"{path}[{idx}]"
        blk = _require_mapping(raw_blk, b_path)
        b_type = _require_str(blk.get("type"), f"{b_path}.type", allow_empty=False)
        if b_type == "paragraph":
            _reject_unknown_keys(blk, _VALID_PARAGRAPH_KEYS, b_path)
            p = hdr_ftr.paragraphs[0] if not used_first_para else hdr_ftr.add_paragraph()
            used_first_para = True
            _populate_paragraph_from_spec(doc, p, blk, b_path, ctx=ctx, allow_comments=False)
        elif b_type == "table":
            _reject_unknown_keys(blk, _VALID_TABLE_KEYS, b_path)
            _build_table_in_container(
                doc,
                hdr_ftr,
                blk,
                b_path,
                ctx=ctx,
                default_width=section.content_width,
                is_story=True,
            )
        else:
            raise _spec_error(
                f"{b_path}.type",
                f"header/footer blocks support 'paragraph' and 'table'; got {b_type!r}",
            )


# ---------------------------------------------------------------------------
# Builders: body blocks, runs, lists, tables, images, comments
# ---------------------------------------------------------------------------


def _build_blocks(doc: DocumentObject, blocks: list[Any], path: str, *, ctx: _Context) -> None:
    for idx, raw in enumerate(blocks):
        b_path = f"{path}[{idx}]"
        blk = _require_mapping(raw, b_path)
        if "type" not in blk:
            raise _spec_error(
                b_path,
                "block is missing required 'type' key; "
                f"expected one of {sorted(_VALID_BLOCK_TYPES)!r}",
            )
        b_type = blk["type"]
        if not isinstance(b_type, str) or b_type not in _VALID_BLOCK_TYPES:
            raise _spec_error(
                f"{b_path}.type",
                f"unknown block type {b_type!r}{_did_you_mean(b_type, _VALID_BLOCK_TYPES)}; "
                f"expected one of {sorted(_VALID_BLOCK_TYPES)!r}",
            )

        blk_interp = (
            _require_bool(blk["interpolate"], f"{b_path}.interpolate")
            if "interpolate" in blk
            else None
        )
        blk_ctx = (
            _Context(
                safe=ctx.safe,
                base_dir=ctx.base_dir,
                variables=ctx.variables,
                interpolate=blk_interp,
                design_tokens=ctx.design_tokens,
            )
            if blk_interp is not None
            else ctx
        )

        if b_type == "heading":
            _build_heading(doc, blk, b_path, ctx=blk_ctx)
        elif b_type == "paragraph":
            _build_paragraph(doc, blk, b_path, ctx=blk_ctx)
        elif b_type == "list":
            _build_list(doc, blk, b_path, ctx=blk_ctx)
        elif b_type == "table":
            _build_table_in_container(
                doc, doc, blk, b_path, ctx=blk_ctx, default_width=doc.content_width, is_story=False
            )
        elif b_type == "image":
            _build_image(doc, blk, b_path, ctx=blk_ctx)
        elif b_type == "callout":
            _build_callout(doc, blk, b_path, ctx=blk_ctx)
        elif b_type == "divider":
            _build_divider(doc, blk, b_path, ctx=blk_ctx)
        elif b_type == "page_break":
            _reject_unknown_keys(blk, _VALID_PAGE_BREAK_KEYS, b_path)
            doc.add_page_break()


def _build_callout(
    doc: DocumentObject, blk: Mapping[str, Any], path: str, *, ctx: _Context
) -> None:
    from power_docx.design.style import add_callout

    _reject_unknown_keys(blk, _VALID_CALLOUT_KEYS, path)
    if "text" not in blk or blk["text"] is None:
        raise _spec_error(path, "callout block is missing required 'text' key")
    text = ctx.render_str(_require_str(blk["text"], f"{path}.text"), f"{path}.text")
    title = (
        ctx.render_str(_require_str(blk["title"], f"{path}.title"), f"{path}.title")
        if "title" in blk and blk["title"] is not None
        else None
    )
    tone = (
        ctx.render_str(_require_str(blk["tone"], f"{path}.tone", allow_empty=False), f"{path}.tone")
        if "tone" in blk and blk["tone"] is not None
        else None
    )
    accent_color = (
        _parse_color(blk["accent_color"], f"{path}.accent_color")
        if "accent_color" in blk and blk["accent_color"] is not None
        else None
    )
    fill_color = (
        _parse_color(blk["fill_color"], f"{path}.fill_color")
        if "fill_color" in blk and blk["fill_color"] is not None
        else None
    )
    font_size = (
        _parse_length(blk["font_size"], f"{path}.font_size", default_unit="pt")
        if "font_size" in blk and blk["font_size"] is not None
        else None
    )
    try:
        add_callout(
            doc,
            text,
            title=title,
            tone=tone,
            tokens=ctx.design_tokens,
            accent_color=accent_color,
            fill_color=fill_color,
            font_size=font_size,
        )
    except ValueError as exc:
        raise _spec_error(f"{path}.tone", str(exc)) from exc


def _build_divider(
    doc: DocumentObject, blk: Mapping[str, Any], path: str, *, ctx: _Context
) -> None:
    from power_docx.design.style import add_divider

    _reject_unknown_keys(blk, _VALID_DIVIDER_KEYS, path)
    color = (
        _parse_color(blk["color"], f"{path}.color")
        if "color" in blk and blk["color"] is not None
        else None
    )
    thickness_pt = (
        _require_number(blk["thickness_pt"], f"{path}.thickness_pt", positive=True)
        if "thickness_pt" in blk and blk["thickness_pt"] is not None
        else 0.75
    )
    space_before = (
        _parse_length(
            blk["space_before"], f"{path}.space_before", default_unit="pt", allow_zero=True
        )
        if "space_before" in blk and blk["space_before"] is not None
        else None
    )
    space_after = (
        _parse_length(
            blk["space_after"], f"{path}.space_after", default_unit="pt", allow_zero=True
        )
        if "space_after" in blk and blk["space_after"] is not None
        else None
    )
    add_divider(
        doc,
        color=color,
        tokens=ctx.design_tokens,
        thickness_pt=thickness_pt,
        space_before=space_before,
        space_after=space_after,
    )


def _build_heading(
    doc: DocumentObject, blk: Mapping[str, Any], path: str, *, ctx: _Context
) -> None:
    _reject_unknown_keys(blk, _VALID_HEADING_KEYS, path)
    if "text" in blk and "runs" in blk:
        raise _spec_error(path, "specify either 'text' or 'runs', not both")
    level = _require_int(blk.get("level", 1), f"{path}.level", minimum=0, maximum=9)
    keep_next = (
        _require_bool(blk["keep_with_next"], f"{path}.keep_with_next")
        if "keep_with_next" in blk and blk["keep_with_next"] is not None
        else None
    )
    pbb = (
        _require_bool(blk["page_break_before"], f"{path}.page_break_before")
        if "page_break_before" in blk and blk["page_break_before"] is not None
        else None
    )
    p = doc.add_heading("", level=level, keep_with_next=keep_next, page_break_before=pbb)
    if "runs" in blk and blk["runs"] is not None:
        _add_runs(doc, p, blk["runs"], f"{path}.runs", ctx=ctx, allow_comments=True)
    elif "text" in blk and blk["text"] is not None:
        text = ctx.render_str(_require_str(blk["text"], f"{path}.text"), f"{path}.text")
        if text:
            p.add_run(text)

    pfmt = p.paragraph_format
    if "alignment" in blk and blk["alignment"] is not None:
        p.alignment = _parse_enum(blk["alignment"], _ALIGN_PARAGRAPH_MAP, f"{path}.alignment")
    if "keep_together" in blk and blk["keep_together"] is not None:
        pfmt.keep_together = _require_bool(blk["keep_together"], f"{path}.keep_together")
    if "space_before" in blk and blk["space_before"] is not None:
        pfmt.space_before = _parse_length(
            blk["space_before"], f"{path}.space_before", default_unit="pt", allow_zero=True
        )
    if "space_after" in blk and blk["space_after"] is not None:
        pfmt.space_after = _parse_length(
            blk["space_after"], f"{path}.space_after", default_unit="pt", allow_zero=True
        )
    if "comments" in blk and blk["comments"] is not None:
        _attach_paragraph_comments(doc, p, blk["comments"], f"{path}.comments", ctx=ctx)


def _build_paragraph(
    doc: DocumentObject, blk: Mapping[str, Any], path: str, *, ctx: _Context
) -> None:
    _reject_unknown_keys(blk, _VALID_PARAGRAPH_KEYS, path)
    style_name: str | None = None
    if "style" in blk and blk["style"] is not None:
        style_name = _require_str(blk["style"], f"{path}.style", allow_empty=False)
        if style_name not in doc.styles:
            raise _spec_error(f"{path}.style", f"unknown paragraph style {style_name!r}")
    p = doc.add_paragraph("", style=style_name)
    _populate_paragraph_from_spec(doc, p, blk, path, ctx=ctx, allow_comments=True)


def _populate_paragraph_from_spec(
    doc: DocumentObject,
    p: Paragraph,
    blk: Mapping[str, Any],
    path: str,
    *,
    ctx: _Context,
    allow_comments: bool,
) -> None:
    if "text" in blk and "runs" in blk:
        raise _spec_error(path, "specify either 'text' or 'runs', not both")
    if "style" in blk and blk["style"] is not None:
        style_name = _require_str(blk["style"], f"{path}.style", allow_empty=False)
        if style_name not in doc.styles:
            raise _spec_error(f"{path}.style", f"unknown paragraph style {style_name!r}")
        p.style = style_name

    if "runs" in blk and blk["runs"] is not None:
        p.clear()
        _add_runs(doc, p, blk["runs"], f"{path}.runs", ctx=ctx, allow_comments=allow_comments)
    elif "text" in blk and blk["text"] is not None:
        text = ctx.render_str(_require_str(blk["text"], f"{path}.text"), f"{path}.text")
        p.clear()
        if text:
            p.add_run(text)

    pfmt = p.paragraph_format
    if "alignment" in blk and blk["alignment"] is not None:
        p.alignment = _parse_enum(blk["alignment"], _ALIGN_PARAGRAPH_MAP, f"{path}.alignment")
    if "space_before" in blk and blk["space_before"] is not None:
        pfmt.space_before = _parse_length(
            blk["space_before"], f"{path}.space_before", default_unit="pt", allow_zero=True
        )
    if "space_after" in blk and blk["space_after"] is not None:
        pfmt.space_after = _parse_length(
            blk["space_after"], f"{path}.space_after", default_unit="pt", allow_zero=True
        )
    if "line_spacing" in blk or "line_spacing_rule" in blk:
        _apply_line_spacing(
            pfmt,
            blk.get("line_spacing"),
            blk.get("line_spacing_rule"),
            f"{path}.line_spacing",
            rule_path=f"{path}.line_spacing_rule",
        )
    if "left_indent" in blk and blk["left_indent"] is not None:
        pfmt.left_indent = _parse_length(
            blk["left_indent"], f"{path}.left_indent", allow_negative=True
        )
    if "right_indent" in blk and blk["right_indent"] is not None:
        pfmt.right_indent = _parse_length(
            blk["right_indent"], f"{path}.right_indent", allow_negative=True
        )
    if "first_line_indent" in blk and blk["first_line_indent"] is not None:
        pfmt.first_line_indent = _parse_length(
            blk["first_line_indent"], f"{path}.first_line_indent", allow_negative=True
        )
    if "keep_with_next" in blk and blk["keep_with_next"] is not None:
        pfmt.keep_with_next = _require_bool(blk["keep_with_next"], f"{path}.keep_with_next")
    if "keep_together" in blk and blk["keep_together"] is not None:
        pfmt.keep_together = _require_bool(blk["keep_together"], f"{path}.keep_together")
    if "page_break_before" in blk and blk["page_break_before"] is not None:
        pfmt.page_break_before = _require_bool(
            blk["page_break_before"], f"{path}.page_break_before"
        )
    if "widow_control" in blk and blk["widow_control"] is not None:
        pfmt.widow_control = _require_bool(blk["widow_control"], f"{path}.widow_control")

    if "comments" in blk and blk["comments"] is not None:
        if not allow_comments:
            raise _spec_error(
                f"{path}.comments",
                "comments can only be attached to main document body paragraphs",
            )
        _attach_paragraph_comments(doc, p, blk["comments"], f"{path}.comments", ctx=ctx)


def _apply_line_spacing(
    pfmt: Any,
    spacing: Any,
    rule: Any,
    path: str,
    *,
    rule_path: str | None = None,
) -> None:
    if rule is not None:
        r_enum: WD_LINE_SPACING = _parse_enum(rule, _LINE_SPACING_RULE_MAP, rule_path or path)
        pfmt.line_spacing_rule = r_enum
    if spacing is None:
        return
    if isinstance(spacing, (int, float)) and not isinstance(spacing, bool):
        pfmt.line_spacing = _require_number(spacing, path, positive=True)
    elif isinstance(spacing, (str, Length)):
        pfmt.line_spacing = _parse_length(spacing, path, default_unit="pt")
    else:
        raise _spec_error(
            path,
            f"expected a positive float multiplier or length string; got {_describe(spacing)}",
        )


def _populate_simple_paragraph(
    doc: DocumentObject,
    p: Paragraph,
    raw: Any,
    path: str,
    *,
    ctx: _Context,
    allow_comments: bool,
) -> None:
    if isinstance(raw, str):
        p.text = ctx.render_str(raw, path)
        return
    blk = _require_mapping(raw, path)
    _reject_unknown_keys(blk, _VALID_PARAGRAPH_KEYS - {"type"}, path)
    _populate_paragraph_from_spec(doc, p, blk, path, ctx=ctx, allow_comments=allow_comments)


def _add_runs(
    doc: DocumentObject,
    paragraph: Paragraph,
    raw_runs: Any,
    path: str,
    *,
    ctx: _Context,
    allow_comments: bool,
) -> None:
    runs_list = _require_list(raw_runs, path)
    for idx, item in enumerate(runs_list):
        r_path = f"{path}[{idx}]"
        if isinstance(item, str):
            paragraph.add_run(ctx.render_str(item, r_path))
            continue
        r_spec = _require_mapping(item, r_path)
        _reject_unknown_keys(r_spec, _VALID_RUN_KEYS, r_path)
        if "text" not in r_spec:
            raise _spec_error(r_path, "run mapping is missing required 'text' key")
        text = ctx.render_str(_require_str(r_spec["text"], f"{r_path}.text"), f"{r_path}.text")

        char_style: str | None = None
        if "style" in r_spec and r_spec["style"] is not None:
            char_style = _require_str(r_spec["style"], f"{r_path}.style", allow_empty=False)
            if char_style not in doc.styles:
                raise _spec_error(f"{r_path}.style", f"unknown character style {char_style!r}")

        if "url" in r_spec and r_spec["url"] is not None:
            url = ctx.render_str(
                _require_str(r_spec["url"], f"{r_path}.url", allow_empty=False),
                f"{r_path}.url",
            )
            try:
                hl = paragraph.add_hyperlink(url, text)
            except ValueError as exc:
                raise _spec_error(f"{r_path}.url", str(exc)) from exc
            run = hl.runs[0]
            if char_style is not None:
                run.style = char_style
        else:
            run = paragraph.add_run(text, style=char_style)
        _apply_run_marks(doc, run, r_spec, r_path, ctx=ctx, allow_comments=allow_comments)


def _apply_run_marks(
    doc: DocumentObject,
    run: Run,
    r_spec: Mapping[str, Any],
    path: str,
    *,
    ctx: _Context,
    allow_comments: bool,
) -> None:
    font = run.font
    if "bold" in r_spec and r_spec["bold"] is not None:
        run.bold = _require_bool(r_spec["bold"], f"{path}.bold")
    if "italic" in r_spec and r_spec["italic"] is not None:
        run.italic = _require_bool(r_spec["italic"], f"{path}.italic")
    if "underline" in r_spec and r_spec["underline"] is not None:
        u_val = r_spec["underline"]
        if isinstance(u_val, bool):
            run.underline = u_val
        else:
            run.underline = _parse_enum(u_val, _UNDERLINE_MAP, f"{path}.underline")
    if "strike" in r_spec and r_spec["strike"] is not None:
        font.strike = _require_bool(r_spec["strike"], f"{path}.strike")
    if "subscript" in r_spec and r_spec["subscript"] is not None:
        font.subscript = _require_bool(r_spec["subscript"], f"{path}.subscript")
    if "superscript" in r_spec and r_spec["superscript"] is not None:
        font.superscript = _require_bool(r_spec["superscript"], f"{path}.superscript")
    if "all_caps" in r_spec and r_spec["all_caps"] is not None:
        font.all_caps = _require_bool(r_spec["all_caps"], f"{path}.all_caps")
    if "small_caps" in r_spec and r_spec["small_caps"] is not None:
        font.small_caps = _require_bool(r_spec["small_caps"], f"{path}.small_caps")
    if "font" in r_spec and r_spec["font"] is not None:
        font.name = ctx.render_str(
            _require_str(r_spec["font"], f"{path}.font", allow_empty=False),
            f"{path}.font",
        )
    if "size" in r_spec and r_spec["size"] is not None:
        font.size = _parse_length(r_spec["size"], f"{path}.size", default_unit="pt")
    if "color" in r_spec and r_spec["color"] is not None:
        font.color.rgb = _parse_color(r_spec["color"], f"{path}.color")
    if "highlight" in r_spec and r_spec["highlight"] is not None:
        font.highlight_color = _parse_enum(
            r_spec["highlight"], _HIGHLIGHT_MAP, f"{path}.highlight"
        )
    if "comment" in r_spec and r_spec["comment"] is not None:
        if not allow_comments:
            raise _spec_error(
                f"{path}.comment",
                "comments can only be attached to runs in the main document body",
            )
        c_spec = _require_mapping(r_spec["comment"], f"{path}.comment")
        _reject_unknown_keys(c_spec, _VALID_INLINE_COMMENT_KEYS, f"{path}.comment")
        _add_comment_on_runs(doc, [run], c_spec, f"{path}.comment", ctx=ctx)


def _list_style_name(ordered: bool, level: int, override: str | None) -> str:
    if override is not None:
        return override
    base = "List Number" if ordered else "List Bullet"
    if level <= 0:
        return base
    clamped = min(level, 2) + 1  # level 1 -> "List Bullet 2", level 2 -> "List Bullet 3"
    return f"{base} {clamped}"


def _build_list(
    doc: DocumentObject, blk: Mapping[str, Any], path: str, *, ctx: _Context
) -> None:
    _reject_unknown_keys(blk, _VALID_LIST_KEYS, path)
    ordered = (
        _require_bool(blk["ordered"], f"{path}.ordered")
        if "ordered" in blk and blk["ordered"] is not None
        else False
    )
    style_override: str | None = None
    if "style" in blk and blk["style"] is not None:
        style_override = _require_str(blk["style"], f"{path}.style", allow_empty=False)
        if style_override not in doc.styles:
            raise _spec_error(f"{path}.style", f"unknown list style {style_override!r}")
    if "items" not in blk:
        raise _spec_error(path, "list block is missing required 'items' key")
    items = _require_list(blk["items"], f"{path}.items")

    explicit_restart = "restart" in blk and blk["restart"] is not None
    restart = (
        _require_bool(blk["restart"], f"{path}.restart")
        if explicit_restart
        else ordered
    )
    start = (
        _require_int(blk["start"], f"{path}.start", minimum=1)
        if "start" in blk and blk["start"] is not None
        else 1
    )
    restart_num_id: int | None = None
    if ordered and restart:
        base_style = style_override or "List Number"
        try:
            restart_num_id = doc.new_list_numbering(style=base_style, start=start, level=0)
        except (ValueError, KeyError) as exc:
            if explicit_restart or "start" in blk:
                raise _spec_error(f"{path}.restart", str(exc)) from exc
            restart_num_id = None

    _emit_list_items(
        doc,
        items,
        f"{path}.items",
        ordered=ordered,
        default_level=0,
        style_override=style_override,
        restart_num_id=restart_num_id,
        ctx=ctx,
    )


def _emit_list_items(
    doc: DocumentObject,
    items: list[Any],
    path: str,
    *,
    ordered: bool,
    default_level: int,
    style_override: str | None,
    restart_num_id: int | None,
    ctx: _Context,
) -> None:
    for idx, item in enumerate(items):
        i_path = f"{path}[{idx}]"
        if isinstance(item, str):
            style = _list_style_name(ordered, default_level, style_override)
            p = doc.add_paragraph("", style=style)
            if restart_num_id is not None and default_level == 0:
                p.set_list_numbering(restart_num_id, level=0)
            text = ctx.render_str(item, i_path)
            if text:
                p.add_run(text)
            continue

        item_map = _require_mapping(item, i_path)
        _reject_unknown_keys(item_map, _VALID_LIST_ITEM_KEYS, i_path)
        if "text" in item_map and "runs" in item_map:
            raise _spec_error(i_path, "specify either 'text' or 'runs', not both")
        level = (
            _require_int(item_map["level"], f"{i_path}.level", minimum=0, maximum=2)
            if "level" in item_map and item_map["level"] is not None
            else default_level
        )
        style = _list_style_name(ordered, level, style_override)
        p = doc.add_paragraph("", style=style)
        if restart_num_id is not None and level == 0:
            p.set_list_numbering(restart_num_id, level=0)
        if "runs" in item_map and item_map["runs"] is not None:
            _add_runs(doc, p, item_map["runs"], f"{i_path}.runs", ctx=ctx, allow_comments=True)
        elif "text" in item_map and item_map["text"] is not None:
            text = ctx.render_str(
                _require_str(item_map["text"], f"{i_path}.text"), f"{i_path}.text"
            )
            if text:
                p.add_run(text)
        if "alignment" in item_map and item_map["alignment"] is not None:
            p.alignment = _parse_enum(
                item_map["alignment"], _ALIGN_PARAGRAPH_MAP, f"{i_path}.alignment"
            )
        if "comments" in item_map and item_map["comments"] is not None:
            _attach_paragraph_comments(doc, p, item_map["comments"], f"{i_path}.comments", ctx=ctx)

        if "items" in item_map and item_map["items"] is not None:
            sub_items = _require_list(item_map["items"], f"{i_path}.items")
            _emit_list_items(
                doc,
                sub_items,
                f"{i_path}.items",
                ordered=ordered,
                default_level=min(level + 1, 2),
                style_override=style_override,
                restart_num_id=restart_num_id,
                ctx=ctx,
            )


def _parse_cell_padding(raw: Any, path: str) -> dict[str, Length]:
    """Parse ``cell_padding`` length or mapping into ``set_cell_margins`` kwargs."""
    if not isinstance(raw, Mapping):
        val = _parse_length(raw, path, default_unit="pt", allow_zero=True)
        return {"all": val}
    pad_map = cast("Mapping[str, Any]", raw)
    _reject_unknown_keys(pad_map, _VALID_CELL_PADDING_KEYS, path)
    result: dict[str, Length] = {}
    if "all" in pad_map and pad_map["all"] is not None:
        all_v = _parse_length(pad_map["all"], f"{path}.all", default_unit="pt", allow_zero=True)
        result.update(top=all_v, bottom=all_v, left=all_v, right=all_v)
    if "x" in pad_map and pad_map["x"] is not None:
        x_v = _parse_length(pad_map["x"], f"{path}.x", default_unit="pt", allow_zero=True)
        result["left"] = x_v
        result["right"] = x_v
    if "y" in pad_map and pad_map["y"] is not None:
        y_v = _parse_length(pad_map["y"], f"{path}.y", default_unit="pt", allow_zero=True)
        result["top"] = y_v
        result["bottom"] = y_v
    for side in ("top", "bottom", "left", "right"):
        if side in pad_map and pad_map[side] is not None:
            result[side] = _parse_length(
                pad_map[side], f"{path}.{side}", default_unit="pt", allow_zero=True
            )
    return result


def _build_table_in_container(
    doc: DocumentObject,
    container: Any,
    blk: Mapping[str, Any],
    path: str,
    *,
    ctx: _Context,
    default_width: Length,
    is_story: bool,
) -> None:
    from power_docx.design.style import style_table

    _reject_unknown_keys(blk, _VALID_TABLE_KEYS, path)

    header_rows: list[list[Any]] = []
    if "headers" in blk and blk["headers"] is not None:
        raw_hdrs = _require_list(blk["headers"], f"{path}.headers")
        if raw_hdrs and isinstance(raw_hdrs[0], list):
            for h_idx, h_row in enumerate(raw_hdrs):
                header_rows.append(_require_list(h_row, f"{path}.headers[{h_idx}]"))
        elif raw_hdrs:
            header_rows.append(raw_hdrs)

    body_rows: list[list[Any]] = []
    if "rows" in blk and blk["rows"] is not None:
        raw_rows = _require_list(blk["rows"], f"{path}.rows")
        for r_idx, r_val in enumerate(raw_rows):
            body_rows.append(_require_list(r_val, f"{path}.rows[{r_idx}]"))

    all_rows = [*header_rows, *body_rows]
    if not all_rows:
        raise _spec_error(path, "table must contain at least one row in 'headers' or 'rows'")

    num_cols = max(_row_logical_cols(r) for r in all_rows)
    if num_cols <= 0:
        raise _spec_error(path, "table rows must contain at least one cell")

    if "col_widths" in blk and "col_ratios" in blk:
        raise _spec_error(path, "specify at most one of 'col_widths' or 'col_ratios'")

    target_width: Length = (
        _parse_length(blk["width"], f"{path}.width")
        if "width" in blk and blk["width"] is not None
        else default_width
    )

    col_widths: list[Length] | None = None
    if "col_widths" in blk and blk["col_widths"] is not None:
        raw_cw = _require_list(blk["col_widths"], f"{path}.col_widths")
        if len(raw_cw) != num_cols:
            raise _spec_error(
                f"{path}.col_widths",
                f"expected {num_cols} column widths to match table columns; got {len(raw_cw)}",
            )
        col_widths = [_parse_length(w, f"{path}.col_widths[{i}]") for i, w in enumerate(raw_cw)]

    col_ratios: list[float] | None = None
    if "col_ratios" in blk and blk["col_ratios"] is not None:
        raw_cr = _require_list(blk["col_ratios"], f"{path}.col_ratios")
        if len(raw_cr) != num_cols:
            raise _spec_error(
                f"{path}.col_ratios",
                f"expected {num_cols} column ratios to match table columns; got {len(raw_cr)}",
            )
        col_ratios = [
            _require_number(w, f"{path}.col_ratios[{i}]", positive=True)
            for i, w in enumerate(raw_cr)
        ]

    col_alignments: list[WD_ALIGN_PARAGRAPH | None] | None = None
    if "col_alignments" in blk and blk["col_alignments"] is not None:
        raw_ca = _require_list(blk["col_alignments"], f"{path}.col_alignments")
        if len(raw_ca) != num_cols:
            raise _spec_error(
                f"{path}.col_alignments",
                f"expected {num_cols} column alignments to match table columns; got {len(raw_ca)}",
            )
        col_alignments = [
            (
                _parse_enum(a, _ALIGN_PARAGRAPH_MAP, f"{path}.col_alignments[{i}]")
                if a is not None
                else None
            )
            for i, a in enumerate(raw_ca)
        ]

    header_fill = (
        _parse_color(blk["header_fill"], f"{path}.header_fill")
        if "header_fill" in blk and blk["header_fill"] is not None
        else None
    )
    header_text_color = (
        _parse_color(blk["header_text_color"], f"{path}.header_text_color")
        if "header_text_color" in blk and blk["header_text_color"] is not None
        else None
    )
    stripe_fill = (
        _parse_color(blk["stripe_fill"], f"{path}.stripe_fill")
        if "stripe_fill" in blk and blk["stripe_fill"] is not None
        else None
    )
    border_color = (
        _parse_color(blk["border_color"], f"{path}.border_color")
        if "border_color" in blk and blk["border_color"] is not None
        else None
    )
    has_style_overrides = any(
        c is not None for c in (header_fill, header_text_color, stripe_fill, border_color)
    )
    styled = (
        _require_bool(blk["styled"], f"{path}.styled")
        if "styled" in blk and blk["styled"] is not None
        else has_style_overrides
    )
    cell_padding = (
        _parse_cell_padding(blk["cell_padding"], f"{path}.cell_padding")
        if "cell_padding" in blk and blk["cell_padding"] is not None
        else None
    )

    style_name = "Table Grid"
    if "style" in blk:
        if blk["style"] is None:
            style_name = ""
        else:
            style_name = _require_str(blk["style"], f"{path}.style", allow_empty=False)
            if style_name not in doc.styles:
                raise _spec_error(f"{path}.style", f"unknown table style {style_name!r}")

    autofit = (
        _require_bool(blk["autofit"], f"{path}.autofit")
        if "autofit" in blk and blk["autofit"] is not None
        else False
    )

    if is_story:
        table = container.add_table(rows=len(all_rows), cols=num_cols, width=target_width)
        if style_name:
            table.style = style_name
        if col_widths is not None:
            table.set_column_widths(col_widths, autofit=autofit)
        elif col_ratios is not None:
            table.fit_to_width(target_width, ratios=col_ratios, autofit=autofit)
        else:
            table.fit_to_width(target_width, autofit=autofit)
    else:
        effective_style = style_name or None
        if col_widths is not None:
            table = doc.add_table(
                rows=len(all_rows),
                cols=num_cols,
                style=effective_style,
                col_widths=col_widths,
                autofit=autofit,
            )
        elif col_ratios is not None:
            table = doc.add_table(
                rows=len(all_rows),
                cols=num_cols,
                style=effective_style,
                width=target_width,
                col_ratios=col_ratios,
                autofit=autofit,
            )
        else:
            table = doc.add_table(
                rows=len(all_rows),
                cols=num_cols,
                style=effective_style,
                width=target_width,
                autofit=autofit,
            )

    if "alignment" in blk and blk["alignment"] is not None:
        table.alignment = _parse_enum(blk["alignment"], _ALIGN_TABLE_MAP, f"{path}.alignment")

    repeat_header = (
        _require_bool(blk["repeat_header"], f"{path}.repeat_header")
        if "repeat_header" in blk and blk["repeat_header"] is not None
        else True
    )
    cant_split = (
        _require_bool(blk["cant_split"], f"{path}.cant_split")
        if "cant_split" in blk and blk["cant_split"] is not None
        else styled
    )

    num_hdr_rows = len(header_rows)
    merges: list[tuple[int, int, int, int]] = []
    occupied: set[tuple[int, int]] = set()

    for r_idx, row_cells in enumerate(all_rows):
        is_hdr = r_idx < num_hdr_rows
        if is_hdr and repeat_header:
            table.rows[r_idx].is_header = True
        if cant_split:
            table.rows[r_idx].cant_split = True

        row_path = (
            f"{path}.headers[{r_idx}]"
            if (is_hdr and len(header_rows) > 1)
            else f"{path}.headers"
            if is_hdr
            else f"{path}.rows[{r_idx - num_hdr_rows}]"
        )

        col_cursor = 0
        for c_idx, cell_raw in enumerate(row_cells):
            while (r_idx, col_cursor) in occupied:
                col_cursor += 1
            c_path = f"{row_path}[{c_idx}]"
            if col_cursor >= num_cols:
                raise _spec_error(
                    c_path,
                    f"row exceeds table column count ({num_cols})",
                )
            col_span = 1
            row_span = 1
            if isinstance(cell_raw, Mapping):
                cell_map = cast("Mapping[str, Any]", cell_raw)
                _reject_unknown_keys(cell_map, _VALID_CELL_KEYS, c_path)
                if "col_span" in cell_map and cell_map["col_span"] is not None:
                    col_span = _require_int(cell_map["col_span"], f"{c_path}.col_span", minimum=1)
                if "row_span" in cell_map and cell_map["row_span"] is not None:
                    row_span = _require_int(cell_map["row_span"], f"{c_path}.row_span", minimum=1)
                if col_cursor + col_span > num_cols:
                    raise _spec_error(
                        f"{c_path}.col_span",
                        f"col_span {col_span} exceeds table column count ({num_cols})",
                    )
                if r_idx + row_span > len(all_rows):
                    raise _spec_error(
                        f"{c_path}.row_span",
                        f"row_span {row_span} exceeds table row count ({len(all_rows)})",
                    )

            cell = table.cell(r_idx, col_cursor)
            default_align = col_alignments[col_cursor] if col_alignments is not None else None
            _populate_cell(
                doc,
                cell,
                cell_raw,
                c_path,
                ctx=ctx,
                default_bold=is_hdr,
                default_alignment=default_align,
                allow_comments=not is_story,
            )

            if col_span > 1 or row_span > 1:
                merges.append((r_idx, col_cursor, r_idx + row_span - 1, col_cursor + col_span - 1))
                for rr in range(r_idx, r_idx + row_span):
                    for cc in range(col_cursor, col_cursor + col_span):
                        occupied.add((rr, cc))
            else:
                occupied.add((r_idx, col_cursor))
            col_cursor += col_span

    for r1, c1, r2, c2 in merges:
        table.cell(r1, c1).merge(table.cell(r2, c2))

    if styled:
        style_table(
            table,
            tokens=ctx.design_tokens,
            header_fill=header_fill,
            header_text_color=header_text_color,
            stripe_fill=stripe_fill,
            border_color=border_color,
            header_rows=num_hdr_rows,
            repeat_header=repeat_header,
            cant_split=cant_split,
        )
    if cell_padding is not None:
        table.set_cell_margins(**cell_padding)


def _row_logical_cols(row_cells: list[Any]) -> int:
    total = 0
    for cell in row_cells:
        if isinstance(cell, Mapping):
            cell_map = cast("Mapping[str, Any]", cell)
            span: Any = cell_map.get("col_span", 1)
            if isinstance(span, int) and not isinstance(span, bool) and span >= 1:
                total += span
            else:
                total += 1
        else:
            total += 1
    return total


def _populate_cell(
    doc: DocumentObject,
    cell: Any,
    raw: Any,
    path: str,
    *,
    ctx: _Context,
    default_bold: bool,
    default_alignment: WD_ALIGN_PARAGRAPH | None = None,
    allow_comments: bool,
) -> None:
    if isinstance(raw, (str, int, float)) and not isinstance(raw, bool):
        text = ctx.render_str(str(raw), path)
        p = cell.paragraphs[0]
        p.clear()
        if text:
            run = p.add_run(text)
            if default_bold:
                run.bold = True
        if default_alignment is not None:
            p.alignment = default_alignment
        return
    if raw is None:
        return

    cell_map = _require_mapping(raw, path)
    if "vertical_alignment" in cell_map and cell_map["vertical_alignment"] is not None:
        cell.vertical_alignment = _parse_enum(
            cell_map["vertical_alignment"], _ALIGN_VERTICAL_MAP, f"{path}.vertical_alignment"
        )

    if "paragraphs" in cell_map and cell_map["paragraphs"] is not None:
        paras = _require_list(cell_map["paragraphs"], f"{path}.paragraphs")
        for p_idx, p_raw in enumerate(paras):
            p = cell.paragraphs[0] if p_idx == 0 else cell.add_paragraph()
            _populate_simple_paragraph(
                doc, p, p_raw, f"{path}.paragraphs[{p_idx}]", ctx=ctx, allow_comments=allow_comments
            )
            if default_alignment is not None and p.alignment is None:
                p.alignment = default_alignment
    else:
        p = cell.paragraphs[0]
        p.clear()
        if "text" in cell_map and "runs" in cell_map:
            raise _spec_error(path, "specify either 'text' or 'runs', not both")
        if "runs" in cell_map and cell_map["runs"] is not None:
            _add_runs(
                doc, p, cell_map["runs"], f"{path}.runs", ctx=ctx, allow_comments=allow_comments
            )
        elif "text" in cell_map and cell_map["text"] is not None:
            text = ctx.render_str(
                _require_str(cell_map["text"], f"{path}.text"), f"{path}.text"
            )
            if text:
                run = p.add_run(text)
                if default_bold:
                    run.bold = True
        if "alignment" in cell_map and cell_map["alignment"] is not None:
            p.alignment = _parse_enum(
                cell_map["alignment"], _ALIGN_PARAGRAPH_MAP, f"{path}.alignment"
            )
        elif default_alignment is not None:
            p.alignment = default_alignment


def _build_image(
    doc: DocumentObject, blk: Mapping[str, Any], path: str, *, ctx: _Context
) -> None:
    _reject_unknown_keys(blk, _VALID_IMAGE_KEYS, path)
    if "path" not in blk:
        raise _spec_error(path, "image block is missing required 'path' key")
    raw_img_path = blk["path"]
    if isinstance(raw_img_path, str):
        raw_img_path = ctx.render_str(raw_img_path, f"{path}.path")
    img_path = ctx.resolve_file(raw_img_path, f"{path}.path")

    width = (
        _parse_length(blk["width"], f"{path}.width")
        if "width" in blk and blk["width"] is not None
        else None
    )
    height = (
        _parse_length(blk["height"], f"{path}.height")
        if "height" in blk and blk["height"] is not None
        else None
    )
    max_width = (
        _parse_length(blk["max_width"], f"{path}.max_width")
        if "max_width" in blk and blk["max_width"] is not None
        else None
    )
    max_height = (
        _parse_length(blk["max_height"], f"{path}.max_height")
        if "max_height" in blk and blk["max_height"] is not None
        else None
    )
    if "fit_to_width" in blk and blk["fit_to_width"] is not None:
        fit_to_width = _require_bool(blk["fit_to_width"], f"{path}.fit_to_width")
    else:
        # Column-safe default when no explicit width/height/max_width is specified.
        fit_to_width = width is None and height is None and max_width is None

    try:
        doc.add_picture(
            img_path,
            width=width,
            height=height,
            max_width=max_width,
            max_height=max_height,
            fit_to_width=fit_to_width,
        )
    except Exception as exc:
        raise _spec_error(f"{path}.path", f"cannot load image {img_path!r}: {exc}") from exc

    img_para = doc.paragraphs[-1]
    img_align: WD_ALIGN_PARAGRAPH | None = None
    if "alignment" in blk and blk["alignment"] is not None:
        img_align = _parse_enum(blk["alignment"], _ALIGN_PARAGRAPH_MAP, f"{path}.alignment")
        assert img_align is not None
        img_para.alignment = img_align
    if "keep_with_next" in blk and blk["keep_with_next"] is not None:
        img_para.paragraph_format.keep_with_next = _require_bool(
            blk["keep_with_next"], f"{path}.keep_with_next"
        )

    if "caption" in blk and blk["caption"] is not None:
        caption_text = ctx.render_str(
            _require_str(blk["caption"], f"{path}.caption"), f"{path}.caption"
        )
        if "keep_with_next" not in blk:
            img_para.paragraph_format.keep_with_next = True
        cap_style = "Caption" if "Caption" in doc.styles else None
        cap_p = doc.add_paragraph(caption_text, style=cap_style)
        if img_align is not None:
            cap_p.alignment = img_align


def _attach_paragraph_comments(
    doc: DocumentObject,
    paragraph: Paragraph,
    raw_comments: Any,
    path: str,
    *,
    ctx: _Context,
) -> None:
    comments_list = _require_list(raw_comments, path)
    for idx, raw_c in enumerate(comments_list):
        c_path = f"{path}[{idx}]"
        c_spec = _require_mapping(raw_c, c_path)
        _reject_unknown_keys(c_spec, _VALID_PARA_COMMENT_KEYS, c_path)
        runs = _select_runs(paragraph, c_spec, c_path)
        _add_comment_on_runs(doc, runs, c_spec, c_path, ctx=ctx)


def _apply_top_comments(doc: DocumentObject, raw_comments: Any, ctx: _Context) -> None:
    comments_list = _require_list(raw_comments, "comments")
    for idx, raw_c in enumerate(comments_list):
        c_path = f"comments[{idx}]"
        c_spec = _require_mapping(raw_c, c_path)
        _reject_unknown_keys(c_spec, _VALID_TOP_COMMENT_KEYS, c_path)
        if "paragraph" not in c_spec:
            raise _spec_error(c_path, "top-level comment is missing required 'paragraph' index")
        p_idx = _require_int(c_spec["paragraph"], f"{c_path}.paragraph", minimum=0)
        paragraphs = doc.paragraphs
        if p_idx >= len(paragraphs):
            raise _spec_error(
                f"{c_path}.paragraph",
                f"paragraph index {p_idx} out of range (document has {len(paragraphs)} paragraphs)",
            )
        runs = _select_runs(paragraphs[p_idx], c_spec, c_path)
        _add_comment_on_runs(doc, runs, c_spec, c_path, ctx=ctx)


def _select_runs(paragraph: Paragraph, c_spec: Mapping[str, Any], path: str) -> list[Run]:
    all_runs = paragraph.runs
    if not all_runs:
        raise _spec_error(path, "cannot attach a comment to a paragraph with no runs")
    if "run" in c_spec and "runs" in c_spec:
        raise _spec_error(path, "specify at most one of 'run' or 'runs'")
    if "run" in c_spec and c_spec["run"] is not None:
        r_idx = _require_int(c_spec["run"], f"{path}.run", minimum=0)
        if r_idx >= len(all_runs):
            raise _spec_error(
                f"{path}.run",
                f"run index {r_idx} out of range (paragraph has {len(all_runs)} runs)",
            )
        return [all_runs[r_idx]]
    if "runs" in c_spec and c_spec["runs"] is not None:
        indices = _require_list(c_spec["runs"], f"{path}.runs")
        if not indices:
            raise _spec_error(f"{path}.runs", "runs index list must not be empty")
        selected: list[Run] = []
        for idx, raw_r in enumerate(indices):
            r_idx = _require_int(raw_r, f"{path}.runs[{idx}]", minimum=0)
            if r_idx >= len(all_runs):
                raise _spec_error(
                    f"{path}.runs[{idx}]",
                    f"run index {r_idx} out of range (paragraph has {len(all_runs)} runs)",
                )
            selected.append(all_runs[r_idx])
        return selected
    return all_runs


def _add_comment_on_runs(
    doc: DocumentObject,
    runs: list[Run],
    c_spec: Mapping[str, Any],
    path: str,
    *,
    ctx: _Context,
) -> None:
    if "text" not in c_spec:
        raise _spec_error(path, "comment is missing required 'text' key")
    text = ctx.render_str(_require_str(c_spec["text"], f"{path}.text"), f"{path}.text")
    author = (
        ctx.render_str(_require_str(c_spec["author"], f"{path}.author"), f"{path}.author")
        if "author" in c_spec and c_spec["author"] is not None
        else ""
    )
    initials = (
        ctx.render_str(_require_str(c_spec["initials"], f"{path}.initials"), f"{path}.initials")
        if "initials" in c_spec and c_spec["initials"] is not None
        else ""
    )
    doc.add_comment(runs, text=text, author=author, initials=initials)


def _apply_pagination_defaults(doc: DocumentObject, raw: Any) -> None:
    if isinstance(raw, bool):
        if raw:
            doc.apply_pagination_defaults()
        return
    cfg = _require_mapping(raw, "pagination_defaults")
    _reject_unknown_keys(cfg, _VALID_PAGINATION_DEFAULT_KEYS, "pagination_defaults")
    widow_control = (
        _require_bool(cfg["widow_control"], "pagination_defaults.widow_control")
        if "widow_control" in cfg and cfg["widow_control"] is not None
        else True
    )
    keep_headings = (
        _require_bool(
            cfg["keep_headings_with_next"], "pagination_defaults.keep_headings_with_next"
        )
        if "keep_headings_with_next" in cfg and cfg["keep_headings_with_next"] is not None
        else True
    )
    keep_rows = (
        _require_bool(
            cfg["keep_table_rows_together"], "pagination_defaults.keep_table_rows_together"
        )
        if "keep_table_rows_together" in cfg and cfg["keep_table_rows_together"] is not None
        else False
    )
    doc.apply_pagination_defaults(
        widow_control=widow_control,
        keep_headings_with_next=keep_headings,
        keep_table_rows_together=keep_rows,
    )
