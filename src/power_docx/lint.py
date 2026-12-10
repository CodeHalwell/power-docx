"""Document linter and safe auto-fixer (`document.lint()` / `document.tidy()`).

Detects structural, geometric, style, and pagination problems in Word
documents without mutating XML, and renders reports as human-readable text,
JSON, or SARIF 2.1.0 for coding agents and CI pipelines.

Issue types:

* :class:`TableTooWide` — a table's total width exceeds its section's text
  column width.
* :class:`ImageTooWide` — an inline image exceeds its container width (the
  section text column, or the enclosing table cell's width when set).
* :class:`EmptyHeading` — a heading paragraph contains no visible text or
  drawings.
* :class:`UndefinedStyle` — a paragraph, run, or table references a ``styleId``
  that is missing from ``styles.xml`` or has a mismatched style type.
* :class:`OrphanHeading` — a heading lacks effective ``keep_with_next=True`` or
  sits trailing at the end of a section with no following content.
* :class:`WidowLine` — a body paragraph has widow/orphan control explicitly
  disabled (effective ``widow_control is False``).
* :class:`InconsistentBaseStyle` — a style definition in ``styles.xml`` has a
  missing ``basedOn`` target, a cross-type ``basedOn`` target, a ``basedOn``
  inheritance cycle, or a custom paragraph style with no ``basedOn`` parent.

Typical usage::

    report = doc.lint()
    if report.has_errors:
        print(report.summary())
        fixes = doc.tidy()
"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from dataclasses import fields as dataclass_fields
from enum import Enum
from typing import TYPE_CHECKING, Sequence, cast

from power_docx.enum.style import WD_STYLE_TYPE
from power_docx.opc.constants import RELATIONSHIP_TYPE as RT
from power_docx.oxml.ns import qn
from power_docx.shape import InlineShape
from power_docx.shared import Emu, Length, Twips
from power_docx.table import Table
from power_docx.text.paragraph import Paragraph

if TYPE_CHECKING:
    from power_docx.document import Document
    from power_docx.oxml.shape import CT_Inline
    from power_docx.oxml.styles import CT_Style, CT_Styles
    from power_docx.oxml.text.parfmt import CT_PPr
    from power_docx.parts.styles import StylesPart

__all__ = [
    "DEFAULT_WIDTH_TOLERANCE",
    "DocumentLintReport",
    "EmptyHeading",
    "ImageTooWide",
    "InconsistentBaseStyle",
    "LintIssue",
    "LintSeverity",
    "OrphanHeading",
    "TableTooWide",
    "UndefinedStyle",
    "WidowLine",
    "lint_document",
    "lint_report_to_sarif",
    "tidy_document",
]

# 20 twips == 1 pt: absorbs sub-point metric/twip quantization without hiding real overflow.
DEFAULT_WIDTH_TOLERANCE: Emu = Emu(Twips(20))

_SARIF_SCHEMA = "https://json.schemastore.org/sarif-2.1.0.json"
_SARIF_VERSION = "2.1.0"
_SARIF_TOOL_NAME = "power-docx"
_SARIF_INFO_URI = "https://github.com/CodeHalwell/power-docx"

_HEADING_STYLE_RE = re.compile(r"^(heading\s*[1-9]|title|subtitle)$", re.IGNORECASE)

# Built-in Word latent styles that Word and power-docx emit directly (e.g.
# CommentReference from Document.add_comment) without materializing <w:style>.
_IMPLICIT_BUILTIN_STYLE_IDS: dict[WD_STYLE_TYPE, frozenset[str]] = {
    WD_STYLE_TYPE.CHARACTER: frozenset(
        {
            "CommentReference",
            "EndnoteReference",
            "FollowedHyperlink",
            "FootnoteReference",
            "Hyperlink",
            "LineNumber",
            "PageNumber",
        }
    ),
    WD_STYLE_TYPE.PARAGRAPH: frozenset({"CommentText", "CommentSubject"}),
    WD_STYLE_TYPE.TABLE: frozenset({"TableNormal"}),
}

_RULE_DESCRIPTIONS: dict[str, str] = {
    "TableTooWide": "Table total width exceeds its section text column width.",
    "ImageTooWide": "Inline image width exceeds its text column or table cell width.",
    "EmptyHeading": "Heading paragraph contains no visible text or inline media.",
    "UndefinedStyle": (
        "Paragraph, run, or table references a style missing or mismatched in styles."
    ),
    "OrphanHeading": "Heading lacks keep_with_next or trails at the end of a section.",
    "WidowLine": "Body paragraph has widow/orphan protection explicitly disabled.",
    "InconsistentBaseStyle": "Style definition has a broken, mismatched, cyclic, or absent base.",
}


class LintSeverity(str, Enum):
    """Severity of a :class:`LintIssue`."""

    ERROR = "error"
    WARNING = "warning"
    INFO = "info"


_SEVERITY_RANK: dict[LintSeverity, int] = {
    LintSeverity.INFO: 0,
    LintSeverity.WARNING: 1,
    LintSeverity.ERROR: 2,
}

_SARIF_LEVEL: dict[LintSeverity, str] = {
    LintSeverity.ERROR: "error",
    LintSeverity.WARNING: "warning",
    LintSeverity.INFO: "note",
}


@dataclass
class LintIssue:
    """Base class for a single linting issue detected in a Word document."""

    severity: LintSeverity
    code: str
    message: str
    section_index: int | None = None
    location: str = ""

    def __str__(self) -> str:
        loc = f" ({self.location})" if self.location else ""
        return f"[{self.severity.value.upper()}] {self.code}{loc}: {self.message}"

    def apply_safe_fix(self) -> str | None:
        """Apply a safe automatic fix for this issue, or return ``None`` if manual."""
        return None

    def to_dict(self) -> dict[str, object]:
        """Return a JSON-serializable dictionary describing this issue."""
        skip = {"severity", "code", "message", "section_index", "location"}
        payload: dict[str, object] = {
            "code": self.code,
            "severity": self.severity.value,
            "message": self.message,
            "section_index": self.section_index,
            "location": self.location,
        }
        for f in dataclass_fields(self):
            if f.name in skip or f.name.startswith("_"):
                continue
            value: object = getattr(self, f.name)
            payload[f.name] = (
                list(cast("tuple[object, ...]", value)) if isinstance(value, tuple) else value
            )
        return payload


@dataclass
class TableTooWide(LintIssue):
    """A table's total width exceeds its section's usable text column."""

    table_index: int = 0
    table_width_pt: float = 0.0
    content_width_pt: float = 0.0
    overflow_pt: float = 0.0
    _table: Table | None = field(default=None, repr=False, compare=False)
    _max_width: Emu | None = field(default=None, repr=False, compare=False)

    def apply_safe_fix(self) -> str | None:
        if self._table is None or self._max_width is None:
            return None
        self._table.fit_to_width(self._max_width)
        return (
            f"Clamped table {self.table_index} in section {self.section_index} "
            f"from {self.table_width_pt:.1f}pt to {self.content_width_pt:.1f}pt."
        )


@dataclass
class ImageTooWide(LintIssue):
    """An inline image exceeds its container's usable width."""

    image_index: int = 0
    paragraph_index: int | None = None
    image_width_pt: float = 0.0
    max_width_pt: float = 0.0
    overflow_pt: float = 0.0
    _shape: InlineShape | None = field(default=None, repr=False, compare=False)
    _max_width: Emu | None = field(default=None, repr=False, compare=False)

    def apply_safe_fix(self) -> str | None:
        if self._shape is None or self._max_width is None:
            return None
        self._shape.fit_to(max_width=self._max_width)
        return (
            f"Clamped image {self.image_index} ({self.location}) "
            f"from {self.image_width_pt:.1f}pt to {self.max_width_pt:.1f}pt."
        )


@dataclass
class EmptyHeading(LintIssue):
    """A heading paragraph contains no visible text or drawings."""

    paragraph_index: int = 0
    style_name: str = ""
    _paragraph: Paragraph | None = field(default=None, repr=False, compare=False)


@dataclass
class UndefinedStyle(LintIssue):
    """A paragraph, run, or table references a style not defined (or wrong type)."""

    style_id: str = ""
    expected_type: str = ""
    target_index: int = 0


@dataclass
class OrphanHeading(LintIssue):
    """A heading lacks effective ``keep_with_next=True`` or trails a section."""

    paragraph_index: int = 0
    heading_text: str = ""
    reason: str = "missing_keep_with_next"
    estimated_page: int | None = None
    _paragraph: Paragraph | None = field(default=None, repr=False, compare=False)

    def apply_safe_fix(self) -> str | None:
        if self.reason != "missing_keep_with_next" or self._paragraph is None:
            return None
        self._paragraph.paragraph_format.keep_with_next = True
        return f"Set keep_with_next=True on heading paragraph {self.paragraph_index}."


@dataclass
class WidowLine(LintIssue):
    """A body paragraph has widow/orphan control explicitly disabled."""

    paragraph_index: int = 0
    reason: str = "widow_control_disabled"
    estimated_page: int | None = None
    _paragraph: Paragraph | None = field(default=None, repr=False, compare=False)

    def apply_safe_fix(self) -> str | None:
        if self.reason != "widow_control_disabled" or self._paragraph is None:
            return None
        self._paragraph.paragraph_format.widow_control = True
        return f"Set widow_control=True on paragraph {self.paragraph_index}."


@dataclass
class InconsistentBaseStyle(LintIssue):
    """A style has a broken, mismatched, cyclic, or missing ``basedOn`` reference."""

    style_id: str = ""
    style_name: str = ""
    base_style_id: str | None = None
    reason: str = "missing_target"


def _empty_issues() -> list[LintIssue]:
    return []


@dataclass
class DocumentLintReport:
    """Collection of :class:`LintIssue` instances returned by :meth:`Document.lint`."""

    issues: list[LintIssue] = field(default_factory=_empty_issues)

    @property
    def errors(self) -> list[LintIssue]:
        """All error-severity issues."""
        return [i for i in self.issues if i.severity == LintSeverity.ERROR]

    @property
    def warnings(self) -> list[LintIssue]:
        """All warning-severity issues."""
        return [i for i in self.issues if i.severity == LintSeverity.WARNING]

    @property
    def infos(self) -> list[LintIssue]:
        """All info-severity issues."""
        return [i for i in self.issues if i.severity == LintSeverity.INFO]

    @property
    def has_errors(self) -> bool:
        """True when at least one error-severity issue was found."""
        return any(i.severity == LintSeverity.ERROR for i in self.issues)

    @property
    def has_warnings(self) -> bool:
        """True when at least one warning-severity issue was found."""
        return any(i.severity == LintSeverity.WARNING for i in self.issues)

    @property
    def is_clean(self) -> bool:
        """True when zero issues were reported."""
        return not self.issues

    def filter(self, min_severity: LintSeverity | str = LintSeverity.INFO) -> DocumentLintReport:
        """Return a new report keeping only issues at or above *min_severity*."""
        sev = (
            min_severity
            if isinstance(min_severity, LintSeverity)
            else LintSeverity(min_severity.lower())
        )
        threshold = _SEVERITY_RANK[sev]
        return DocumentLintReport(
            issues=[i for i in self.issues if _SEVERITY_RANK[i.severity] >= threshold]
        )

    def summary(self) -> str:
        """Return a concise human-readable summary of all issues."""
        if not self.issues:
            return "No issues found."
        counts = self._counts()
        header = (
            f"Found {len(self.issues)} issue(s) "
            f"({counts['error']} error(s), {counts['warning']} warning(s), {counts['info']} info)."
        )
        lines = [header, *[f"  - {issue}" for issue in self.issues]]
        return "\n".join(lines)

    def to_dict(self) -> dict[str, object]:
        """Return a JSON-serializable dict representation of this report."""
        return {
            "clean": self.is_clean,
            "counts": self._counts(),
            "issues": [issue.to_dict() for issue in self.issues],
        }

    def to_json(self, *, indent: int | None = 2) -> str:
        """Serialize this report to a JSON string."""
        return json.dumps(self.to_dict(), indent=indent)

    def to_sarif(self, *, artifact_uri: str | None = None) -> dict[str, object]:
        """Return a SARIF 2.1.0 dict suitable for CI / GitHub code-scanning upload."""
        return lint_report_to_sarif(self, artifact_uri=artifact_uri)

    def auto_fix(self) -> list[str]:
        """Apply safe, non-destructive fixes for issues in this report.

        Safe fixes applied:

        * :class:`TableTooWide` — scales table columns proportionally to fit
          the section's text column via :meth:`Table.fit_to_width`.
        * :class:`ImageTooWide` — scales oversized inline images down
          proportionally via :meth:`InlineShape.fit_to`.
        * :class:`OrphanHeading` (``missing_keep_with_next``) — sets
          ``paragraph_format.keep_with_next = True``.
        * :class:`WidowLine` (``widow_control_disabled``) — sets
          ``paragraph_format.widow_control = True``.

        Returns a list of human-readable descriptions of the fixes applied.
        """
        fixes: list[str] = []
        for issue in self.issues:
            fix = issue.apply_safe_fix()
            if fix is not None:
                fixes.append(fix)
        return fixes

    def _counts(self) -> dict[str, int]:
        return {
            "error": len(self.errors),
            "warning": len(self.warnings),
            "info": len(self.infos),
        }


def lint_report_to_sarif(
    report: DocumentLintReport | Sequence[tuple[str | None, DocumentLintReport]],
    *,
    artifact_uri: str | None = None,
) -> dict[str, object]:
    """Convert one or more :class:`DocumentLintReport` objects to SARIF 2.1.0.

    Pass either a single :class:`DocumentLintReport` (optionally with
    *artifact_uri*) or a sequence of ``(artifact_uri, report)`` pairs when
    aggregating multiple documents in one SARIF run.
    """
    from power_docx import __version__

    grouped: list[tuple[str | None, DocumentLintReport]] = (
        [(artifact_uri, report)] if isinstance(report, DocumentLintReport) else list(report)
    )

    seen_rules: dict[str, dict[str, object]] = {}
    results: list[dict[str, object]] = []

    for uri, rep in grouped:
        for issue in rep.issues:
            if issue.code not in seen_rules:
                seen_rules[issue.code] = {
                    "id": issue.code,
                    "shortDescription": {
                        "text": _RULE_DESCRIPTIONS.get(issue.code, issue.code),
                    },
                    "defaultConfiguration": {
                        "level": _SARIF_LEVEL[issue.severity],
                    },
                }

            loc_entry: dict[str, object] = {}
            if uri is not None:
                loc_entry["physicalLocation"] = {
                    "artifactLocation": {"uri": uri},
                }
            if issue.location:
                loc_entry["logicalLocations"] = [
                    {
                        "name": issue.location,
                        "fullyQualifiedName": issue.location,
                        "kind": "element",
                    }
                ]

            result: dict[str, object] = {
                "ruleId": issue.code,
                "level": _SARIF_LEVEL[issue.severity],
                "message": {"text": issue.message},
                "properties": issue.to_dict(),
            }
            if loc_entry:
                result["locations"] = [loc_entry]
            results.append(result)

    return {
        "$schema": _SARIF_SCHEMA,
        "version": _SARIF_VERSION,
        "runs": [
            {
                "tool": {
                    "driver": {
                        "name": _SARIF_TOOL_NAME,
                        "version": __version__,
                        "informationUri": _SARIF_INFO_URI,
                        "rules": list(seen_rules.values()),
                    }
                },
                "results": results,
            }
        ],
    }


def lint_document(
    document: Document,
    *,
    tol: int | Length | None = None,
) -> DocumentLintReport:
    """Run all document-level lint checks on *document* without mutating XML."""
    tolerance = Emu(int(tol)) if tol is not None else DEFAULT_WIDTH_TOLERANCE
    issues: list[LintIssue] = []

    styles_by_id = _read_styles_map(document)
    issues.extend(_check_style_definitions(styles_by_id))

    global_para_idx = 0
    global_table_idx = 0
    global_image_idx = 0

    for sec_idx, section in enumerate(document.sections):
        col_width = section.content_width
        blocks = list(section.iter_inner_content())

        # Track non-empty block positions in this section to detect trailing headings.
        last_nonempty_block_pos = -1
        for pos, block in enumerate(blocks):
            if isinstance(block, Table) or _paragraph_has_content(block):
                last_nonempty_block_pos = pos

        for pos, block in enumerate(blocks):
            if isinstance(block, Paragraph):
                global_image_idx = _check_paragraph(
                    paragraph=block,
                    para_idx=global_para_idx,
                    sec_idx=sec_idx,
                    col_width=col_width,
                    tolerance=tolerance,
                    styles_by_id=styles_by_id,
                    is_last_nonempty=(pos == last_nonempty_block_pos),
                    image_idx=global_image_idx,
                    issues=issues,
                )
                global_para_idx += 1
            else:
                global_image_idx = _check_table(
                    table=block,
                    table_idx=global_table_idx,
                    sec_idx=sec_idx,
                    col_width=col_width,
                    tolerance=tolerance,
                    styles_by_id=styles_by_id,
                    image_idx=global_image_idx,
                    issues=issues,
                )
                global_table_idx += 1

    _enrich_pagination_issues(document, issues)
    return DocumentLintReport(issues=issues)


def _enrich_pagination_issues(document: Document, issues: list[LintIssue]) -> None:
    """Annotate OrphanHeading and WidowLine issues using Phase 4 page estimation (read-only)."""
    pagination_issues = [i for i in issues if isinstance(i, (OrphanHeading, WidowLine))]
    if not pagination_issues:
        return

    from power_docx.text.measurement import BlockPlacement, estimate_document_pages

    page_est = estimate_document_pages(document, strict=False, warn=False)
    placements = page_est.placements
    para_to_pos: dict[int, int] = {
        p.item_index: idx for idx, p in enumerate(placements) if p.kind == "paragraph"
    }

    for issue in pagination_issues:
        pos = para_to_pos.get(issue.paragraph_index)
        if pos is None:
            continue
        placement: BlockPlacement = placements[pos]
        if isinstance(issue, OrphanHeading):
            if issue.reason == "trailing":
                issue.estimated_page = placement.end_page
            else:
                # Find the next non-empty block in the same section.
                next_blk: BlockPlacement | None = None
                for candidate in placements[pos + 1 :]:
                    if candidate.section_index != placement.section_index:
                        break
                    if candidate.line_count > 0 or candidate.kind == "table":
                        next_blk = candidate
                        break
                if next_blk is not None and placement.end_page < next_blk.start_page:
                    issue.estimated_page = placement.end_page
                    issue.message = (
                        f"{issue.message} "
                        f"(estimated orphaned at bottom of page {placement.end_page})"
                    )
        else:
            if placement.split_across_pages and (
                placement.lines_on_start_page == 1 or placement.lines_on_end_page == 1
            ):
                issue.estimated_page = (
                    placement.end_page if placement.lines_on_end_page == 1 else placement.start_page
                )
                issue.message = (
                    f"{issue.message} "
                    f"(estimated 1-line split across pages "
                    f"{placement.start_page}-{placement.end_page})"
                )


def tidy_document(
    document: Document,
    *,
    tol: int | Length | None = None,
) -> list[str]:
    """Lint *document* and apply safe automatic fixes in one call.

    Returns the list of human-readable descriptions of all fixes applied.
    """
    report = lint_document(document, tol=tol)
    return report.auto_fix()


# ------------------------------------------------------------------ internals


def _read_styles_map(document: Document) -> dict[str, CT_Style]:
    """Return ``{styleId: CT_Style}`` from the styles part without creating one."""
    try:
        styles_part = cast("StylesPart", document.part.part_related_by(RT.STYLES))
    except KeyError:
        return {}
    styles_elm = cast("CT_Styles", styles_part.element)
    style_list = cast("list[CT_Style]", styles_elm.findall(qn("w:style")))
    result: dict[str, CT_Style] = {}
    for style_elm in style_list:
        sid = style_elm.styleId
        if sid:
            result[sid] = style_elm
    return result


def _style_name(style_elm: CT_Style) -> str:
    name_elm = style_elm.find(qn("w:name"))
    if name_elm is not None:
        val = name_elm.get(qn("w:val"))
        if val:
            return val
    return style_elm.styleId or ""


def _style_type(style_elm: CT_Style) -> WD_STYLE_TYPE:
    return style_elm.type if style_elm.type is not None else WD_STYLE_TYPE.PARAGRAPH


def _based_on_id(style_elm: CT_Style) -> str | None:
    based_on = style_elm.find(qn("w:basedOn"))
    if based_on is None:
        return None
    val = based_on.get(qn("w:val"))
    return val if val else None


def _style_ppr(style_elm: CT_Style) -> CT_PPr | None:
    ppr = style_elm.find(qn("w:pPr"))
    return cast("CT_PPr | None", ppr)


def _check_style_definitions(styles_by_id: dict[str, CT_Style]) -> list[LintIssue]:
    issues: list[LintIssue] = []
    for style_id, style_elm in styles_by_id.items():
        name = _style_name(style_elm)
        stype = _style_type(style_elm)
        base_id = _based_on_id(style_elm)

        if base_id is None:
            if style_elm.customStyle and stype == WD_STYLE_TYPE.PARAGRAPH:
                issues.append(
                    InconsistentBaseStyle(
                        severity=LintSeverity.WARNING,
                        code="InconsistentBaseStyle",
                        message=(
                            f"Custom paragraph style '{name}' ({style_id}) has no base_style; "
                            "set base_style (e.g. 'Normal') so typography inherits consistently."
                        ),
                        location=f"styles:{style_id}",
                        style_id=style_id,
                        style_name=name,
                        base_style_id=None,
                        reason="missing_base_style",
                    )
                )
            continue

        target = styles_by_id.get(base_id)
        if target is None:
            issues.append(
                InconsistentBaseStyle(
                    severity=LintSeverity.ERROR,
                    code="InconsistentBaseStyle",
                    message=(
                        f"Style '{name}' ({style_id}) is basedOn '{base_id}', "
                        "which is not defined in styles.xml."
                    ),
                    location=f"styles:{style_id}",
                    style_id=style_id,
                    style_name=name,
                    base_style_id=base_id,
                    reason="missing_target",
                )
            )
            continue

        target_type = _style_type(target)
        if target_type != stype:
            issues.append(
                InconsistentBaseStyle(
                    severity=LintSeverity.ERROR,
                    code="InconsistentBaseStyle",
                    message=(
                        f"Style '{name}' ({style_id}, {stype.name.lower()}) is basedOn "
                        f"'{base_id}' ({target_type.name.lower()}); style types must match."
                    ),
                    location=f"styles:{style_id}",
                    style_id=style_id,
                    style_name=name,
                    base_style_id=base_id,
                    reason="type_mismatch",
                )
            )
            continue

        if _has_based_on_cycle(style_id, styles_by_id):
            issues.append(
                InconsistentBaseStyle(
                    severity=LintSeverity.ERROR,
                    code="InconsistentBaseStyle",
                    message=(
                        f"Style '{name}' ({style_id}) participates in a circular basedOn chain."
                    ),
                    location=f"styles:{style_id}",
                    style_id=style_id,
                    style_name=name,
                    base_style_id=base_id,
                    reason="cycle",
                )
            )

    return issues


def _has_based_on_cycle(start_id: str, styles_by_id: dict[str, CT_Style]) -> bool:
    visited: set[str] = {start_id}
    current = styles_by_id.get(start_id)
    while current is not None:
        next_id = _based_on_id(current)
        if next_id is None:
            return False
        if next_id in visited:
            return True
        visited.add(next_id)
        current = styles_by_id.get(next_id)
    return False


def _paragraph_has_drawing(paragraph: Paragraph) -> bool:
    return bool(paragraph._p.xpath(".//w:drawing"))  # pyright: ignore[reportPrivateUsage]


def _paragraph_has_content(paragraph: Paragraph) -> bool:
    return bool(paragraph.text.strip()) or _paragraph_has_drawing(paragraph)


def _is_heading_paragraph(
    paragraph: Paragraph, styles_by_id: dict[str, CT_Style]
) -> tuple[bool, str]:
    p_elm = paragraph._p  # pyright: ignore[reportPrivateUsage]
    # Direct outlineLvl on paragraph pPr marks a heading in WML
    if p_elm.pPr is not None and p_elm.pPr.find(qn("w:outlineLvl")) is not None:
        return True, p_elm.style or "Heading"

    style_id = p_elm.style
    if not style_id:
        return False, ""

    visited: set[str] = set()
    cur_id: str | None = style_id
    first_name = style_id
    while cur_id and cur_id not in visited:
        visited.add(cur_id)
        style_elm = styles_by_id.get(cur_id)
        if style_elm is None:
            if _HEADING_STYLE_RE.match(cur_id):
                return True, first_name
            return False, ""
        name = _style_name(style_elm)
        if cur_id == style_id:
            first_name = name
        if _HEADING_STYLE_RE.match(name) or _HEADING_STYLE_RE.match(cur_id):
            return True, first_name
        ppr = _style_ppr(style_elm)
        if ppr is not None and ppr.find(qn("w:outlineLvl")) is not None:
            return True, first_name
        cur_id = _based_on_id(style_elm)
    return False, ""


def _effective_ppr_bool(
    paragraph: Paragraph,
    attr_name: str,
    styles_by_id: dict[str, CT_Style],
) -> bool | None:
    """Resolve tri-state paragraph property (e.g. keep_with_next, widow_control) read-only."""
    p_elm = paragraph._p  # pyright: ignore[reportPrivateUsage]
    pPr = p_elm.pPr
    if pPr is not None:
        direct = cast("bool | None", getattr(pPr, attr_name, None))
        if direct is not None:
            return direct

    cur_id: str | None = p_elm.style or _default_paragraph_style_id(styles_by_id)
    visited: set[str] = set()
    while cur_id and cur_id not in visited:
        visited.add(cur_id)
        style_elm = styles_by_id.get(cur_id)
        if style_elm is None:
            break
        ppr = _style_ppr(style_elm)
        if ppr is not None:
            inherited = cast("bool | None", getattr(ppr, attr_name, None))
            if inherited is not None:
                return inherited
        cur_id = _based_on_id(style_elm)
    return None


def _default_paragraph_style_id(styles_by_id: dict[str, CT_Style]) -> str | None:
    for sid, style_elm in styles_by_id.items():
        if _style_type(style_elm) == WD_STYLE_TYPE.PARAGRAPH and style_elm.default:
            return sid
    return "Normal" if "Normal" in styles_by_id else None


def _check_style_ref(
    style_id: str | None,
    expected_type: WD_STYLE_TYPE,
    styles_by_id: dict[str, CT_Style],
    *,
    sec_idx: int,
    location: str,
    target_index: int,
    issues: list[LintIssue],
) -> None:
    if not style_id:
        return
    style_elm = styles_by_id.get(style_id)
    expected_label = expected_type.name.lower()
    if style_elm is None:
        if style_id in _IMPLICIT_BUILTIN_STYLE_IDS.get(expected_type, frozenset()):
            return
        issues.append(
            UndefinedStyle(
                severity=LintSeverity.ERROR,
                code="UndefinedStyle",
                message=(
                    f"Referenced {expected_label} style '{style_id}' is not defined in styles.xml."
                ),
                section_index=sec_idx,
                location=location,
                style_id=style_id,
                expected_type=expected_label,
                target_index=target_index,
            )
        )
        return
    actual_type = _style_type(style_elm)
    if actual_type != expected_type:
        issues.append(
            UndefinedStyle(
                severity=LintSeverity.ERROR,
                code="UndefinedStyle",
                message=(
                    f"Referenced style '{style_id}' has type {actual_type.name.lower()}, "
                    f"expected {expected_label}."
                ),
                section_index=sec_idx,
                location=location,
                style_id=style_id,
                expected_type=expected_label,
                target_index=target_index,
            )
        )


def _check_inline_images_in_paragraph(
    paragraph: Paragraph,
    *,
    sec_idx: int,
    para_idx: int | None,
    max_width: Emu,
    tolerance: Emu,
    location_prefix: str,
    image_idx: int,
    issues: list[LintIssue],
) -> int:
    p_elm = paragraph._p  # pyright: ignore[reportPrivateUsage]
    inlines = cast("list[CT_Inline]", p_elm.xpath(".//w:drawing/wp:inline"))
    for inline in inlines:
        shape = InlineShape(inline)
        shape_w = int(shape.width)
        if shape_w > int(max_width) + int(tolerance):
            img_pt = round(Emu(shape_w).pt, 1)
            max_pt = round(max_width.pt, 1)
            over_pt = round(Emu(shape_w - int(max_width)).pt, 1)
            issues.append(
                ImageTooWide(
                    severity=LintSeverity.ERROR,
                    code="ImageTooWide",
                    message=(
                        f"Inline image is {img_pt:.1f}pt wide, exceeding available width "
                        f"{max_pt:.1f}pt by {over_pt:.1f}pt."
                    ),
                    section_index=sec_idx,
                    location=f"{location_prefix}, image {image_idx}",
                    image_index=image_idx,
                    paragraph_index=para_idx,
                    image_width_pt=img_pt,
                    max_width_pt=max_pt,
                    overflow_pt=over_pt,
                    _shape=shape,
                    _max_width=max_width,
                )
            )
        image_idx += 1
    return image_idx


def _check_paragraph(
    *,
    paragraph: Paragraph,
    para_idx: int,
    sec_idx: int,
    col_width: Emu,
    tolerance: Emu,
    styles_by_id: dict[str, CT_Style],
    is_last_nonempty: bool,
    image_idx: int,
    issues: list[LintIssue],
) -> int:
    loc = f"section {sec_idx}, paragraph {para_idx}"
    p_elm = paragraph._p  # pyright: ignore[reportPrivateUsage]

    # 1. Paragraph & run style references
    _check_style_ref(
        p_elm.style,
        WD_STYLE_TYPE.PARAGRAPH,
        styles_by_id,
        sec_idx=sec_idx,
        location=loc,
        target_index=para_idx,
        issues=issues,
    )
    for run_idx, r_elm in enumerate(p_elm.r_lst):
        _check_style_ref(
            r_elm.style,
            WD_STYLE_TYPE.CHARACTER,
            styles_by_id,
            sec_idx=sec_idx,
            location=f"{loc}, run {run_idx}",
            target_index=para_idx,
            issues=issues,
        )

    # 2. Inline images inside paragraph
    image_idx = _check_inline_images_in_paragraph(
        paragraph,
        sec_idx=sec_idx,
        para_idx=para_idx,
        max_width=col_width,
        tolerance=tolerance,
        location_prefix=loc,
        image_idx=image_idx,
        issues=issues,
    )

    # 3. Heading checks (EmptyHeading / OrphanHeading) & body WidowLine check
    is_heading, heading_style = _is_heading_paragraph(paragraph, styles_by_id)
    text = paragraph.text.strip()
    has_drawing = _paragraph_has_drawing(paragraph)

    if is_heading:
        if not text and not has_drawing:
            issues.append(
                EmptyHeading(
                    severity=LintSeverity.WARNING,
                    code="EmptyHeading",
                    message=f"Heading paragraph (style '{heading_style}') is empty.",
                    section_index=sec_idx,
                    location=loc,
                    paragraph_index=para_idx,
                    style_name=heading_style,
                    _paragraph=paragraph,
                )
            )
        else:
            snippet = text if len(text) <= 40 else text[:37] + "..."
            keep_next = _effective_ppr_bool(paragraph, "keepNext_val", styles_by_id)
            if keep_next is not True:
                issues.append(
                    OrphanHeading(
                        severity=LintSeverity.WARNING,
                        code="OrphanHeading",
                        message=(
                            f"Heading '{snippet}' does not have keep_with_next enabled and may "
                            "be orphaned at the bottom of a page."
                        ),
                        section_index=sec_idx,
                        location=loc,
                        paragraph_index=para_idx,
                        heading_text=snippet,
                        reason="missing_keep_with_next",
                        _paragraph=paragraph,
                    )
                )
            if is_last_nonempty:
                issues.append(
                    OrphanHeading(
                        severity=LintSeverity.WARNING,
                        code="OrphanHeading",
                        message=(
                            f"Heading '{snippet}' is the last non-empty block in section "
                            f"{sec_idx} with no following body content."
                        ),
                        section_index=sec_idx,
                        location=loc,
                        paragraph_index=para_idx,
                        heading_text=snippet,
                        reason="trailing",
                        _paragraph=paragraph,
                    )
                )
    elif text:
        widow_ctrl = _effective_ppr_bool(paragraph, "widowControl_val", styles_by_id)
        if widow_ctrl is False:
            issues.append(
                WidowLine(
                    severity=LintSeverity.WARNING,
                    code="WidowLine",
                    message=(
                        "Body paragraph has widow_control explicitly disabled; single orphan or "
                        "widow lines may split across page boundaries."
                    ),
                    section_index=sec_idx,
                    location=loc,
                    paragraph_index=para_idx,
                    reason="widow_control_disabled",
                    _paragraph=paragraph,
                )
            )

    return image_idx


def _check_table(
    *,
    table: Table,
    table_idx: int,
    sec_idx: int,
    col_width: Emu,
    tolerance: Emu,
    styles_by_id: dict[str, CT_Style],
    image_idx: int,
    issues: list[LintIssue],
) -> int:
    loc = f"section {sec_idx}, table {table_idx}"
    tbl_elm = table._tbl  # pyright: ignore[reportPrivateUsage]

    # 1. Table style reference
    _check_style_ref(
        tbl_elm.tblStyle_val,
        WD_STYLE_TYPE.TABLE,
        styles_by_id,
        sec_idx=sec_idx,
        location=loc,
        target_index=table_idx,
        issues=issues,
    )

    # 2. Table total width vs section content width
    tbl_w = table.total_width
    if tbl_w is not None and int(tbl_w) > int(col_width) + int(tolerance):
        tbl_pt = round(Emu(int(tbl_w)).pt, 1)
        col_pt = round(col_width.pt, 1)
        over_pt = round(Emu(int(tbl_w) - int(col_width)).pt, 1)
        issues.append(
            TableTooWide(
                severity=LintSeverity.ERROR,
                code="TableTooWide",
                message=(
                    f"Table is {tbl_pt:.1f}pt wide, exceeding section {sec_idx} text column "
                    f"width {col_pt:.1f}pt by {over_pt:.1f}pt."
                ),
                section_index=sec_idx,
                location=loc,
                table_index=table_idx,
                table_width_pt=tbl_pt,
                content_width_pt=col_pt,
                overflow_pt=over_pt,
                _table=table,
                _max_width=col_width,
            )
        )

    # 3. Check cell styles and inline images inside physical table cells
    seen_tcs: set[int] = set()
    for row_idx, row in enumerate(table.rows):
        for col_idx, cell in enumerate(row.cells):
            tc_id = id(cell._tc)  # pyright: ignore[reportPrivateUsage]
            if tc_id in seen_tcs:
                continue
            seen_tcs.add(tc_id)
            cell_loc = f"{loc}, cell ({row_idx},{col_idx})"
            cell_max_w = (
                Emu(int(cell.width))
                if cell.width is not None and int(cell.width) > 0
                else col_width
            )
            for cell_p in cell.paragraphs:
                p_elm = cell_p._p  # pyright: ignore[reportPrivateUsage]
                _check_style_ref(
                    p_elm.style,
                    WD_STYLE_TYPE.PARAGRAPH,
                    styles_by_id,
                    sec_idx=sec_idx,
                    location=cell_loc,
                    target_index=table_idx,
                    issues=issues,
                )
                for r_elm in p_elm.r_lst:
                    _check_style_ref(
                        r_elm.style,
                        WD_STYLE_TYPE.CHARACTER,
                        styles_by_id,
                        sec_idx=sec_idx,
                        location=cell_loc,
                        target_index=table_idx,
                        issues=issues,
                    )
                image_idx = _check_inline_images_in_paragraph(
                    cell_p,
                    sec_idx=sec_idx,
                    para_idx=None,
                    max_width=cell_max_w,
                    tolerance=tolerance,
                    location_prefix=cell_loc,
                    image_idx=image_idx,
                    issues=issues,
                )

    return image_idx
