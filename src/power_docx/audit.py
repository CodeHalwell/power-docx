"""Whole-document read-only audit (`audit(document)` / `document.audit()`).

Combines :func:`~power_docx.lint.lint_document` with package-level checks so
coding agents and CI pipelines get a single complete health check in one call:

* ``lint_report`` / ``lint_issues`` — all issues from :meth:`Document.lint`.
* ``empty_sections`` — indices of sections with no non-empty paragraphs and no
  tables.
* ``broken_images`` — inline image relationships pointing to missing or
  unreadable image parts.
* ``font_warnings`` — font families referenced in runs or styles that are not
  in a conservative cross-platform / Office safe-list.
* ``size_warnings`` — embedded image parts larger than ``size_warn_bytes``
  (default 2 MB).

The audit is strictly read-only — it never mutates XML or creates missing
package parts.
"""

from __future__ import annotations

import json
from dataclasses import dataclass, field
from typing import TYPE_CHECKING, cast

from power_docx.lint import DocumentLintReport, LintIssue, lint_document
from power_docx.opc.constants import RELATIONSHIP_TYPE as RT
from power_docx.oxml.ns import qn
from power_docx.table import Table

if TYPE_CHECKING:
    from power_docx.document import Document
    from power_docx.parts.comments import CommentsPart
    from power_docx.parts.styles import StylesPart
    from power_docx.shared import Length

__all__ = ["AuditReport", "audit"]

DEFAULT_SIZE_WARN_BYTES = 2 * 1024 * 1024

_COMMON_FONTS = frozenset(
    name.lower()
    for name in (
        "Arial",
        "Calibri",
        "Calibri Light",
        "Cambria",
        "Comic Sans MS",
        "Consolas",
        "Courier",
        "Courier New",
        "DejaVu Sans",
        "DejaVu Serif",
        "DejaVu Sans Mono",
        "Garamond",
        "Georgia",
        "Helvetica",
        "Impact",
        "Inter",
        "Lato",
        "Liberation Sans",
        "Liberation Serif",
        "Liberation Mono",
        "Lucida Console",
        "Lucida Grande",
        "Noto Sans",
        "Noto Serif",
        "Open Sans",
        "Palatino",
        "Palatino Linotype",
        "Roboto",
        "Segoe UI",
        "Symbol",
        "Tahoma",
        "Times",
        "Times New Roman",
        "Trebuchet MS",
        "Verdana",
        "Webdings",
        "Wingdings",
        "Wingdings 2",
        "Wingdings 3",
    )
)


def _empty_int_list() -> list[int]:
    return []


def _empty_str_list() -> list[str]:
    return []


def _empty_size_warnings() -> list[tuple[str, int]]:
    return []


@dataclass
class AuditReport:
    """Structured whole-document health report returned by :func:`audit`."""

    lint_report: DocumentLintReport = field(default_factory=DocumentLintReport)
    section_count: int = 0
    paragraph_count: int = 0
    table_count: int = 0
    image_count: int = 0
    comment_count: int = 0
    empty_sections: list[int] = field(default_factory=_empty_int_list)
    broken_images: list[str] = field(default_factory=_empty_str_list)
    font_warnings: list[str] = field(default_factory=_empty_str_list)
    size_warnings: list[tuple[str, int]] = field(default_factory=_empty_size_warnings)

    @property
    def lint_issues(self) -> list[LintIssue]:
        """All lint issues from :attr:`lint_report`."""
        return self.lint_report.issues

    @property
    def has_errors(self) -> bool:
        """True when error-severity lint issues or broken images exist."""
        return self.lint_report.has_errors or bool(self.broken_images)

    @property
    def is_clean(self) -> bool:
        """True when zero lint issues, empty sections, broken images, or warnings exist."""
        return (
            self.lint_report.is_clean
            and not self.empty_sections
            and not self.broken_images
            and not self.font_warnings
            and not self.size_warnings
        )

    def markdown(self) -> str:
        """Render the audit report as concise GitHub-flavored Markdown."""
        lines = [
            (
                f"# Document audit — {self.section_count} section(s), "
                f"{self.paragraph_count} paragraph(s), {self.table_count} table(s), "
                f"{self.image_count} image(s)"
            )
        ]
        if self.is_clean:
            lines += ["", "**No issues found.**"]
            return "\n".join(lines)

        if self.lint_issues:
            lines += ["", "## Lint issues", ""]
            for issue in self.lint_issues:
                lines.append(f"- {issue}")

        if self.broken_images:
            lines += ["", "## Broken images", ""]
            for ref in self.broken_images:
                lines.append(f"- {ref}")

        if self.empty_sections:
            lines += ["", "## Empty sections", ""]
            for idx in self.empty_sections:
                lines.append(f"- Section {idx} has no visible paragraphs or tables.")

        if self.font_warnings:
            lines += ["", "## Font warnings", ""]
            for font_name in self.font_warnings:
                lines.append(f"- Non-standard font referenced: `{font_name}`")

        if self.size_warnings:
            lines += ["", "## Large images", ""]
            for partname, nbytes in self.size_warnings:
                mb = nbytes / (1024 * 1024)
                lines.append(f"- `{partname}` ({mb:.2f} MB)")

        return "\n".join(lines)

    def summary(self) -> str:
        """Human-readable summary (alias of :meth:`markdown`)."""
        return self.markdown()

    def to_dict(self) -> dict[str, object]:
        """Return a JSON-serializable dictionary representation of this audit."""
        return {
            "clean": self.is_clean,
            "has_errors": self.has_errors,
            "counts": {
                "sections": self.section_count,
                "paragraphs": self.paragraph_count,
                "tables": self.table_count,
                "images": self.image_count,
                "comments": self.comment_count,
            },
            "lint": self.lint_report.to_dict(),
            "empty_sections": list(self.empty_sections),
            "broken_images": list(self.broken_images),
            "font_warnings": list(self.font_warnings),
            "size_warnings": [
                {"partname": partname, "bytes": nbytes}
                for partname, nbytes in self.size_warnings
            ],
        }

    def to_json(self, *, indent: int | None = 2) -> str:
        """Serialize this audit report to a JSON string."""
        return json.dumps(self.to_dict(), indent=indent)


def audit(
    document: Document,
    *,
    size_warn_bytes: int = DEFAULT_SIZE_WARN_BYTES,
    tol: int | Length | None = None,
) -> AuditReport:
    """Run a single read-only whole-document audit of *document*."""
    lint_report = lint_document(document, tol=tol)

    sections = list(document.sections)
    empty_sections: list[int] = []
    for idx, section in enumerate(sections):
        has_content = False
        for block in section.iter_inner_content():
            if isinstance(block, Table):
                has_content = True
                break
            if block.text.strip() or block._p.xpath(  # pyright: ignore[reportPrivateUsage]
                ".//w:drawing"
            ):
                has_content = True
                break
        if not has_content:
            empty_sections.append(idx)

    broken_images, size_warnings, image_count = _audit_images(document, size_warn_bytes)
    font_warnings = _audit_fonts(document)
    comment_count = _count_comments_readonly(document)

    return AuditReport(
        lint_report=lint_report,
        section_count=len(sections),
        paragraph_count=len(document.paragraphs),
        table_count=len(document.tables),
        image_count=image_count,
        comment_count=comment_count,
        empty_sections=empty_sections,
        broken_images=broken_images,
        font_warnings=font_warnings,
        size_warnings=size_warnings,
    )


# ------------------------------------------------------------------ internals


def _count_comments_readonly(document: Document) -> int:
    try:
        comments_part = cast("CommentsPart", document.part.part_related_by(RT.COMMENTS))
    except KeyError:
        return 0
    return len(comments_part.comments)


def _audit_images(
    document: Document,
    size_warn_bytes: int,
) -> tuple[list[str], list[tuple[str, int]], int]:
    broken: list[str] = []
    size_warnings: list[tuple[str, int]] = []
    seen_parts: set[str] = set()

    # Check inline image relationships referenced from the document body
    blip_rids = cast(
        "list[str]",
        document._element.body.xpath(  # pyright: ignore[reportPrivateUsage]
            ".//w:drawing//a:blip/@r:embed"
        ),
    )
    rels = document.part.rels
    for rId in blip_rids:
        if rId not in rels:
            broken.append(f"Missing image relationship '{rId}'")
            continue
        rel = rels[rId]
        if rel.is_external:
            continue
        try:
            part = rel.target_part
            blob = part.blob
            partname = str(part.partname)
        except Exception as exc:
            broken.append(f"Unreadable image relationship '{rId}': {exc}")
            continue
        if not blob:
            broken.append(f"Empty image part '{partname}' ({rId})")
        elif len(blob) > size_warn_bytes and partname not in seen_parts:
            seen_parts.add(partname)
            size_warnings.append((partname, len(blob)))

    image_count = len(document.inline_shapes)
    return broken, size_warnings, image_count


def _audit_fonts(document: Document) -> list[str]:
    """Collect non-standard font names explicitly referenced in runs or used styles."""
    from power_docx.oxml.xmlchemy import BaseOxmlElement

    referenced: list[str] = []
    seen: set[str] = set()

    def _record(name: str | None) -> None:
        if not name:
            return
        cleaned = name.strip()
        if not cleaned:
            return
        low = cleaned.lower()
        if low in _COMMON_FONTS or low in seen:
            return
        seen.add(low)
        referenced.append(cleaned)

    # 1. Explicit run font overrides in document body
    body = document._element.body  # pyright: ignore[reportPrivateUsage]
    for rfonts in cast("list[BaseOxmlElement]", body.xpath(".//w:rPr/w:rFonts")):
        for attr in ("w:ascii", "w:hAnsi"):
            _record(rfonts.get(qn(attr)))

    # 2. Fonts declared on custom styles or styles actually used in the body
    used_style_ids = set(
        cast("list[str]", body.xpath(".//w:pStyle/@w:val | .//w:rStyle/@w:val"))
    )
    try:
        styles_part = cast("StylesPart", document.part.part_related_by(RT.STYLES))
    except KeyError:
        styles_part = None

    if styles_part is not None:
        for style_elm in styles_part.element.findall(qn("w:style")):
            sid = style_elm.get(qn("w:styleId")) or ""
            is_custom = style_elm.get(qn("w:customStyle")) in {"1", "true", "on"}
            is_default = style_elm.get(qn("w:default")) in {"1", "true", "on"}
            if sid not in used_style_ids and not is_custom and not is_default:
                continue
            rPr = style_elm.find(qn("w:rPr"))
            if rPr is None:
                continue
            rfonts = rPr.find(qn("w:rFonts"))
            if rfonts is None:
                continue
            for attr in ("w:ascii", "w:hAnsi"):
                _record(rfonts.get(qn(attr)))

    return referenced
