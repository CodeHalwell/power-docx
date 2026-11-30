"""Read-only OOXML schema, round-trip fidelity, and whole-document validation.

Validates any :class:`~power_docx.document.Document`, ``.docx`` path, or raw
package bytes against the bundled ECMA-376 WordprocessingML / DrawingML / OPC
XSD schemas (``src/power_docx/schemas/``), verifies save → reopen → save
round-trip fidelity, checks whole-document audit/lint health, and reports
missing native fonts.

Example::

    from power_docx import Document
    from power_docx.validation import assert_schema_valid, validate_document

    doc = Document()
    doc.add_heading("Validated Brief", level=1, keep_with_next=True)
    doc.add_paragraph("Body text.")

    report = validate_document(doc)
    assert report.is_valid
    assert_schema_valid(report_bytes)
"""

from __future__ import annotations

import io
import json
import os
import posixpath
import warnings
from collections import Counter
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import TYPE_CHECKING, Any, Union
from zipfile import ZipFile

from lxml import etree

from power_docx._schema import (
    assert_schema_valid,
    hardened_parser,
    iter_schema_violations,
    parse_xml,
    schema_validation_available,
)
from power_docx.audit import audit
from power_docx.exceptions import FontMetricsWarning

if TYPE_CHECKING:
    from power_docx.document import Document as DocumentObject

__all__ = [
    "ValidationReport",
    "assert_schema_valid",
    "document_bytes",
    "iter_schema_violations",
    "roundtrip_changes",
    "schema_validation_available",
    "validate_document",
]

ValidationSource = Union["DocumentObject", str, os.PathLike[str], bytes]

_CONTENT_TYPES = "[Content_Types].xml"
_PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

_CANONICAL_PARSER: Any = hardened_parser(remove_blank_text=True)


def _empty_violations() -> list[tuple[str, str]]:
    return []


def _empty_str_list() -> list[str]:
    return []


def _empty_dict() -> dict[str, Any]:
    return {}


@dataclass
class ValidationReport:
    """Structured result returned by :func:`validate_document`."""

    section_count: int = 0
    paragraph_count: int = 0
    table_count: int = 0
    schema_checked: bool = False
    roundtrip_checked: bool = False
    schema_violations: list[tuple[str, str]] = field(default_factory=_empty_violations)
    roundtrip_changed_parts: list[str] = field(default_factory=_empty_str_list)
    missing_fonts: list[str] = field(default_factory=_empty_str_list)
    audit: dict[str, Any] = field(default_factory=_empty_dict)
    errors: list[str] = field(default_factory=_empty_str_list)

    @property
    def has_errors(self) -> bool:
        """``True`` when any schema, round-trip, audit, or package error exists."""
        return bool(
            self.errors
            or self.schema_violations
            or self.roundtrip_changed_parts
            or self.audit.get("has_errors")
        )

    @property
    def is_valid(self) -> bool:
        """``True`` when no blocking validation errors exist."""
        return not self.has_errors

    def summary(self) -> str:
        """Return a concise human-readable summary of validation findings."""
        if self.is_valid:
            return (
                f"VALID ({self.section_count} section(s), {self.paragraph_count} paragraph(s), "
                f"{self.table_count} table(s))"
            )
        lines = ["INVALID:"]
        for err in self.errors:
            lines.append(f"  - error: {err}")
        for part, msg in self.schema_violations:
            lines.append(f"  - schema [{part}]: {msg}")
        for part in self.roundtrip_changed_parts:
            lines.append(f"  - roundtrip changed: {part}")
        if self.audit.get("has_errors"):
            lines.append("  - audit reported error-severity issues")
        return "\n".join(lines)

    def to_dict(self) -> dict[str, Any]:
        """Serialize this report to a JSON-friendly dictionary."""
        result = asdict(self)
        result["has_errors"] = self.has_errors
        result["is_valid"] = self.is_valid
        return result

    def to_json(self, *, indent: int | None = 2) -> str:
        """Serialize this report as JSON."""
        return json.dumps(self.to_dict(), indent=indent)


def document_bytes(source: ValidationSource) -> bytes:
    """Serialize *source* (``Document``, path, or ``bytes``) into raw ``.docx`` bytes."""
    if isinstance(source, bytes):
        return source
    if isinstance(source, (str, os.PathLike)):
        return Path(os.fspath(source)).read_bytes()
    buf = io.BytesIO()
    source.save(buf)
    return buf.getvalue()


def _parts(data: bytes) -> dict[str, bytes]:
    with ZipFile(io.BytesIO(data)) as pkg:
        return {name: pkg.read(name) for name in pkg.namelist()}


def _canonical(data: bytes) -> bytes:
    root = etree.fromstring(data, _CANONICAL_PARSER)
    entity_cls: Any = getattr(etree, "Entity", None)
    if entity_cls is not None and next(root.iter(entity_cls), None) is not None:
        raise ValueError("XML with entity references has no canonical form")
    return bytes(etree.tostring(root, method="c14n2"))


def _relationships(name: str, data: bytes) -> Counter[tuple[str | None, str | None, str, str]]:
    """Return order-free relationship multiset for ``.rels`` part *name*."""
    rels_dir = posixpath.dirname(name)
    owner_dir = posixpath.dirname(rels_dir)
    base = "/" + owner_dir if owner_dir else "/"
    relationships: Counter[tuple[str | None, str | None, str, str]] = Counter()
    for rel in parse_xml(data).iter(f"{{{_PKG_REL_NS}}}Relationship"):
        mode = rel.get("TargetMode") or "Internal"
        target = rel.get("Target") or ""
        if mode == "Internal":
            target = posixpath.normpath(posixpath.join(base, target))
        relationships[(rel.get("Id"), rel.get("Type"), target, mode)] += 1
    return relationships


def _content_types(parts: dict[str, bytes]) -> dict[str, str | None]:
    """Return resolved ``{part_name: content_type}`` from ``[Content_Types].xml``."""
    root = parse_xml(parts[_CONTENT_TYPES])
    defaults: dict[str, str | None] = {
        (e.get("Extension") or "").lower(): e.get("ContentType")
        for e in root.iter(f"{{{_CT_NS}}}Default")
    }
    overrides: dict[str, str | None] = {
        (e.get("PartName") or "").lower(): e.get("ContentType")
        for e in root.iter(f"{{{_CT_NS}}}Override")
    }
    resolved: dict[str, str | None] = {}
    for name in parts:
        if name == _CONTENT_TYPES or name.endswith("/"):
            continue
        content_type = overrides.get("/" + name.lower())
        if content_type is None:
            base = posixpath.basename(name)
            content_type = defaults.get(base.rsplit(".", 1)[1].lower() if "." in base else "")
        resolved[name] = content_type
    return resolved


def _same_part(name: str, a: bytes, b: bytes) -> bool:
    """Return ``True`` when package part *name* is semantically identical in both saves."""
    if a == b:
        return True
    try:
        if name.endswith(".rels"):
            return _relationships(name, a) == _relationships(name, b)
        if name.endswith(".xml"):
            return _canonical(a) == _canonical(b)
    except (etree.XMLSyntaxError, ValueError):
        pass
    return False


def roundtrip_changes(first: bytes, second: bytes) -> list[str]:
    """Return part names that differ semantically between two saves of a ``.docx`` package.

    XML parts are compared in C14N2 canonical form, ``.rels`` parts by their
    order-free relationship sets, ``[Content_Types].xml`` by resolved content
    types per part, and binary media parts byte-for-byte. Any part added or
    dropped between saves is always reported.
    """
    before, after = _parts(first), _parts(second)
    changed: list[str] = []
    for name in sorted(before.keys() | after.keys()):
        a, b = before.get(name), after.get(name)
        if a is None or b is None:
            changed.append(name)
        elif name == _CONTENT_TYPES:
            types_a, types_b = _content_types(before), _content_types(after)
            if any(types_a[p] != types_b[p] for p in types_a.keys() & types_b.keys()):
                changed.append(name)
        elif not _same_part(name, a, b):
            changed.append(name)
    return changed


def validate_document(
    source: ValidationSource,
    *,
    check_schema: bool = True,
    check_roundtrip: bool = True,
    check_fonts: bool = True,
) -> ValidationReport:
    """Validate a Word document's OOXML schema, round-trip fidelity, and audit health.

    Accepts a :class:`~power_docx.document.Document`, ``.docx`` file path, or
    raw package bytes. Strictly read-only: never mutates the input file or
    in-memory document XML.
    """
    from power_docx.api import Document as open_document

    report = ValidationReport()
    try:
        data = document_bytes(source)
        if check_schema:
            report.schema_violations = list(iter_schema_violations(data))
            report.schema_checked = True

        doc = open_document(io.BytesIO(data))
        if check_roundtrip:
            # Save immediately before reading lazy parts so only real open->save drift shows.
            resaved = document_bytes(doc)
            report.roundtrip_changed_parts = roundtrip_changes(data, resaved)
            report.roundtrip_checked = True

        report.section_count = len(doc.sections)
        report.paragraph_count = len(doc.paragraphs)
        report.table_count = len(doc.tables)
        report.audit = audit(doc).to_dict()

        if check_fonts:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore", FontMetricsWarning)
                est = doc.estimate_pages()
            report.missing_fonts = sorted(set(est.fallback_fonts))
    except Exception as exc:
        report.errors.append(f"{type(exc).__name__}: {exc}")
    return report
