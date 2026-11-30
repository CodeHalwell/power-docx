"""OOXML XSD and package-structural validation for ``.docx`` packages.

Validates WordprocessingML (``wml.xsd``), DrawingML theme (``dml-main.xsd``),
and OPC (``opc-contentTypes.xsd``, ``opc-relationships.xsd``) parts using the
ECMA-376 XSD schemas packaged under ``src/power_docx/schemas/`` (byte-identical
to ``ref/xsd/``), plus package-wide repair-trigger checks that pure XSD cannot
express (duplicate ZIP members, forbidden DTD declarations, missing content
types, dangling/mistyped relationships, orphan comment references, and duplicate
``wp:docPr`` IDs).

All XML parsing disables entity resolution and network access so untrusted
``.docx`` packages can be validated safely offline.
"""

from __future__ import annotations

import io
import os
import posixpath
import zipfile
from collections.abc import Iterator
from pathlib import Path
from typing import Any, BinaryIO, Union

from lxml import etree

__all__ = [
    "assert_schema_valid",
    "hardened_parser",
    "iter_schema_violations",
    "parse_xml",
    "schema_validation_available",
]

_XSD_DIR = Path(__file__).resolve().parent / "schemas"
_OPC_XSD_DIR = _XSD_DIR / "opc-xsd"

_WML_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_DML_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
_PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

# Minimal W3C XML namespace schema for xml:space / xml:lang / xml:base / xml:id.
# Served in memory via LocalXsdResolver so bundled ECMA-376 XSDs stay byte-identical
# to ref/xsd/ while compiling completely offline (no_network=True).
_XML_XSD = b"""<?xml version="1.0" encoding="UTF-8"?>
<xs:schema targetNamespace="http://www.w3.org/XML/1998/namespace"
  xmlns:xs="http://www.w3.org/2001/XMLSchema" xml:lang="en">
  <xs:attribute name="lang">
    <xs:simpleType>
      <xs:union memberTypes="xs:language">
        <xs:simpleType>
          <xs:restriction base="xs:string"><xs:enumeration value=""/></xs:restriction>
        </xs:simpleType>
      </xs:union>
    </xs:simpleType>
  </xs:attribute>
  <xs:attribute name="space">
    <xs:simpleType>
      <xs:restriction base="xs:NCName">
        <xs:enumeration value="default"/>
        <xs:enumeration value="preserve"/>
      </xs:restriction>
    </xs:simpleType>
  </xs:attribute>
  <xs:attribute name="base" type="xs:anyURI"/>
  <xs:attribute name="id" type="xs:ID"/>
</xs:schema>
"""

_WML_WRAPPER_XSD = b"""<?xml version="1.0" encoding="UTF-8"?>
<xsd:schema xmlns:xsd="http://www.w3.org/2001/XMLSchema"
  targetNamespace="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <xsd:import namespace="http://www.w3.org/XML/1998/namespace"
    schemaLocation="urn:power-docx:xml.xsd"/>
  <xsd:include schemaLocation="wml.xsd"/>
</xsd:schema>
"""

# Parts skipped from ISO/IEC 29500-1 WML validation because they use Word 2010+
# extension root schemas outside ECMA-376 1st-edition wml.xsd.
_EXCLUDED_PARTS: frozenset[str] = frozenset(
    {
        "word/stylesWithEffects.xml",
    }
)

# Exact partnames and prefixes checked against WML / DML / OPC schemas.
_CHECKED_EXACT: frozenset[str] = frozenset(
    {
        "[Content_Types].xml",
        "word/document.xml",
        "word/styles.xml",
        "word/settings.xml",
        "word/numbering.xml",
        "word/comments.xml",
        "word/footnotes.xml",
        "word/endnotes.xml",
        "word/fontTable.xml",
        "word/webSettings.xml",
    }
)
_CHECKED_PREFIXES: tuple[str, ...] = (
    "word/header",
    "word/footer",
    "word/theme/theme",
)

# Story parts whose internal r:id / r:embed references and wp:docPr IDs are checked.
_STORY_EXACT: frozenset[str] = frozenset({"word/document.xml", "word/comments.xml"})
_STORY_PREFIXES: tuple[str, ...] = ("word/header", "word/footer")

# Expected relationship type suffix for typed WML / DML references.
_TYPED_RID_REFERENCES: dict[str, str] = {
    f"{{{_WML_NS}}}headerReference": "header",
    f"{{{_WML_NS}}}footerReference": "footer",
}

_schema_cache: dict[str, Any] = {}

DocxSource = Union[str, os.PathLike[str], bytes, bytearray, BinaryIO]


class _LocalXsdResolver(etree.Resolver):
    """Resolve XSD imports from bundled ``schemas/`` and in-memory ``xml.xsd`` offline."""

    def resolve(
        self, system_url: str | None, public_id: str | None, context: Any
    ) -> Any:
        if not system_url:
            return None
        if system_url == "urn:power-docx:xml.xsd" or system_url.endswith("xml.xsd"):
            return self.resolve_string(_XML_XSD, context)
        filename = Path(system_url).name
        for directory in (_XSD_DIR, _OPC_XSD_DIR):
            candidate = directory / filename
            if candidate.is_file():
                return self.resolve_filename(str(candidate), context)
        return None


def hardened_parser(**options: Any) -> Any:
    """Return an ``lxml.etree.XMLParser`` that never resolves entities or hits the network."""
    return etree.XMLParser(resolve_entities=False, no_network=True, **options)


_PARSER: Any = hardened_parser()


def _schema_parser() -> Any:
    parser: Any = hardened_parser()
    parser.resolvers.add(_LocalXsdResolver())
    return parser


def parse_xml(data: bytes) -> Any:
    """Parse XML *data* with entity resolution and network access disabled."""
    return etree.fromstring(data, _PARSER)


def schema_validation_available() -> bool:
    """Return ``True`` when the bundled WML/DML/OPC XSDs are present on disk."""
    return (
        (_XSD_DIR / "wml.xsd").is_file()
        and (_XSD_DIR / "dml-main.xsd").is_file()
        and (_OPC_XSD_DIR / "opc-contentTypes.xsd").is_file()
        and (_OPC_XSD_DIR / "opc-relationships.xsd").is_file()
    )


def _parse_xsd_file(path: Path, parser: Any) -> Any:
    """Parse an XSD file with hardened *parser*."""
    return etree.parse(str(path), parser)  # pyright: ignore[reportUnknownVariableType]


def _schema_for_namespace(namespace: str | None) -> Any | None:
    """Return a cached compiled ``etree.XMLSchema`` for *namespace*, or ``None``."""
    if not namespace:
        return None
    if namespace in _schema_cache:
        return _schema_cache[namespace]

    parser = _schema_parser()
    schema: Any | None = None
    if namespace == _WML_NS:
        schema = etree.XMLSchema(etree.fromstring(_WML_WRAPPER_XSD, parser))
    elif namespace == _DML_NS:
        schema = etree.XMLSchema(_parse_xsd_file(_XSD_DIR / "dml-main.xsd", parser))
    elif namespace == _CT_NS:
        schema = etree.XMLSchema(_parse_xsd_file(_OPC_XSD_DIR / "opc-contentTypes.xsd", parser))
    elif namespace == _PKG_REL_NS:
        schema = etree.XMLSchema(
            _parse_xsd_file(_OPC_XSD_DIR / "opc-relationships.xsd", parser)
        )

    if schema is not None:
        _schema_cache[namespace] = schema
    return schema


def _resolve_mce(doc: Any) -> Any:
    """Preprocess ISO/IEC 29500-3 Markup Compatibility & Extensibility in place.

    1. Replaces each ``mc:AlternateContent`` element with its ``mc:Fallback``
       children (or drops it if no fallback exists).
    2. Strips ``mc:Ignorable`` attributes and any attributes or child elements
       belonging to namespaces declared ignorable on the element or an ancestor.
    3. Applies the ECMA-376 1st-edition erratum for ``<w:zoom w:val="..."/>``
       omitting ``w:percent`` (Word omits ``w:percent`` when ``w:val`` is
       ``bestFit`` / ``fullPage`` / ``textFit``).
    """
    fallback_tag = f"{{{_MC_NS}}}Fallback"
    for ac in list(doc.iter(f"{{{_MC_NS}}}AlternateContent")):
        parent = ac.getparent()
        if parent is None:
            continue
        idx = list(parent).index(ac)
        parent.remove(ac)
        fallback = ac.find(fallback_tag)
        if fallback is not None:
            for child in list(fallback):
                parent.insert(idx, child)
                idx += 1

    ignorable_attr = f"{{{_MC_NS}}}Ignorable"

    def _strip(el: Any, inherited: frozenset[str]) -> None:
        ignorable = set(inherited)
        raw = el.attrib.pop(ignorable_attr, None)
        if raw:
            nsmap: dict[str | None, str] = el.nsmap or {}
            for pfx in str(raw).split():
                uri = nsmap.get(pfx)
                if uri:
                    ignorable.add(uri)

        if ignorable:
            for attr_name in list(el.attrib):
                if isinstance(attr_name, str) and attr_name.startswith("{"):
                    ns_uri = attr_name[1:].split("}", 1)[0]
                    if ns_uri in ignorable:
                        del el.attrib[attr_name]

        frozen = frozenset(ignorable)
        for child in list(el):
            tag = child.tag
            if not isinstance(tag, str):
                continue
            if frozen and tag.startswith("{"):
                ns_uri = tag[1:].split("}", 1)[0]
                if ns_uri in frozen:
                    el.remove(child)
                    continue
            _strip(child, frozen)

    _strip(doc, frozenset())

    # ECMA-376 1st-edition erratum: w:zoom with w:val but no w:percent.
    zoom_tag = f"{{{_WML_NS}}}zoom"
    percent_attr = f"{{{_WML_NS}}}percent"
    val_attr = f"{{{_WML_NS}}}val"
    for zm in doc.iter(zoom_tag):
        if percent_attr not in zm.attrib and val_attr in zm.attrib:
            zm.set(percent_attr, "100")

    return doc


def _should_check_xsd(partname: str) -> bool:
    if partname in _EXCLUDED_PARTS:
        return False
    if partname.endswith(".rels"):
        return True
    return partname in _CHECKED_EXACT or partname.startswith(_CHECKED_PREFIXES)


def _is_story_part(partname: str) -> bool:
    return partname in _STORY_EXACT or (
        partname.startswith(_STORY_PREFIXES) and partname.endswith(".xml")
    )


def _rels_partname_for(partname: str) -> str:
    folder, base = posixpath.split(partname)
    return posixpath.join(folder, "_rels", f"{base}.rels") if folder else f"_rels/{base}.rels"


def _resolve_rel_target(rels_name: str, target: str) -> str:
    """Resolve an internal relationship *target* relative to *rels_name*'s owner part."""
    if target.startswith("/"):
        return posixpath.normpath(target).lstrip("/")
    # rels_name is either "_rels/.rels" (package root) or "word/_rels/document.xml.rels"
    rels_dir = posixpath.dirname(rels_name)
    owner_dir = posixpath.dirname(rels_dir)  # strips "_rels"
    joined = posixpath.join(owner_dir, target) if owner_dir else target
    return posixpath.normpath(joined).lstrip("/")


def _iter_duplicate_member_violations(names: list[str]) -> Iterator[tuple[str, str]]:
    seen: set[str] = set()
    reported: set[str] = set()
    for name in names:
        if name in seen and name not in reported:
            reported.add(name)
            yield (name, "zip member name appears more than once in the package")
        seen.add(name)


def _iter_dtd_violations(zf: zipfile.ZipFile, names: list[str]) -> Iterator[tuple[str, str]]:
    for name in dict.fromkeys(names):
        if not name.endswith((".xml", ".rels")):
            continue
        data = zf.read(name)
        if b"<!DOCTYPE" not in data:
            continue
        try:
            root = parse_xml(data)
        except etree.XMLSyntaxError:
            continue
        if root.getroottree().docinfo.doctype:
            yield (
                name,
                "part declares a DTD (<!DOCTYPE ...>) — OPC forbids DTD declarations "
                "in package XML and Word rejects the part",
            )


def _iter_content_type_violations(
    zf: zipfile.ZipFile, names: list[str]
) -> Iterator[tuple[str, str]]:
    if "[Content_Types].xml" not in names:
        yield ("[Content_Types].xml", "package is missing [Content_Types].xml")
        return
    try:
        ct = parse_xml(zf.read("[Content_Types].xml"))
    except etree.XMLSyntaxError as exc:
        yield ("[Content_Types].xml", f"not well-formed XML: {exc}")
        return

    defaults: set[str] = {
        (el.get("Extension") or "").lower()
        for el in ct.iter(f"{{{_CT_NS}}}Default")
        if el.get("Extension")
    }
    overrides: set[str] = {
        (el.get("PartName") or "").lstrip("/").lower()
        for el in ct.iter(f"{{{_CT_NS}}}Override")
        if el.get("PartName")
    }

    name_set_lower = {n.lstrip("/").lower() for n in names}
    for part in sorted(dict.fromkeys(names)):
        if part == "[Content_Types].xml" or part.endswith("/"):
            continue
        lower = part.lstrip("/").lower()
        if lower in overrides:
            continue
        base = posixpath.basename(lower)
        ext = base.rsplit(".", 1)[1] if "." in base else ""
        if ext not in defaults:
            yield (
                part,
                "part has no matching Default extension or Override entry in [Content_Types].xml",
            )

    for el in ct.iter(f"{{{_CT_NS}}}Override"):
        raw = el.get("PartName") or ""
        norm = raw.lstrip("/").lower()
        if norm and norm not in name_set_lower:
            yield (
                "[Content_Types].xml",
                f"Override PartName={raw!r} does not exist in the package",
            )


def _iter_relationship_violations(
    zf: zipfile.ZipFile, names: list[str]
) -> Iterator[tuple[str, str]]:
    name_set = set(names)
    rels_cache: dict[str, dict[str, tuple[str, str, str]]] = {}

    for rels_name in sorted(dict.fromkeys(names)):
        if not rels_name.endswith(".rels"):
            continue
        try:
            root = parse_xml(zf.read(rels_name))
        except etree.XMLSyntaxError as exc:
            yield (rels_name, f"not well-formed XML: {exc}")
            continue

        seen_ids: set[str] = set()
        rels_map: dict[str, tuple[str, str, str]] = {}
        for rel in root.iter(f"{{{_PKG_REL_NS}}}Relationship"):
            rid = rel.get("Id") or ""
            rel_type = rel.get("Type") or ""
            target = rel.get("Target") or ""
            mode = rel.get("TargetMode") or "Internal"
            if rid in seen_ids:
                yield (rels_name, f"duplicate Relationship Id={rid!r}")
            seen_ids.add(rid)
            rels_map[rid] = (rel_type, target, mode)

            if mode != "External":
                resolved = _resolve_rel_target(rels_name, target)
                if resolved not in name_set:
                    yield (
                        rels_name,
                        f"Relationship Id={rid!r} targets missing part {target!r} "
                        f"(resolved to {resolved!r})",
                    )
        rels_cache[rels_name] = rels_map

    # Verify r:id / r:embed references in story parts resolve to declared relationships
    # and match expected relationship types.
    rid_attr = f"{{{_R_NS}}}id"
    rembed_attr = f"{{{_R_NS}}}embed"
    blip_tag = f"{{{_DML_NS}}}blip"

    for part in sorted(dict.fromkeys(names)):
        if not _is_story_part(part):
            continue
        try:
            doc = parse_xml(zf.read(part))
        except etree.XMLSyntaxError:
            continue
        rels_name = _rels_partname_for(part)
        rels_map = rels_cache.get(rels_name, {})

        for el in doc.iter("*"):
            tag = el.tag
            if not isinstance(tag, str):
                continue

            if tag in _TYPED_RID_REFERENCES:
                rid = el.get(rid_attr)
                if not rid:
                    continue
                expected_suffix = _TYPED_RID_REFERENCES[tag]
                if rid not in rels_map:
                    yield (
                        part,
                        f"{etree.QName(el).localname} references missing r:id={rid!r} "
                        f"(not found in {rels_name})",
                    )
                else:
                    rel_type = rels_map[rid][0]
                    if not rel_type.rstrip("/").endswith(f"/{expected_suffix}"):
                        yield (
                            part,
                            f"{etree.QName(el).localname} r:id={rid!r} points to "
                            f"relationship type {rel_type!r}, expected .../{expected_suffix}",
                        )
            elif tag == blip_tag:
                embed_id = el.get(rembed_attr)
                if not embed_id:
                    continue
                if embed_id not in rels_map:
                    yield (
                        part,
                        f"a:blip references missing r:embed={embed_id!r} "
                        f"(not found in {rels_name})",
                    )
                else:
                    rel_type = rels_map[embed_id][0]
                    if not rel_type.rstrip("/").endswith("/image"):
                        yield (
                            part,
                            f"a:blip r:embed={embed_id!r} points to relationship type "
                            f"{rel_type!r}, expected .../image",
                        )
            elif tag == f"{{{_WML_NS}}}hyperlink":
                rid = el.get(rid_attr)
                if rid and rid not in rels_map:
                    yield (
                        part,
                        f"w:hyperlink references missing r:id={rid!r} (not found in {rels_name})",
                    )


def _iter_comment_integrity_violations(
    zf: zipfile.ZipFile, names: list[str]
) -> Iterator[tuple[str, str]]:
    """Verify comment IDs in ``word/comments.xml`` match references in ``word/document.xml``."""
    name_set = set(names)
    defined_ids: set[str] = set()
    id_attr = f"{{{_WML_NS}}}id"

    if "word/comments.xml" in name_set:
        try:
            comments_root = parse_xml(zf.read("word/comments.xml"))
        except etree.XMLSyntaxError:
            comments_root = None
        if comments_root is not None:
            for c_el in comments_root.iter(f"{{{_WML_NS}}}comment"):
                cid = c_el.get(id_attr)
                if cid is None:
                    continue
                if cid in defined_ids:
                    yield (
                        "word/comments.xml",
                        f"duplicate w:comment w:id={cid!r} — Word requires unique comment IDs",
                    )
                defined_ids.add(cid)

    if "word/document.xml" not in name_set:
        return
    try:
        doc_root = parse_xml(zf.read("word/document.xml"))
    except etree.XMLSyntaxError:
        return

    ref_tags = (
        f"{{{_WML_NS}}}commentReference",
        f"{{{_WML_NS}}}commentRangeStart",
        f"{{{_WML_NS}}}commentRangeEnd",
    )
    reported: set[tuple[str, str]] = set()
    for tag in ref_tags:
        local = tag.rsplit("}", 1)[-1]
        for el in doc_root.iter(tag):
            cid = el.get(id_attr)
            if cid is not None and cid not in defined_ids and (local, cid) not in reported:
                reported.add((local, cid))
                yield (
                    "word/document.xml",
                    f"w:{local} w:id={cid!r} has no matching w:comment in word/comments.xml",
                )


def _iter_duplicate_docpr_id_violations(
    zf: zipfile.ZipFile, name: str
) -> Iterator[tuple[str, str]]:
    """Verify ``wp:docPr/@id`` values are unique within a story part."""
    if not _is_story_part(name):
        return
    try:
        doc = parse_xml(zf.read(name))
    except etree.XMLSyntaxError:
        return
    seen: dict[str, str] = {}
    for el in doc.iter(f"{{{_WP_NS}}}docPr"):
        sid = el.get("id")
        if sid is None:
            continue
        if sid in seen:
            yield (
                name,
                f"duplicate wp:docPr id={sid!r} (used by {seen[sid]!r} and {el.get('name')!r}) "
                "— Word requires unique drawing IDs within a story part",
            )
        else:
            seen[sid] = el.get("name") or ""


def _iter_xsd_violations(zf: zipfile.ZipFile, name: str) -> Iterator[tuple[str, str]]:
    if not _should_check_xsd(name):
        return
    try:
        doc = parse_xml(zf.read(name))
    except etree.XMLSyntaxError as exc:
        yield (name, f"not well-formed XML: {exc}")
        return

    ns = etree.QName(doc).namespace
    schema = _schema_for_namespace(ns)
    if schema is None:
        return

    prepared = _resolve_mce(doc) if ns == _WML_NS else doc
    try:
        valid = bool(schema.validate(prepared))
    except etree.XMLSchemaError as exc:
        yield (name, f"could not be validated against schema: {exc}")
        return
    if not valid:
        for err in schema.error_log:
            yield (name, f"line {err.line}: {err.message}")


def _zip_source(docx: DocxSource) -> Any:
    if isinstance(docx, (bytes, bytearray)):
        return io.BytesIO(docx)
    if isinstance(docx, (str, os.PathLike)):
        return os.fspath(docx)
    return docx


def iter_schema_violations(docx: DocxSource) -> Iterator[tuple[str, str]]:
    """Yield ``(partname, message)`` for every XSD or package-structure violation in *docx*.

    *docx* may be a file path, raw ``bytes``, or a binary stream. Checks run
    offline with XML entity resolution disabled. Yields nothing for a valid
    package.
    """
    if not schema_validation_available():  # pragma: no cover - guarded by packaging tests
        raise RuntimeError(
            "OOXML schema validation unavailable: bundled XSDs missing under "
            f"{_XSD_DIR}"
        )

    with zipfile.ZipFile(_zip_source(docx)) as zf:
        names = zf.namelist()
        if "word/document.xml" not in names:
            yield ("word/document.xml", "package is missing required word/document.xml part")

        yield from _iter_duplicate_member_violations(names)
        yield from _iter_dtd_violations(zf, names)
        yield from _iter_content_type_violations(zf, names)
        yield from _iter_relationship_violations(zf, names)
        yield from _iter_comment_integrity_violations(zf, names)

        for name in dict.fromkeys(names):
            if not name.endswith((".xml", ".rels")):
                continue
            yield from _iter_duplicate_docpr_id_violations(zf, name)
            yield from _iter_xsd_violations(zf, name)


def assert_schema_valid(docx: DocxSource) -> None:
    """Raise :class:`AssertionError` listing every schema/package violation in *docx*."""
    violations = list(iter_schema_violations(docx))
    if violations:
        detail = "\n".join(f"  [{part}] {msg}" for part, msg in violations)
        raise AssertionError(f"{len(violations)} OOXML schema violation(s):\n{detail}")
