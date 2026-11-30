.. _validation:

Schema validation and round-trip gates
======================================

``power_docx.validation`` hardens documents against the *"opens fine in
python-docx, but Microsoft Word offers to repair it"* class of OOXML bugs.
The wheel bundles the ISO/IEC 29500 (ECMA-376) WordprocessingML, DrawingML,
and Open Packaging Conventions XSD schemas under ``power_docx/schemas/``
(kept byte-identical to ``ref/xsd/``) and runs completely offline with
hardened ``lxml`` parsing (``resolve_entities=False``, ``no_network=True``).

Validating a document
---------------------

Use :func:`~power_docx.validate_document` or :meth:`Document.validate` on a
``Document`` instance, file path, binary stream, or raw ``.docx`` bytes::

    from power_docx import Document, validate_document

    doc = Document()
    doc.add_heading("Quarterly Brief", level=1, keep_with_next=True)
    doc.add_paragraph("Body copy.")

    report = doc.validate()
    assert report.is_valid
    assert report.schema_violations == []
    assert report.roundtrip_changed_parts == []

    # Machine-readable summary for CI logs / agents:
    payload = report.to_dict()

:class:`~power_docx.ValidationReport` aggregates four checks:

1. **OOXML XSD validation** (``check_schema=True``) — compiles the bundled
   ECMA-376 schemas (``wml.xsd``, ``dml-main.xsd``, ``opc-contentTypes.xsd``,
   ``opc-relationships.xsd``) offline, resolves ISO/IEC 29500-3 Markup
   Compatibility (``mc:AlternateContent`` / ``mc:Ignorable``) before checking
   each XML part, and validates ``word/document.xml``, headers/footers,
   styles, numbering, settings, webSettings, fontTable, comments,
   ``word/theme/theme1.xml``, ``[Content_Types].xml``, and every ``.rels``
   part.
2. **Word repair-trigger package checks** (included in ``check_schema=True``):

   - Duplicate ZIP archive member names.
   - Forbidden ``<!DOCTYPE ...>`` declarations inside package XML parts.
   - Missing ``Default`` / ``Override`` entries or dangling ``Override``
     targets in ``[Content_Types].xml``.
   - Duplicate ``Relationship/@Id`` values or dangling internal targets in
     ``.rels`` files.
   - Dangling or mistyped ``r:id`` / ``r:embed`` references from
     ``w:headerReference``, ``w:footerReference``, ``a:blip``, and
     ``w:hyperlink``.
   - Duplicate comment IDs in ``word/comments.xml`` or dangling
     ``w:commentReference`` / ``w:commentRangeStart`` / ``w:commentRangeEnd``
     references.
   - Duplicate ``wp:docPr/@id`` values within a story part.

3. **Save → reopen → save round-trip fidelity** (``check_roundtrip=True``) —
   serializes the document, reloads it through ``Document(...)``, saves it a
   second time, and compares every package part using canonicalized XML
   (C14N2), order-free ``.rels`` comparison, resolved content-type comparison,
   and exact byte comparison for binary media.
4. **Lint & audit checks** — attaches ``Document.lint()`` error/warning counts
   and font availability checks from ``audit()``.

Lower-level helpers for tests and CI
------------------------------------

``power_docx.validation`` exposes targeted primitives used by the
release-blocking integration suite
(``tests/integration/test_roundtrip_and_schema.py``)::

    from power_docx import Document
    from power_docx.validation import (
        assert_schema_valid,
        document_bytes,
        iter_schema_violations,
        roundtrip_changes,
        schema_validation_available,
    )

    assert schema_validation_available()

    doc = Document()
    doc.add_paragraph("Hello world")

    save1 = document_bytes(doc)
    assert_schema_valid(save1)                    # raises AssertionError on any violation

    violations = list(iter_schema_violations(save1))
    assert violations == []

    save2 = document_bytes(Document(io.BytesIO(save1)))
    assert roundtrip_changes(save1, save2) == []

Integration with ``power-docx review``
--------------------------------------

:func:`~power_docx.review.review_document` and the ``power-docx review`` CLI
run ``iter_schema_violations()`` and ``roundtrip_changes()`` automatically
(pass ``check_schema=False`` in Python to opt out) and record
``schema_checked``, ``schema_violations``, and ``roundtrip.changed_parts`` in
``manifest.json``.

Scoped ``pyright`` strict CI gate
---------------------------------

The repository enforces strict static typing in CI via
``pyright -p pyright-ci.json``. The scoped config includes all clean
``src/power_docx/`` modules (including every newly added module automatically)
and the Phase 1–8 test suites while explicitly listing the remaining legacy
upstream files being burned down toward full-tree strict compliance.
