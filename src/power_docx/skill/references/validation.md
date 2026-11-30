# Schema validation and round-trip gates (`power_docx.validation`)

Validate generated `.docx` packages offline against the bundled ISO/IEC 29500
(ECMA-376) WML/DML/OPC XSD schemas, check for Word repair triggers, and verify
save → reopen → save round-trip fidelity.

## One-call validation (`validate_document` / `doc.validate()`)

```python
from power_docx import Document, validate_document

doc = Document()
doc.add_heading("Quarterly Summary", level=1, keep_with_next=True)
doc.add_paragraph("Generated with power-docx.")

report = doc.validate()               # equivalent to validate_document(doc)
assert report.is_valid
assert report.schema_violations == []
assert report.roundtrip_changed_parts == []

# Machine-readable dict for CI or agent tool outputs:
summary = report.to_dict()
```

`validate_document(source, *, check_schema=True, check_roundtrip=True, check_fonts=True)`
accepts a `Document`, file path (`str`/`Path`), binary stream, or raw `.docx`
`bytes`, and returns a `ValidationReport`:

- `report.is_valid` — `True` only when there are zero schema/package violations,
  zero round-trip diffs, and zero lint/audit errors.
- `report.schema_violations` — list of `(part_name, message)` pairs from
  offline XSD validation + package integrity checks.
- `report.roundtrip_changed_parts` — list of package member paths that changed
  semantically across save → reopen → save.
- `report.errors` / `report.audit` — package errors and serialized `audit()` /
  `Document.lint()` summary dict.
- `report.missing_fonts` — uninstalled fonts detected by `audit()`.

## What schema + package validation catches

1. **ECMA-376 XSD validation** (compiled offline from bundled `power_docx/schemas/*.xsd`
   with hardened `lxml` parser `resolve_entities=False, no_network=True`, plus
   ISO/IEC 29500-3 MCE `mc:AlternateContent` / `mc:Ignorable` preprocessing):
   - Out-of-order WML child elements (e.g. `<w:pPr>` after `<w:r>`, wrong
     `<w:sectPr>` child order) that `lxml` accepts but Word flags for repair.
   - Invalid attributes, types, or namespaces across `word/document.xml`,
     headers/footers, styles, numbering, settings, webSettings, fontTable,
     comments, `word/theme/theme1.xml`, `[Content_Types].xml`, and `.rels`.
2. **Word repair-trigger package checks**:
   - Duplicate ZIP archive entries.
   - Forbidden `<!DOCTYPE ...>` declarations in XML parts.
   - Unmapped parts or dangling `Override` entries in `[Content_Types].xml`.
   - Duplicate `Relationship/@Id` or dangling internal targets in `.rels`.
   - Dangling or mistyped `r:id`/`r:embed` references from headers, footers,
     `a:blip` images, and `w:hyperlink`.
   - Duplicate `w:comment/@w:id` or dangling comment range/reference IDs.
   - Duplicate `wp:docPr/@id` values within the same story part.

## Low-level assertions for test suites and CI

```python
import io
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
doc.add_paragraph("Round-trip test")

save1 = document_bytes(doc)
assert_schema_valid(save1)                         # raises AssertionError on any issue
assert list(iter_schema_violations(save1)) == []

save2 = document_bytes(Document(io.BytesIO(save1)))
assert roundtrip_changes(save1, save2) == []
```

## Review bundle integration

`doc.review(out_dir)` and `power-docx review file.docx` run schema and
round-trip validation automatically (`check_schema=True` by default) and write
`schema_checked`, `schema_violations`, and `roundtrip.changed_parts` into
`manifest.json`.
