# Declarative `from_spec` / `from_yaml` report generator

Demonstrates generating a multi-section Word report entirely from a YAML
specification ([`report_spec.yaml`](report_spec.yaml)) using
`power_docx.compose.from_yaml(..., safe=True, base_dir=...)`.

## What the spec exercises

- **Design integration**: `corporate_navy` preset with palette overrides applied
  to both named Word styles (`Heading 1–3`, `Body`, `Caption`, `Quote`, `Code`)
  and `word/theme/theme1.xml`.
- **Template variables**: `{{company}}`, `{{quarter}}`, `{{revenue}}`,
  `{{growth}}`, `{{uptime}}`, `{{prepared_by}}`.
- **Multi-section page geometry**: Letter portrait main section + unlinked A4
  landscape appendix section with distinct headers and footers.
- **Rich document blocks**: headings, inline bold/colored runs with anchored
  review comments, pull quotes, code blocks, nested bulleted/numbered lists,
  column-fitted repeating-header tables (`cant_split: true`), and a column-safe
  embedded chart PNG with caption.
- **Built-in quality gates**: `pagination_defaults: true`, `lint: "raise"`, plus
  post-build `doc.validate()` (bundled ECMA-376 XSD + save-reopen-save
  round-trip fidelity).

## Running

```bash
python examples/from_spec_report/generate_report.py
python examples/from_spec_report/generate_report.py --quarter "Q1 2027" --revenue "$52.4M"
```

The generated `.docx` lands in `examples/from_spec_report/_out/quarterly_report.docx`.
