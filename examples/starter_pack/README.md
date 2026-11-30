# power-docx starter pack

Opinionated `DesignTokens` sets and drop-in document builders (`memo`, `report`,
`letter`) ready to copy into your own project and customize. Every builder
produces a page-aware, lint-clean, OOXML-schema-valid `.docx` file.

| Token set | Mood | Typography |
|---|---|---|
| `MODERN_TOKENS` | Crisp cobalt & slate, clean spacing | Calibri + Consolas |
| `CLASSIC_TOKENS` | Deep navy & warm stone, conservative | Georgia + Calibri |
| `EDITORIAL_TOKENS` | High-contrast charcoal & burgundy | Georgia + Cambria |

## Quick usage

```python
from examples.starter_pack import MODERN_TOKENS, build_memo, build_report, build_letter

doc = build_report(
    title="Q4 Operations Review",
    organization="Northstar Systems",
    tokens=MODERN_TOKENS,
)
assert doc.validate().is_valid
doc.save("q4-review.docx")
```

## Generating preview documents

Build all starter pack documents (`memo`, `report`, `letter` across token sets)
into `examples/starter_pack/_out/` and verify every file with `validate_document()`:

```bash
python examples/starter_pack/build_preview.py
```
