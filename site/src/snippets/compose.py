from power_docx import SpecError
from power_docx.compose import from_spec, from_yaml

# safe=True confines any file paths in the spec to base_dir.
doc = from_yaml(
    "brief.yaml", vars={"quarter": "Q4 2026"}, safe=True, base_dir="."
)
doc.save("brief.docx")

# Mistakes point at the exact field, with a hint an agent can act on.
try:
    from_spec({"blocks": [{"type": "tabel", "rows": []}]})
except SpecError as err:
    print(err.path)  # blocks[0].type
    print(err)  # ... unknown block type 'tabel' (did you mean 'table'?)
