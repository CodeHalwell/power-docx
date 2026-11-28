.. _compose:

Declarative authoring (``compose``)
===================================

``power_docx.compose`` lets you (or a coding agent) build complete, page-aware
Word documents from plain Python dictionaries, JSON files, or YAML files
without writing imperative document-assembly loops.

Quick example
-------------

::

    from power_docx.compose import from_spec

    doc = from_spec(
        {
            "properties": {"title": "Quarterly Report — {{quarter}}", "author": "Analytics"},
            "page_setup": {"page_size": "letter", "margins": "1in"},
            "header": {"text": "Confidential", "alignment": "right"},
            "footer": "Internal Distribution",
            "blocks": [
                {"type": "heading", "level": 1, "text": "Executive Summary"},
                {
                    "type": "paragraph",
                    "runs": [
                        "Revenue grew ",
                        {"text": "24% YoY", "bold": True, "color": "#1B4F72"},
                        " in {{quarter}}.",
                    ],
                },
                {
                    "type": "list",
                    "ordered": False,
                    "items": [
                        "North America exceeded target",
                        {"text": "EMEA highlights", "items": ["UK +18%", "DACH +22%"]},
                    ],
                },
                {
                    "type": "table",
                    "headers": ["Region", "Growth", "Notes"],
                    "rows": [["NA", "24%", "Above plan"], ["EMEA", "19%", "On plan"]],
                    "col_ratios": [1, 1, 2],
                    "cant_split": True,
                },
                {"type": "image", "path": "chart.png", "caption": "Figure 1: Revenue trend"},
                {"type": "page_break"},
                {"type": "paragraph", "text": "Appendix"},
            ],
            "lint": "raise",
        },
        vars={"quarter": "Q4 2026"},
        base_dir="assets",
    )
    doc.save("q4-report.docx")

Loading JSON and YAML files
---------------------------

Use :func:`~power_docx.compose.from_json` or :func:`~power_docx.compose.from_yaml`
(``from_yaml`` requires optional ``PyYAML`` — ``pip install power-docx[yaml]``)::

    from power_docx.compose import from_json, from_yaml

    doc = from_json("report.json", vars={"quarter": "Q4"})
    doc = from_yaml("report.yaml", vars={"quarter": "Q4"})

When ``base_dir`` is omitted on ``from_json`` / ``from_yaml``, relative image
and template paths resolve against the spec file's parent directory.

Multi-section documents
-----------------------

For documents mixing portrait and landscape sections or custom per-section
headers/footers, replace top-level ``blocks`` / ``page_setup`` with a
``sections`` list::

    doc = from_spec(
        {
            "sections": [
                {
                    "page_size": "letter",
                    "margins": "1in",
                    "header": "Main Report",
                    "blocks": [{"type": "heading", "level": 1, "text": "Overview"}],
                },
                {
                    "start_type": "new_page",
                    "page_size": "a4",
                    "orientation": "landscape",
                    "header": "Wide Data Appendix",
                    "blocks": [
                        {
                            "type": "table",
                            "headers": ["A", "B", "C", "D"],
                            "rows": [["1", "2", "3", "4"]],
                            "col_ratios": [1, 2, 2, 1],
                        }
                    ],
                },
            ]
        }
    )

Sections 2 and beyond automatically unlink their header/footer whenever they
declare custom header/footer content, preventing accidental edits to earlier
sections.

Untrusted specs (``safe=True``)
-------------------------------

``safe=True`` is enabled by default on ``from_spec()``, ``from_json()``, and
``from_yaml()``:

- Every file path named by the spec (``template``, image ``path``) is resolved
  (including symlinks) and rejected with :class:`~power_docx.exceptions.SpecError`
  if it escapes ``base_dir`` (or ``Path.cwd()`` when ``base_dir`` is omitted).
- ``from_yaml(..., safe=True)`` rejects YAML aliases (``*name``) before loading
  to prevent exponential alias-expansion attacks.

Error diagnostics (``SpecError``)
---------------------------------

Every invalid key, type mismatch, missing file, or undefined template variable
raises :class:`~power_docx.exceptions.SpecError` (a subclass of ``ValueError``
and ``PythonDocxError``):

- ``err.path`` pinpoints the exact offending field (e.g.
  ``"sections[1].blocks[2].col_ratios"``).
- Unknown keys, block types, enum values, and variable names include
  ``did you mean '...'?`` suggestions so automated callers can self-correct in
  a single retry.
