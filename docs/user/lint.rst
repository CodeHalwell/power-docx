.. _lint:

Lint, Audit, and Tidy
=====================

``power-docx`` ships a read-only document linter (``Document.lint()``), a
safe one-call auto-fixer (``Document.tidy()``), a whole-document health audit
(``audit(doc)`` / ``Document.audit()``), a save-time lint gate
(``Document.lint_on_save``), and a CI-ready ``power-docx lint`` CLI.

Linting a document
------------------

``doc.lint()`` checks every section using its real :class:`~power_docx.layout.ContentBox`
without mutating XML::

    from power_docx import Document

    doc = Document("draft.docx")
    report = doc.lint()

    if not report.is_clean:
        print(report.summary())         # human-readable summary
        json_text = report.to_json()    # structured JSON for agent loops
        sarif_dict = report.to_sarif(artifact_uri="draft.docx")  # SARIF 2.1.0

Issue types detected:

- ``TableTooWide`` *(error)* — a table's total width exceeds its section's text
  column width.
- ``ImageTooWide`` *(error)* — an inline image exceeds its section text column
  (or enclosing table cell width when explicitly set).
- ``UndefinedStyle`` *(error)* — a paragraph, run, or table references a
  ``styleId`` missing from ``styles.xml`` or having a mismatched style type.
- ``InconsistentBaseStyle`` *(error/warning)* — a style's ``basedOn`` target is
  missing, has a mismatched type, forms a cycle, or a custom paragraph style
  lacks a ``basedOn`` parent.
- ``EmptyHeading`` *(warning)* — a heading paragraph contains no visible text
  or drawings.
- ``OrphanHeading`` *(warning)* — a heading lacks effective
  ``keep_with_next=True`` or sits trailing at the end of a section.
- ``WidowLine`` *(warning)* — a body paragraph has ``widow_control`` explicitly
  disabled.

Safe auto-fixes with ``tidy()``
-------------------------------

``doc.tidy()`` (or ``report.auto_fix()``) applies non-destructive fixes and
returns descriptions of every fix performed::

    fixes = doc.tidy()
    assert doc.lint().is_clean

Safe fixes include clamping overflowing tables (preserving column proportions),
clamping overflowing inline images (preserving aspect ratio), enabling
``keep_with_next`` on headings lacking it, and restoring ``widow_control`` on
body paragraphs where it was disabled.

Whole-document ``audit()``
--------------------------

``audit(doc)`` (or ``doc.audit()``) combines ``doc.lint()`` with package-level
checks (empty sections, broken image relationships, non-standard fonts, and
large embedded images) without mutating XML or creating missing parts::

    from power_docx import Document, audit

    doc = Document("report.docx")
    report = audit(doc)
    print(report.markdown())

Save-time gate (``lint_on_save``)
---------------------------------

Guard document builders in tests or production pipelines by setting
``doc.lint_on_save``::

    doc.lint_on_save = "off"    # default — no checks on save
    doc.lint_on_save = "warn"   # log error-severity issues and still save
    doc.lint_on_save = "raise"  # raise LintError before writing if errors exist

Command-line interface (``power-docx lint``)
--------------------------------------------

Check documents directly from CI or the shell::

    power-docx lint report.docx
    power-docx lint docs/*.docx --format json --fail-on warning
    power-docx lint report.docx --format sarif > lint.sarif
    power-docx lint report.docx --fix                     # tidy in-place atomically
    power-docx lint report.docx --fix --output clean.docx # write separate tidied copy

Exit codes:

- ``0`` — clean (no issues at or above ``--fail-on``).
- ``1`` — one or more issues at or above ``--fail-on``.
- ``2`` — CLI usage error, or a document could not be read or written.
