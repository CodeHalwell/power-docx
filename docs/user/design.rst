.. _design:

Design layer: tokens, themes, and recipes
=========================================

``power_docx.design`` brings cohesive, brand-consistent visual hierarchy to
WordprocessingML documents. Rather than setting fonts and colors manually on
every paragraph, you define a :class:`~power_docx.design.DesignTokens` set
once and map it onto Word's named styles (``Heading 1``–``Heading 3``,
``Body``, ``Caption``, ``Quote``, ``Code``, ``Code Char``, ``Title``,
``Subtitle``) and ``word/theme/theme1.xml``.

Building DesignTokens
---------------------

Tokens can be loaded from a built-in preset, generated from a single brand seed
color, loaded from a dict / JSON / YAML file, or extracted from an existing
``.docx`` template::

    from power_docx.design import DesignTokens, available_presets

    # 1. Built-in Word-tuned presets
    print(available_presets())
    # ('corporate_navy', 'editorial', 'minimal_mono', 'modern_light', 'vibrant')
    tokens = DesignTokens.from_preset("corporate_navy")

    # 2. Deterministic HSL harmony from one brand hex color
    seed_tokens = DesignTokens.from_seed(
        "#1E40AF",
        harmony="analogous",        # complementary | analogous | triadic | monochromatic
        heading_font="Georgia",
        body_font="Calibri",
    )

    # 3. Override individual slots without mutating the base set
    custom = tokens.with_overrides({
        "palette.primary": "#0F766E",
        "typography.body.size": 10.5,
        "spacings.md": "14pt",
    })

    # 4. Load from JSON or YAML (YAML requires `pip install 'power-docx[yaml]'`)
    # brand = DesignTokens.from_yaml("brand.yaml")   # safe=True blocks YAML aliases
    # existing = DesignTokens.from_document("template.docx")

Color-blindness and WCAG contrast checks
----------------------------------------

Before applying a custom palette, validate it for color-vision deficiencies
and WCAG 2.1 contrast::

    # Returns confusable (name_a, name_b) pairs; empty list means none detected
    issues = seed_tokens.validate_color_blindness("deuteranopia")
    # Kinds: "deuteranopia", "protanopia", "tritanopia"

    # Returns (fg, bg, ratio) tuples falling below min_contrast (4.5 = WCAG AA)
    contrast_issues = tokens.validate_contrast(min_contrast=4.5)

Applying tokens to styles and ``theme1.xml``
--------------------------------------------

Call :meth:`~power_docx.design.DesignTokens.apply_to` (or
:func:`~power_docx.design.apply_tokens`) on any :class:`~power_docx.document.Document`::

    from power_docx import Document

    doc = Document()
    updated = tokens.apply_to(doc)
    # Creates/updates: Normal, Body, Body Text, Title, Subtitle,
    # Heading 1, Heading 2, Heading 3, Caption, Quote, Code, Code Char
    # and syncs word/theme/theme1.xml colors and major/minor fonts.

Pass ``update_theme=False`` to leave ``theme1.xml`` untouched, or
``create_missing=False`` to update only styles already present in the template.

Reading and editing ``word/theme/theme1.xml`` directly
------------------------------------------------------

Every standard ``.docx`` exposes its theme via :attr:`Document.theme`::

    from power_docx import Document
    from power_docx.enum.dml import MSO_THEME_COLOR

    doc = Document()
    print(doc.theme.colors[MSO_THEME_COLOR.ACCENT_1])   # RGBColor(0x4f, 0x81, 0xbd)
    print(doc.theme.fonts.major, doc.theme.fonts.minor) # Calibri Cambria

    doc.theme.colors[MSO_THEME_COLOR.ACCENT_1] = "#0F766E"
    doc.theme.fonts.major = "Georgia"
    doc.theme.fonts.minor = "Calibri"
    doc.save("themed.docx")

:attr:`Document.theme` is read-only when a minimal document has no theme part
(returns ``None`` without mutating XML). Call :meth:`Document.get_or_add_theme`
to attach a default Office theme when absent.

Document recipes
----------------

Four page-aware, lint-clean skeleton builders let agents and developers start
from structured layouts and fill in content:

- :func:`~power_docx.design.report` — cover/title block, running headers/footers
  (suppressed on cover page), optional executive summary and column-fitted
  ``key_metrics`` table, and body sections.
- :func:`~power_docx.design.memo` — ``MEMORANDUM`` header, column-fitted
  To/From/Date/Subject/CC table, optional callout summary, discussion sections,
  and bulleted action items.
- :func:`~power_docx.design.letter` — letterhead sender block, date,
  inside-address block kept together across page breaks, optional ``Re:`` line,
  salutation, body paragraphs, and signature block.
- :func:`~power_docx.design.article` — title, subtitle, author/date byline,
  abstract callout, keywords, body sections, and hanging-indent references.

Example::

    from power_docx.design import DesignTokens, report

    doc = report(
        title="Q4 Operations Review",
        subtitle="Throughput & Reliability",
        author="Platform Engineering",
        date="2026-11-30",
        executive_summary="Throughput grew 24% YoY while p99 latency fell 18%.",
        key_metrics=[("Throughput", "+24%"), ("p99 Latency", "-18%")],
        sections=[
            ("Regional Performance", "All regions stayed under 65% peak CPU."),
            ("Next Quarter", ["Automate regional failover", "Roll out v2.6"]),
        ],
        tokens=DesignTokens.from_preset("corporate_navy"),
    )
    assert doc.lint().is_clean
    doc.save("q4-review.docx")

Using design tokens inside ``from_spec()``
------------------------------------------

Declarative specs (:ref:`compose`) accept a top-level ``"design"`` key taking a
preset name, a ``DesignTokens`` object, or a mapping with ``preset``/``seed``,
``harmony``, ``palette``/``typography``/``spacings``, and ``overrides``::

    from power_docx.compose import from_spec

    doc = from_spec({
        "design": {
            "preset": "corporate_navy",
            "overrides": {"palette.primary": "#0F766E"},
        },
        "blocks": [
            {"type": "heading", "level": 1, "text": "Overview"},
            {"type": "paragraph", "style": "Body", "text": "Styled consistently."},
            {"type": "paragraph", "style": "Code", "text": "power-docx lint out.docx"},
        ],
        "lint": "raise",
    })
