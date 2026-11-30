Feature: Headless rendering and visual/structural review bundles
  In order to verify how generated Word documents look and catch layout regressions
  As a developer or coding agent using power-docx
  I need render.py (docx -> PDF -> PNG + contact sheets) and the power-docx review CLI

  Scenario: Report RendererUnavailable clearly when LibreOffice is absent
    Given no LibreOffice binary is available on the system
    When I call render_to_pdf() on a Word document
    Then RendererUnavailable is raised mentioning POWER_DOCX_SOFFICE

  Scenario: Render a Word document to PDF, PNG page images, and contact sheets
    Given a styled Word document and working LibreOffice and Poppler executables
    When I render the document to PNG pages and build contact sheets
    Then ordered PNG page images and a labeled contact sheet are produced

  Scenario: Generate a complete review bundle via power-docx review CLI
    Given a saved report document on disk
    When I run "power-docx review" with rendering enabled
    Then the review folder contains page PNGs, contact sheets, audit.md, lint.sarif, manifest.json, and index.html
    And running "power-docx review --no-render" exits 0 with a static validation bundle
