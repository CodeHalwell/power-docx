Feature: Design layer — DesignTokens, theme1.xml, and document recipes
  In order to produce cohesive, brand-consistent Word documents without hand-tuning XML
  As a developer or coding agent using power-docx
  I need DesignTokens, token-to-style mapping, a theme1.xml reader/writer, and document recipes

  Scenario: Generate harmony tokens from a seed color, check color-blindness, and apply styles
    Given a DesignTokens set generated from seed "#1E40AF" with harmony "analogous" and fonts "Georgia" and "Calibri"
    When I apply the design tokens to a fresh document and save and reload it
    Then the document defines styled Heading 1-3, Body, Caption, Quote, and Code styles
    And the document theme1.xml reflects the brand primary color and heading and body fonts
    And color-blindness validation flags a red-green palette under deuteranopia

  Scenario: Read and update theme1.xml colors and fonts on a document
    Given a new Word document with the default Office theme
    When I update theme accent1 to "#0F766E" and theme major and minor fonts to "DejaVu Sans" and "DejaVu Serif"
    Then after saving and reloading the document theme exposes the updated accent1 color and fonts

  Scenario: Build lint-clean report, memo, letter, and article document skeletons
    Given a "corporate_navy" design preset
    When I generate the report, memo, letter, and article document recipes
    Then every recipe document passes lint cleanly before and after round-trip save and reload

  Scenario: Load DesignTokens from YAML and use the design key in from_spec()
    Given a brand tokens YAML file on disk
    When I load the YAML tokens and compose a document with from_spec() using design overrides
    Then the composed document inherits the overridden brand styles and lints cleanly
