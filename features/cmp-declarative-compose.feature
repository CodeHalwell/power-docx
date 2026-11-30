Feature: Declarative document authoring from JSON and YAML specs
  In order to generate clean, page-aware Word documents from structured specs
  As a developer or coding agent using power-docx
  I need power_docx.compose.from_spec(), from_yaml(), SpecError.path hints, and safe=True path confinement


  Scenario: Build a complete document from a declarative spec and round-trip cleanly
    Given a declarative spec with properties, page setup, headers, inline marks, lists, tables, images, and comments
     When I build the document with from_spec() and round-trip save and reload
     Then the rebuilt document preserves all sections, text marks, tables, images, headers, and comments
      And the composed document lints cleanly


  Scenario: Build a document from a YAML spec with template variables
    Given a YAML spec file on disk referencing a relative image and template variables
     When I load the YAML spec with from_yaml() and vars
     Then the variables are interpolated and the relative image is embedded


  Scenario: Confine file paths to base_dir under safe=True and block YAML aliases
    Given an image file outside the sandbox base_dir
     When I call from_spec() with a path escaping base_dir under safe=True
     Then SpecError is raised pinpointing the offending path
      And loading a YAML spec containing aliases under safe=True raises SpecError


  Scenario: Pinpoint typos with SpecError.path and did-you-mean hints
    Given a declarative spec with a misspelled key "block"
     When I call from_spec() on the invalid spec
     Then SpecError is raised with path "block" and suggests "blocks"
