Feature: OOXML XSD schema validation and save-reopen-save round-trip gates
  In order to catch "opens fine but Word offers to repair it" XML bugs before release
  As a developer or coding agent using power-docx
  I need bundled WML/DML/OPC XSD validation and semantic round-trip fidelity verification

  Scenario: Validate a rich generated document against bundled OOXML XSDs and round-trip cleanly
    Given a rich Word document with styles, tables, images, headers, footers, and comments
    When I validate the document with validate_document()
    Then the validation report is valid with zero schema violations and zero round-trip changes

  Scenario: Catch malformed element ordering and dangling relationships as schema violations
    Given a Word document whose XML violates WML element sequence order
    When I inspect the package with iter_schema_violations()
    Then schema violations are reported pinpointing word/document.xml
    And assert_schema_valid() raises AssertionError
