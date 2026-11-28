Feature: Document lint, audit, tidy, and CLI
  In order to catch layout, style, and pagination bugs automatically in code and CI
  As a developer or coding agent using power-docx
  I need document.lint(), document.tidy(), audit(), lint_on_save, and the power-docx lint CLI


  Scenario: Lint a clean document and produce JSON and SARIF reports
    Given a clean document with a heading, body paragraph, and fitted table
     When I run document.lint()
     Then the lint report is clean
      And the lint report serializes to valid JSON and SARIF 2.1.0


  Scenario: Detect and auto-fix an overflowing table and orphan heading with tidy()
    Given a document with an overflowing 8.0 inch table and a heading lacking keep_with_next
     When I run document.lint()
     Then the lint report contains issue code "TableTooWide"
      And the lint report contains issue code "OrphanHeading"
     When I run document.tidy()
     Then the document lints cleanly after tidy


  Scenario: Enforce lint_on_save raise mode before writing
    Given a document with an overflowing 8.0 inch table and lint_on_save set to "raise"
     When I attempt to save the document to a temporary file
     Then saving raises LintError without creating the file


  Scenario: Run whole-document audit() without mutating the document
    Given a clean document with a heading, body paragraph, and fitted table
     When I run audit() on the document
     Then the audit report is clean


  Scenario: Run the power-docx lint CLI with --fix and check exit codes
    Given a saved document on disk with an overflowing 8.0 inch table
     When I run the lint CLI on that file with "--format json"
     Then the lint CLI exits with code 1
     When I run the lint CLI on that file with "--fix"
     Then the lint CLI exits with code 0
      And the saved file lints cleanly on reload
