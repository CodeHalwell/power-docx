Feature: Text measurement, font registry, and pagination estimation
  In order to plan line wrapping and page breaks before saving a Word document
  As a developer or coding agent using power-docx
  I need font discovery/registration, measure_text(), estimate_lines(), estimate_pages(), and pagination controls


  Scenario: Measure wrapped text and enforce strict mode for missing fonts
    Given an available system font family for measurement
     When I measure a 40-word paragraph at 6.0 inches and 2.0 inches
     Then the narrower column measurement wraps into more lines
      And measuring with an unavailable font emits FontMetricsWarning and flags fallback
      And measuring with an unavailable font and strict=True raises FontNotFoundError


  Scenario: Estimate paragraph lines without mutating document XML
    Given a document with a long paragraph styled with an installed font
     When I estimate lines for the paragraph in portrait and then in landscape
     Then the paragraph line estimate is flagged estimated=True and does not mutate XML
      And switching to landscape reduces the estimated line count


  Scenario: Estimate document pages and reflect deliberate page breaks
    Given a document with an installed font and multiple paragraphs
     When I estimate pages before and after adding a deliberate page break
     Then the page estimate is flagged estimated=True and serializes to JSON
      And the deliberate page break increases the estimated page count by 1


  Scenario: Configure pagination knobs and preserve them across save and reload
    Given a document with headings, body paragraphs, and a table
     When I apply pagination controls and round-trip save and reopen the document
     Then the heading keep_with_next and page_break_before settings persist
      And the table row cant_split and is_header settings persist
