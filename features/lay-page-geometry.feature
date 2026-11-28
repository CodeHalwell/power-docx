Feature: Page and geometry model
  In order to build page-aware Word documents without overflow or manual EMU math
  As a developer or coding agent using power-docx
  I need section content-box geometry, column-safe pictures, column-fitted tables,
  and orientation-aware section management helpers


  Scenario: Compute text-column dimensions from a document and its sections
    Given a new blank document
     Then document.content_width is 6.0 inches
      And document.content_height is 9.0 inches


  Scenario: Configure A4 landscape page size and margins with helpers
    Given a new blank document
     When I configure section 0 as A4 landscape with 1.0 inch margins and 0.25 inch gutter
     Then section 0 orientation is LANDSCAPE
      And section 0 content_box is landscape
      And section 0 content_width matches page minus margins and gutter


  Scenario: Clamp an oversized picture to the active text column
    Given a new blank document
     When I add a wide 720x360 picture with fit_to_width enabled
     Then the added picture width equals document.content_width
      And the added picture height preserves the 2:1 aspect ratio


  Scenario: Create a fixed-layout table whose columns sum to the content width
    Given a new blank document with 1.0 inch margins
     When I add a 2x3 table with column ratios 1, 2, 1
     Then the table autofit is False
      And the table total_width equals document.content_width
      And the table round-trips with unchanged column widths


  Scenario: Add an unlinked landscape section and return to portrait
    Given a new blank document with a primary header "Portrait Chapter"
     When I add an unlinked landscape section with header "Wide Appendix"
      And I add a continuous section
     Then section 0 header text is still "Portrait Chapter"
      And section 1 orientation is LANDSCAPE
      And section 2 start_type is CONTINUOUS
