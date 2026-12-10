Feature: Report the installed power-docx version from the CLI
  In order to know which power-docx release a script or agent is running
  As a developer using the power-docx command line
  I need the top-level CLI to print the installed version

  Scenario Outline: Print the version with <flag>
     When I run the power-docx CLI with "<flag>"
     Then the power-docx CLI exits with code 0
      And the power-docx CLI prints the installed version

    Examples: version flags
      | flag      |
      | --version |
      | -V        |
