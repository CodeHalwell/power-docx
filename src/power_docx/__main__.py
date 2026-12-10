"""Top-level command-line interface for ``power-docx``.

Usage::

    power-docx lint FILE [FILE ...] [--format text|json|sarif] [--fix]
    power-docx review FILE [FILE ...] [--out-dir DIR] [--dpi 150] [--no-render]
    power-docx skill [path | install [TARGET]]
    power-docx --version
"""

from __future__ import annotations

import sys
from typing import Sequence

_USAGE = """\
Usage: power-docx COMMAND ...

Commands:
  lint    FILE [FILE ...]   check (and optionally --fix) .docx documents
  review  FILE [FILE ...]   render pages, contact sheets, audit, and validation bundle
  skill   [path | install]  locate or install the bundled coding-agent skill

Run 'power-docx lint --help' for report formats, exit codes, and --fix options.
Run 'power-docx review --help' for rendering, contact sheet, and audit bundle options.
Run 'power-docx skill --help' for skill installation options.
Run 'power-docx --version' to print the installed power-docx version."""


def main(argv: Sequence[str] | None = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    if args and args[0] == "lint":
        from power_docx.lint_cli import main as lint_main

        return lint_main(args[1:])
    if args and args[0] == "review":
        from power_docx.review import main as review_main

        return review_main(args[1:])
    if args and args[0] == "skill":
        from power_docx.skill.__main__ import main as skill_main

        return skill_main(args[1:])
    if args and args[0] in {"-V", "--version"}:
        from power_docx import __version__

        print(f"power-docx {__version__}")
        return 0
    if not args or args[0] in {"-h", "--help"}:
        print(_USAGE)
        return 0
    print(f"Unknown command: {args[0]}. Use 'power-docx --help'.", file=sys.stderr)
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
