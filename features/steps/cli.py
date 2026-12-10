"""Step implementations for the top-level ``power-docx`` command-line interface."""

from __future__ import annotations

import contextlib
import io

from behave import then, when
from behave.runner import Context

from power_docx import __version__
from power_docx.__main__ import main as cli_main

# when =====================================================


@when('I run the power-docx CLI with "{flags}"')
def when_I_run_the_power_docx_cli(context: Context, flags: str):
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        context.cli_code = cli_main(flags.split())
    context.cli_stdout = out.getvalue()


# then =====================================================


@then("the power-docx CLI exits with code {code:d}")
def then_power_docx_cli_exits_with_code(context: Context, code: int):
    assert context.cli_code == code, f"expected {code}, got {context.cli_code}"


@then("the power-docx CLI prints the installed version")
def then_power_docx_cli_prints_installed_version(context: Context):
    expected = f"power-docx {__version__}"
    assert context.cli_stdout.strip() == expected, f"got {context.cli_stdout!r}"
