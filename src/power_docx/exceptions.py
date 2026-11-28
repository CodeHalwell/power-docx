"""Exceptions used with python-power_docx.

The base exception class is PythonDocxError.
"""


class PythonDocxError(Exception):
    """Generic error class."""


class InvalidSpanError(PythonDocxError):
    """Raised when an invalid merge region is specified in a request to merge table
    cells."""


class InvalidXmlError(PythonDocxError):
    """Raised when invalid XML is encountered, such as on attempt to access a missing
    required child element."""


class LintError(PythonDocxError):
    """Raised when ``Document.lint_on_save == "raise"`` and error-severity lint issues exist."""

    def __init__(self, message: str, report: object | None = None) -> None:
        super().__init__(message)
        self.report = report


class FontNotFoundError(PythonDocxError, ValueError):
    """Raised when ``strict=True`` and a required font cannot be resolved to a font file."""


class FontMetricsWarning(UserWarning):
    """Warned when text measurement falls back to Pillow's bundled default font metrics.

    Line and page estimates degrade to an approximation when the requested or
    document font family is not installed on the current machine. Pass
    ``strict=True`` to raise :class:`FontNotFoundError` instead, or register
    font files with :func:`~power_docx.text.fonts.register_font_dir` or
    :func:`~power_docx.text.fonts.register_font_family`.
    """

