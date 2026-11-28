"""Text-related objects, font registry, and measurement helpers."""

from __future__ import annotations

from power_docx.text.fonts import (
    FONT_DIRS_ENV,
    WEIGHT_NAMES,
    CollectionFace,
    FontFiles,
    clear_registered_fonts,
    drawing_family,
    find_font_file,
    font_face_family,
    font_is_installed,
    installed_font_families,
    register_font_dir,
    register_font_family,
    registered_font_dirs,
    registered_font_files,
    resolve_weight,
)
from power_docx.text.measurement import (
    BlockPlacement,
    LineEstimate,
    PageEstimate,
    TextFitter,
    TextMeasurement,
    estimate_document_pages,
    estimate_paragraph_lines,
    measure_text,
    truncate_text,
)

__all__ = [
    "BlockPlacement",
    "CollectionFace",
    "FONT_DIRS_ENV",
    "FontFiles",
    "LineEstimate",
    "PageEstimate",
    "TextFitter",
    "TextMeasurement",
    "WEIGHT_NAMES",
    "clear_registered_fonts",
    "drawing_family",
    "estimate_document_pages",
    "estimate_paragraph_lines",
    "find_font_file",
    "font_face_family",
    "font_is_installed",
    "installed_font_families",
    "measure_text",
    "register_font_dir",
    "register_font_family",
    "registered_font_dirs",
    "registered_font_files",
    "resolve_weight",
    "truncate_text",
]
