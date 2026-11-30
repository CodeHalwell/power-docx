"""Unit, security, and round-trip tests for Phase 5 declarative compose (`power_docx.compose`)."""

from __future__ import annotations

import builtins
import json
import struct
import sys
import zlib
from io import BytesIO
from pathlib import Path
from typing import Any

import pytest

from power_docx import Document, LintError, SpecError
from power_docx.compose import from_json, from_spec, from_yaml
from power_docx.enum.section import WD_ORIENT, WD_SECTION
from power_docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from power_docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX, WD_UNDERLINE
from power_docx.shared import Inches, Pt, RGBColor


def _png_bytes(width_px: int, height_px: int) -> bytes:
    """Return a minimal valid 72 DPI RGB PNG image of ``width_px x height_px``."""

    def chunk(tag: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(tag + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", crc)

    ihdr = struct.pack(">IIBBBBB", width_px, height_px, 8, 2, 0, 0, 0)
    raw = b"".join(b"\x00" + b"\x33\x66\x99" * width_px for _ in range(height_px))
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", ihdr)
        + chunk(b"IDAT", zlib.compress(raw))
        + chunk(b"IEND", b"")
    )


class DescribeFromSpecCoreFeatures:
    def it_builds_properties_styles_headings_paragraphs_inline_marks_and_lists(self):
        spec: dict[str, Any] = {
            "properties": {
                "title": "Q4 Report — {{company}}",
                "author": "Analytics",
                "subject": "Quarterly Review",
                "keywords": "finance, q4",
                "revision": 3,
                "created": "2026-01-15T10:30:00Z",
            },
            "styles": {
                "Normal": {"font": "Calibri", "size": "11pt", "widow_control": True},
                "Callout": {
                    "type": "paragraph",
                    "base_style": "Normal",
                    "italic": True,
                    "color": "#1B4F72",
                    "space_before": "6pt",
                    "space_after": "6pt",
                },
            },
            "page_setup": {
                "page_size": "letter",
                "margins": {"all": "1in", "gutter": "0.25in"},
            },
            "header": {"text": "{{company}} Confidential", "alignment": "right"},
            "footer": "Page footer",
            "first_page_header": "Cover Header",
            "even_page_footer": "Even Footer",
            "vars": {"company": "DefaultCo"},
            "blocks": [
                {
                    "type": "heading",
                    "level": 0,
                    "text": "Annual Review ({{company}})",
                    "alignment": "center",
                    "keep_with_next": True,
                },
                {
                    "type": "heading",
                    "level": 1,
                    "text": "1. Highlights",
                    "keep_with_next": True,
                },
                {
                    "type": "paragraph",
                    "alignment": "justify",
                    "space_after": "8pt",
                    "line_spacing": 1.25,
                    "left_indent": "0.25in",
                    "first_line_indent": "0.25in",
                    "runs": [
                        "Revenue grew ",
                        {
                            "text": "24%",
                            "bold": True,
                            "italic": True,
                            "underline": "double",
                            "color": "#1B4F72",
                            "highlight": "yellow",
                            "size": 12,
                            "comment": {
                                "text": "Confirmed against audited ledger.",
                                "author": "Auditor",
                                "initials": "AU",
                            },
                        },
                        {"text": " YoY", "superscript": True},
                        {"text": " (net)", "strike": True, "small_caps": True},
                    ],
                },
                {
                    "type": "paragraph",
                    "style": "Callout",
                    "text": "Key takeaway paragraph.",
                    "comments": [
                        {"text": "Keep for executive deck.", "author": "Editor", "initials": "ED"}
                    ],
                },
                {
                    "type": "list",
                    "ordered": False,
                    "items": [
                        "North America expanded",
                        {
                            "text": "EMEA highlights",
                            "items": ["UK +18%", {"text": "DACH +22%", "level": 2}],
                        },
                    ],
                },
                {
                    "type": "list",
                    "ordered": True,
                    "items": [{"runs": ["Step ", {"text": "one", "bold": True}]}],
                },
                {"type": "page_break"},
                {
                    "type": "paragraph",
                    "text": "Literal {{not_a_var}} preserved",
                    "interpolate": False,
                },
            ],
            "comments": [
                {
                    "paragraph": 1,
                    "run": 0,
                    "text": "Section title approved.",
                    "author": "VP",
                    "initials": "VP",
                }
            ],
            "pagination_defaults": True,
        }

        doc = from_spec(spec, vars={"company": "Acme Corp"})

        # Core properties & variable interpolation
        assert doc.core_properties.title == "Q4 Report — Acme Corp"
        assert doc.core_properties.author == "Analytics"
        assert doc.core_properties.revision == 3
        assert doc.core_properties.created is not None

        # Page setup & headers/footers
        sec = doc.sections[0]
        assert abs(sec.content_width.inches - 6.25) < 0.01  # 8.5 - 1 - 1 - 0.25 gutter
        assert sec.header.paragraphs[0].text == "Acme Corp Confidential"
        assert sec.header.paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.RIGHT
        assert sec.footer.paragraphs[0].text == "Page footer"
        assert sec.different_first_page_header_footer is True
        assert sec.first_page_header.paragraphs[0].text == "Cover Header"
        assert doc.settings.odd_and_even_pages_header_footer is True
        assert sec.even_page_footer.paragraphs[0].text == "Even Footer"

        # Inline marks on paragraph 2 (filter out the CommentReference run added by add_comment)
        p_marks = doc.paragraphs[2]
        text_runs = [r for r in p_marks.runs if r.text]
        assert p_marks.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY
        assert text_runs[1].bold is True
        assert text_runs[1].italic is True
        assert text_runs[1].underline == WD_UNDERLINE.DOUBLE
        assert text_runs[1].font.color.rgb == RGBColor(0x1B, 0x4F, 0x72)
        assert text_runs[1].font.highlight_color == WD_COLOR_INDEX.YELLOW
        assert text_runs[1].font.size == Pt(12)
        assert text_runs[2].font.superscript is True
        assert text_runs[3].font.strike is True
        assert text_runs[3].font.small_caps is True

        # Custom style
        assert doc.paragraphs[3].style is not None
        assert doc.paragraphs[3].style.name == "Callout"

        # Nested lists
        assert doc.paragraphs[4].style is not None
        assert doc.paragraphs[4].style.name == "List Bullet"
        assert doc.paragraphs[6].style is not None
        assert doc.paragraphs[6].style.name == "List Bullet 2"
        assert doc.paragraphs[7].style is not None
        assert doc.paragraphs[7].style.name == "List Bullet 3"
        assert doc.paragraphs[8].style is not None
        assert doc.paragraphs[8].style.name == "List Number"

        # Literal non-interpolated block
        assert doc.paragraphs[-1].text == "Literal {{not_a_var}} preserved"

        # Comments (run inline + paragraph + top-level)
        comment_texts = [c.text for c in doc.comments]
        assert comment_texts == [
            "Confirmed against audited ledger.",
            "Keep for executive deck.",
            "Section title approved.",
        ]

        # Clean lint & round-trip safety
        assert doc.lint().is_clean
        buf = BytesIO()
        doc.save(buf)
        buf.seek(0)
        reopened = Document(buf)
        assert len(reopened.comments) == 3
        assert reopened.paragraphs[2].runs[1].font.color.rgb == RGBColor(0x1B, 0x4F, 0x72)

    def it_builds_multi_section_tables_and_column_safe_images(self, tmp_path: Path):
        img_file = tmp_path / "chart.png"
        img_file.write_bytes(_png_bytes(720, 360))  # 10" x 5" native at 72 dpi

        spec: dict[str, Any] = {
            "sections": [
                {
                    "page_size": "letter",
                    "margins": "1in",
                    "header": "Portrait Header",
                    "blocks": [
                        {"type": "heading", "level": 1, "text": "Summary"},
                        {
                            "type": "image",
                            "path": "chart.png",
                            "alignment": "center",
                            "caption": "Figure 1: Revenue trend",
                        },
                    ],
                },
                {
                    "start_type": "new_page",
                    "page_size": "a4",
                    "orientation": "landscape",
                    "margins": {"x": "0.75in", "y": "0.75in"},
                    "header": "Landscape Appendix",
                    "blocks": [
                        {
                            "type": "table",
                            "style": "Table Grid",
                            "alignment": "center",
                            "col_ratios": [1, 2, 1],
                            "cant_split": True,
                            "repeat_header": True,
                            "headers": ["Region", "Notes", "Score"],
                            "rows": [
                                [
                                    {"text": "Combined", "col_span": 2, "alignment": "center"},
                                    {"text": "98", "vertical_alignment": "center"},
                                ],
                                ["NA", {"runs": ["Strong ", {"text": "Q4", "bold": True}]}, 95],
                            ],
                        }
                    ],
                },
                {
                    "start_type": "continuous",
                    "blocks": [{"type": "paragraph", "text": "Continuous closing note."}],
                },
            ],
            "lint": "raise",
        }

        doc = from_spec(spec, base_dir=tmp_path, safe=True)

        assert len(doc.sections) == 3
        assert doc.sections[0].orientation == WD_ORIENT.PORTRAIT
        assert doc.sections[1].orientation == WD_ORIENT.LANDSCAPE
        assert doc.sections[2].start_type == WD_SECTION.CONTINUOUS

        # Section 1 header unlinked automatically -> section 0 header intact
        assert doc.sections[0].header.paragraphs[0].text == "Portrait Header"
        assert doc.sections[1].header.is_linked_to_previous is False
        assert doc.sections[1].header.paragraphs[0].text == "Landscape Appendix"

        # Image clamped proportionally to section 0's 6.5" column + caption attached
        assert len(doc.inline_shapes) == 1
        assert abs(doc.inline_shapes[0].width.inches - 6.5) < 0.02
        assert doc.paragraphs[1].paragraph_format.keep_with_next is True
        assert doc.paragraphs[2].text == "Figure 1: Revenue trend"

        # Table fitted to landscape A4 content width, header repeated, rows cant_split, span merged
        tbl = doc.tables[0]
        assert tbl.alignment == WD_TABLE_ALIGNMENT.CENTER
        assert tbl.rows[0].is_header is True
        assert all(r.cant_split is True for r in tbl.rows)
        total_width = tbl.total_width
        assert total_width is not None
        assert abs(int(total_width) - int(doc.sections[1].content_width)) < Inches(0.02)
        assert tbl.cell(1, 0)._tc is tbl.cell(1, 1)._tc  # pyright: ignore[reportPrivateUsage]
        assert tbl.cell(1, 2).vertical_alignment == WD_ALIGN_VERTICAL.CENTER

        # Round-trip verification
        buf = BytesIO()
        doc.save(buf)
        buf.seek(0)
        reopened = Document(buf)
        assert reopened.lint().is_clean
        assert len(reopened.sections) == 3
        assert len(reopened.tables) == 1


class DescribeSecurityAndSafeMode:
    def it_confines_image_and_template_paths_to_base_dir_when_safe_is_True(self, tmp_path: Path):
        safe_dir = tmp_path / "sandbox"
        safe_dir.mkdir()
        outside_img = tmp_path / "secret.png"
        outside_img.write_bytes(_png_bytes(64, 64))

        # 1. Relative traversal escaping base_dir
        with pytest.raises(SpecError) as exc_rel:
            from_spec(
                {"blocks": [{"type": "image", "path": "../secret.png"}]},
                base_dir=safe_dir,
                safe=True,
            )
        assert exc_rel.value.path == "blocks[0].path"
        assert "outside base_dir" in str(exc_rel.value)

        # 2. Absolute path outside base_dir
        with pytest.raises(SpecError) as exc_abs:
            from_spec(
                {"blocks": [{"type": "image", "path": str(outside_img)}]},
                base_dir=safe_dir,
            )  # safe=True is the default!
        assert exc_abs.value.path == "blocks[0].path"
        assert "outside base_dir" in str(exc_abs.value)

        # 3. Symlink inside base_dir pointing outside base_dir
        link = safe_dir / "sneaky.png"
        try:
            link.symlink_to(outside_img)
        except (OSError, NotImplementedError):  # pragma: no cover
            pass
        else:
            with pytest.raises(SpecError) as exc_sym:
                from_spec(
                    {"blocks": [{"type": "image", "path": "sneaky.png"}]},
                    base_dir=safe_dir,
                    safe=True,
                )
            assert exc_sym.value.path == "blocks[0].path"
            assert "outside base_dir" in str(exc_sym.value)

        # 4. Template outside base_dir blocked under safe=True
        outside_tpl = tmp_path / "outside.docx"
        Document().save(str(outside_tpl))
        with pytest.raises(SpecError) as exc_tpl:
            from_spec({"template": "../outside.docx"}, base_dir=safe_dir, safe=True)
        assert exc_tpl.value.path == "template"

        # 5. Opting out with safe=False permits reading outside base_dir
        doc_unsafe = from_spec(
            {
                "template": "../outside.docx",
                "blocks": [{"type": "image", "path": "../secret.png"}],
            },
            base_dir=safe_dir,
            safe=False,
        )
        assert len(doc_unsafe.inline_shapes) == 1


class DescribeSpecErrorPathsAndHints:
    def it_reports_exact_paths_and_did_you_mean_hints_for_unknown_keys_and_values(self):
        # Unknown top-level key
        with pytest.raises(SpecError) as exc1:
            from_spec({"block": []})
        assert isinstance(exc1.value, ValueError)
        assert exc1.value.path == "block"
        assert "did you mean 'blocks'" in str(exc1.value)

        # Unknown nested key inside section
        with pytest.raises(SpecError) as exc2:
            from_spec({"sections": [{"orientaton": "landscape"}]})
        assert exc2.value.path == "sections[0].orientaton"
        assert "did you mean 'orientation'" in str(exc2.value)

        # Unknown block type
        with pytest.raises(SpecError) as exc3:
            from_spec({"blocks": [{"type": "heding", "text": "Oops"}]})
        assert exc3.value.path == "blocks[0].type"
        assert "did you mean 'heading'" in str(exc3.value)

        # Unknown enum value
        with pytest.raises(SpecError) as exc4:
            from_spec({"blocks": [{"type": "paragraph", "text": "Hi", "alignment": "centr"}]})
        assert exc4.value.path == "blocks[0].alignment"
        assert "did you mean 'center'" in str(exc4.value)

        # Wrong type deep in runs
        with pytest.raises(SpecError) as exc5:
            from_spec(
                {"blocks": [{"type": "paragraph", "runs": ["ok", {"text": "bad", "bold": "yes"}]}]}
            )
        assert exc5.value.path == "blocks[0].runs[1].bold"

        # Ambiguous top-level sections + blocks
        with pytest.raises(SpecError) as exc6:
            from_spec({"blocks": [], "sections": [{"blocks": []}]})
        assert exc6.value.path == "blocks"

        # Table col_ratios length mismatch
        with pytest.raises(SpecError) as exc7:
            from_spec(
                {
                    "blocks": [
                        {
                            "type": "table",
                            "headers": ["A", "B"],
                            "col_ratios": [1, 2, 3],
                        }
                    ]
                }
            )
        assert exc7.value.path == "blocks[0].col_ratios"

        # Undefined template variable with did-you-mean suggestion
        with pytest.raises(SpecError) as exc8:
            from_spec(
                {
                    "vars": {"quarter": "Q4"},
                    "blocks": [{"type": "paragraph", "text": "Report for {{quartr}}"}],
                }
            )
        assert exc8.value.path == "blocks[0].text"
        assert "did you mean 'quarter'" in str(exc8.value)

    def it_enforces_lint_raise_and_supports_tidy_before_lint(self):
        overflow_spec: dict[str, Any] = {
            "blocks": [
                {
                    "type": "table",
                    "headers": ["A", "B"],
                    "rows": [["1", "2"]],
                    "col_widths": ["5in", "5in"],
                }
            ],
            "lint": "raise",
        }
        with pytest.raises(LintError) as exc:
            from_spec(overflow_spec)
        assert exc.value.report is not None

        # Adding tidy=True auto-clamps the table before the lint gate runs.
        tidied = from_spec({**overflow_spec, "tidy": True})
        assert tidied.lint().is_clean


class DescribeFromJsonAndFromYaml:
    def it_loads_json_and_yaml_specs_and_blocks_yaml_aliases_in_safe_mode(self, tmp_path: Path):
        (tmp_path / "logo.png").write_bytes(_png_bytes(144, 72))

        json_spec_path = tmp_path / "memo.json"
        json_spec_path.write_text(
            json.dumps(
                {
                    "properties": {"title": "Memo for {{team}}"},
                    "blocks": [
                        {"type": "heading", "level": 1, "text": "Weekly Update"},
                        {"type": "image", "path": "logo.png", "width": "1.5in"},
                        {"type": "paragraph", "text": "All systems nominal."},
                    ],
                }
            ),
            encoding="utf-8",
        )
        doc_json = from_json(json_spec_path, vars={"team": "Platform"})
        assert doc_json.core_properties.title == "Memo for Platform"
        assert len(doc_json.inline_shapes) == 1
        assert doc_json.lint().is_clean

        yaml_spec_path = tmp_path / "report.yaml"
        yaml_spec_path.write_text(
            """\
properties:
  title: "YAML Report — {{quarter}}"
  author: "Engineering"
page_setup:
  page_size: a4
  margins: 1in
blocks:
  - type: heading
    level: 1
    text: "Executive Summary"
  - type: paragraph
    runs:
      - "Shipped "
      - text: "Phase 5"
        bold: true
        color: "#1B4F72"
      - "."
  - type: table
    headers: ["Item", "Status"]
    rows:
      - ["Compose", "Done"]
    col_ratios: [2, 1]
  - type: image
    path: logo.png
lint: raise
""",
            encoding="utf-8",
        )
        doc_yaml = from_yaml(yaml_spec_path, vars={"quarter": "Q4"})
        assert doc_yaml.core_properties.title == "YAML Report — Q4"
        assert doc_yaml.paragraphs[1].runs[1].bold is True
        assert len(doc_yaml.tables) == 1
        assert len(doc_yaml.inline_shapes) == 1

        # Round-trip save & reopen
        buf = BytesIO()
        doc_yaml.save(buf)
        buf.seek(0)
        reopened = Document(buf)
        assert reopened.lint().is_clean
        assert reopened.core_properties.title == "YAML Report — Q4"

        # YAML alias (*anchor) rejected under safe=True
        alias_yaml = tmp_path / "alias.yaml"
        alias_yaml.write_text(
            """\
vars:
  shared: &anchor "repeated"
blocks:
  - type: paragraph
    text: *anchor
""",
            encoding="utf-8",
        )
        with pytest.raises(SpecError, match="alias"):
            from_yaml(alias_yaml, safe=True)

        # Allowed when explicitly opting out with safe=False
        doc_alias = from_yaml(alias_yaml, safe=False)
        assert doc_alias.paragraphs[0].text == "repeated"

    def it_raises_helpful_ImportError_when_PyYAML_is_missing(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ):
        yaml_path = tmp_path / "doc.yaml"
        yaml_path.write_text("blocks: []\n", encoding="utf-8")

        real_import = builtins.__import__

        def fake_import(name: str, *args: Any, **kwargs: Any) -> Any:
            if name == "yaml":
                raise ImportError("No module named 'yaml'")
            return real_import(name, *args, **kwargs)

        monkeypatch.delitem(sys.modules, "yaml", raising=False)
        monkeypatch.setattr(builtins, "__import__", fake_import)

        with pytest.raises(ImportError, match="PyYAML"):
            from_yaml(yaml_path)

        assert yaml_path.is_file()
