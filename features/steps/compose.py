"""Step implementations for Phase 5 declarative compose features."""

from __future__ import annotations

import struct
import tempfile
import zlib
from io import BytesIO
from pathlib import Path

from behave import given, then, when
from behave.runner import Context

from power_docx import Document, SpecError
from power_docx.compose import from_spec, from_yaml


def _png_bytes(width_px: int, height_px: int) -> bytes:
    def chunk(tag: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(tag + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", crc)

    ihdr = struct.pack(">IIBBBBB", width_px, height_px, 8, 2, 0, 0, 0)
    raw = b"".join(b"\x00" + b"\x40\x70\xa0" * width_px for _ in range(height_px))
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", ihdr)
        + chunk(b"IDAT", zlib.compress(raw))
        + chunk(b"IEND", b"")
    )


# given ====================================================


@given(
    "a declarative spec with properties, page setup, headers, inline marks, "
    "lists, tables, images, and comments"
)
def given_rich_declarative_spec(context: Context):
    tmpdir = tempfile.TemporaryDirectory()
    context.add_cleanup(tmpdir.cleanup)
    base = Path(tmpdir.name)
    (base / "chart.png").write_bytes(_png_bytes(720, 360))
    context.base_dir = base
    context.spec = {
        "properties": {"title": "Quarterly Report", "author": "Analytics"},
        "page_setup": {"page_size": "letter", "margins": "1in"},
        "header": {"text": "Confidential", "alignment": "right"},
        "footer": "Internal Use Only",
        "blocks": [
            {"type": "heading", "level": 1, "text": "Overview"},
            {
                "type": "paragraph",
                "runs": [
                    "Revenue increased ",
                    {
                        "text": "24%",
                        "bold": True,
                        "color": "#1B4F72",
                        "comment": {"text": "Verified.", "author": "QA", "initials": "QA"},
                    },
                    ".",
                ],
            },
            {"type": "list", "items": ["North America", "Europe"]},
            {
                "type": "table",
                "headers": ["Metric", "Value"],
                "rows": [["Revenue", "$4.2M"]],
                "col_ratios": [1, 1],
            },
            {"type": "image", "path": "chart.png", "caption": "Figure 1"},
            {"type": "page_break"},
            {"type": "paragraph", "text": "Appendix"},
        ],
    }


@given("a YAML spec file on disk referencing a relative image and template variables")
def given_yaml_spec_file(context: Context):
    tmpdir = tempfile.TemporaryDirectory()
    context.add_cleanup(tmpdir.cleanup)
    base = Path(tmpdir.name)
    (base / "fig.png").write_bytes(_png_bytes(144, 72))
    yaml_file = base / "report.yaml"
    yaml_file.write_text(
        """\
properties:
  title: "Report for {{team}}"
blocks:
  - type: heading
    level: 1
    text: "{{team}} Summary"
  - type: image
    path: fig.png
""",
        encoding="utf-8",
    )
    context.yaml_path = yaml_file


@given("an image file outside the sandbox base_dir")
def given_image_outside_sandbox(context: Context):
    tmpdir = tempfile.TemporaryDirectory()
    context.add_cleanup(tmpdir.cleanup)
    root = Path(tmpdir.name)
    (root / "outside.png").write_bytes(_png_bytes(64, 64))
    sandbox = root / "sandbox"
    sandbox.mkdir()
    context.sandbox = sandbox
    context.alias_yaml = sandbox / "alias.yaml"
    context.alias_yaml.write_text(
        'vars:\n  x: &a "hello"\nblocks:\n  - type: paragraph\n    text: *a\n',
        encoding="utf-8",
    )


@given('a declarative spec with a misspelled key "block"')
def given_spec_with_typo(context: Context):
    context.spec = {"block": []}


# when =====================================================


@when("I build the document with from_spec() and round-trip save and reload")
def when_build_and_roundtrip(context: Context):
    doc = from_spec(context.spec, base_dir=context.base_dir, safe=True)
    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    context.reopened = Document(buf)


@when("I load the YAML spec with from_yaml() and vars")
def when_load_yaml_with_vars(context: Context):
    context.document = from_yaml(context.yaml_path, vars={"team": "Core"})


@when("I call from_spec() with a path escaping base_dir under safe=True")
def when_call_escaping_path(context: Context):
    context.error = None
    try:
        from_spec(
            {"blocks": [{"type": "image", "path": "../outside.png"}]},
            base_dir=context.sandbox,
            safe=True,
        )
    except SpecError as exc:
        context.error = exc


@when("I call from_spec() on the invalid spec")
def when_call_invalid_spec(context: Context):
    context.error = None
    try:
        from_spec(context.spec)
    except SpecError as exc:
        context.error = exc


# then =====================================================


@then(
    "the rebuilt document preserves all sections, text marks, tables, images, headers, and comments"
)
def then_rebuilt_preserves_everything(context: Context):
    doc = context.reopened
    assert doc.core_properties.title == "Quarterly Report"
    assert doc.sections[0].header.paragraphs[0].text == "Confidential"
    assert doc.paragraphs[1].runs[1].bold is True
    assert len(doc.tables) == 1
    assert len(doc.inline_shapes) == 1
    assert len(doc.comments) == 1


@then("the composed document lints cleanly")
def then_composed_lints_cleanly(context: Context):
    assert context.reopened.lint().is_clean


@then("the variables are interpolated and the relative image is embedded")
def then_vars_and_image_embedded(context: Context):
    assert context.document.core_properties.title == "Report for Core"
    assert context.document.paragraphs[0].text == "Core Summary"
    assert len(context.document.inline_shapes) == 1


@then("SpecError is raised pinpointing the offending path")
def then_spec_error_pinpoints_path(context: Context):
    assert isinstance(context.error, SpecError)
    assert context.error.path == "blocks[0].path"


@then("loading a YAML spec containing aliases under safe=True raises SpecError")
def then_yaml_alias_raises(context: Context):
    caught: SpecError | None = None
    try:
        from_yaml(context.alias_yaml, safe=True)
    except SpecError as exc:
        caught = exc
    assert caught is not None
    assert "alias" in str(caught)


@then('SpecError is raised with path "block" and suggests "blocks"')
def then_typo_suggests_blocks(context: Context):
    assert isinstance(context.error, SpecError)
    assert context.error.path == "block"
    assert "did you mean 'blocks'" in str(context.error)
