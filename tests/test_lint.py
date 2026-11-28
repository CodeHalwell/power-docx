# pyright: reportUnknownMemberType=false

"""Unit and round-trip tests for Phase 3 document linter and auto-fixer (`power_docx.lint`)."""

from __future__ import annotations

import json
import logging
import struct
import zlib
from io import BytesIO
from pathlib import Path
from typing import cast

import pytest

from power_docx import Document, LintError
from power_docx.document import Document as DocumentObject
from power_docx.enum.style import WD_STYLE_TYPE
from power_docx.lint import (
    EmptyHeading,
    ImageTooWide,
    InconsistentBaseStyle,
    LintSeverity,
    OrphanHeading,
    TableTooWide,
    UndefinedStyle,
    WidowLine,
    lint_report_to_sarif,
)
from power_docx.oxml import parse_xml
from power_docx.oxml.ns import nsdecls, qn
from power_docx.shared import Inches


def _round_trip(doc: DocumentObject) -> DocumentObject:
    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    return Document(buf)


def _png_bytes(width_px: int, height_px: int) -> bytes:
    def chunk(tag: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(tag + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", crc)

    raw = b"\x00" + b"\x00" * width_px
    ihdr = struct.pack(">IIBBBBB", width_px, height_px, 8, 0, 0, 0, 0)
    idat = zlib.compress(raw * height_px)
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", ihdr)
        + chunk(b"IDAT", idat)
        + chunk(b"IEND", b"")
    )


class DescribeCleanDocument:
    def it_reports_zero_issues_on_a_well_formed_document_and_never_mutates_xml(self):
        doc = Document()
        doc.sections[0].set_margins(all=Inches(1.0))
        doc.add_heading("Executive Summary", level=1)
        doc.add_paragraph("Body text with default widow control and clean styles.")
        doc.add_table(rows=2, cols=3, style="Table Grid", col_ratios=[1, 2, 1])
        doc.add_picture(BytesIO(_png_bytes(720, 360)), fit_to_width=True)

        pkg = doc.part.package
        assert pkg is not None
        before_xml = doc._element.xml  # pyright: ignore[reportPrivateUsage]
        before_parts = {str(p.partname) for p in pkg.iter_parts()}

        report = doc.lint()

        assert report.is_clean
        assert not report.has_errors
        assert not report.has_warnings
        assert report.summary() == "No issues found."
        assert doc._element.xml == before_xml  # pyright: ignore[reportPrivateUsage]
        assert {str(p.partname) for p in pkg.iter_parts()} == before_parts


class DescribeGeometryChecks:
    def it_flags_TableTooWide_respecting_each_sections_content_width(self):
        doc = Document()
        # Portrait section 0 has 6.0" text column -> 7.5" table overflows
        bad_tbl = doc.add_table(rows=2, cols=2, col_widths=[Inches(3.5), Inches(4.0)])
        assert bad_tbl.total_width == Inches(7.5)

        # Landscape section 1 has 8.5" text column -> 7.5" table fits cleanly
        doc.add_landscape_section()
        good_tbl = doc.add_table(rows=2, cols=2, col_widths=[Inches(3.5), Inches(4.0)])
        assert good_tbl.total_width == Inches(7.5)

        report = doc.lint()
        table_issues = [i for i in report.issues if isinstance(i, TableTooWide)]
        assert len(table_issues) == 1
        issue = table_issues[0]
        assert issue.severity == LintSeverity.ERROR
        assert issue.section_index == 0
        assert issue.table_index == 0
        assert issue.overflow_pt == pytest.approx(108.0, abs=0.5)  # 1.5" = 108pt

    def it_flags_ImageTooWide_in_body_and_table_cells(self):
        doc = Document()
        # 720px @ 72dpi = 10.0" > 6.0" column
        doc.add_picture(BytesIO(_png_bytes(720, 360)))

        # Also place a 4.0" image inside a 2.5" table cell
        tbl = doc.add_table(rows=1, cols=2, col_widths=[Inches(2.5), Inches(3.5)])
        tbl.cell(0, 0).paragraphs[0].add_run().add_picture(
            BytesIO(_png_bytes(288, 144)), width=Inches(4.0)
        )

        report = doc.lint()
        img_issues = [i for i in report.issues if isinstance(i, ImageTooWide)]
        assert len(img_issues) == 2
        assert all(i.severity == LintSeverity.ERROR for i in img_issues)
        assert img_issues[0].max_width_pt == pytest.approx(432.0, abs=0.5)  # 6.0"
        assert img_issues[1].max_width_pt == pytest.approx(180.0, abs=0.5)  # 2.5"


class DescribeHeadingAndPaginationChecks:
    def it_flags_EmptyHeading_and_OrphanHeading_and_WidowLine(self):
        doc = Document()
        doc.add_heading("", level=1)

        h2 = doc.add_heading("Section Without Keep With Next", level=2)
        h2.paragraph_format.keep_with_next = False

        body = doc.add_paragraph("A body paragraph with widow protection turned off.")
        body.paragraph_format.widow_control = False

        # Trailing heading at the end of the section
        doc.add_heading("Dangling Trailing Heading", level=2)

        report = doc.lint()
        empty = [i for i in report.issues if isinstance(i, EmptyHeading)]
        orphans = [i for i in report.issues if isinstance(i, OrphanHeading)]
        widows = [i for i in report.issues if isinstance(i, WidowLine)]

        assert len(empty) == 1
        assert empty[0].severity == LintSeverity.WARNING
        assert len(orphans) == 2
        assert {o.reason for o in orphans} == {"missing_keep_with_next", "trailing"}
        assert len(widows) == 1
        assert widows[0].reason == "widow_control_disabled"


class DescribeStyleChecks:
    def it_flags_UndefinedStyle_on_paragraphs_runs_and_tables(self):
        doc = Document()
        p = doc.add_paragraph("Broken paragraph style")
        p._p.style = "NoSuchParagraphStyle"  # pyright: ignore[reportPrivateUsage]
        r = p.add_run(" and broken run style")
        r._r.style = "NoSuchCharStyle"  # pyright: ignore[reportPrivateUsage]

        # Wrong style type: referencing a character style on a paragraph
        p2 = doc.add_paragraph("Wrong style type")
        p2._p.style = "Heading1Char"  # pyright: ignore[reportPrivateUsage]

        tbl = doc.add_table(rows=1, cols=1)
        tbl._tbl.tblStyle_val = "MissingTableStyle"  # pyright: ignore[reportPrivateUsage]

        report = doc.lint()
        undef = [i for i in report.issues if isinstance(i, UndefinedStyle)]
        assert len(undef) == 4
        assert all(i.severity == LintSeverity.ERROR for i in undef)
        assert {i.style_id for i in undef} == {
            "NoSuchParagraphStyle",
            "NoSuchCharStyle",
            "Heading1Char",
            "MissingTableStyle",
        }

    def it_flags_InconsistentBaseStyle_missing_mismatch_cycle_and_orphan_custom(self):
        doc = Document()

        # 1. Custom paragraph style without base_style (WARNING)
        doc.styles.add_style("OrphanCustom", WD_STYLE_TYPE.PARAGRAPH)

        # 2. Style with missing basedOn target (ERROR)
        s_missing = doc.styles.add_style("BadBaseMissing", WD_STYLE_TYPE.PARAGRAPH)
        s_missing._style_elm.append(  # pyright: ignore[reportPrivateUsage]
            parse_xml(f'<w:basedOn {nsdecls("w")} w:val="DoesNotExist"/>')
        )

        # 3. Cross-type basedOn (paragraph style basedOn character style) (ERROR)
        s_mismatch = doc.styles.add_style("BadBaseMismatch", WD_STYLE_TYPE.PARAGRAPH)
        s_mismatch._style_elm.append(  # pyright: ignore[reportPrivateUsage]
            parse_xml(f'<w:basedOn {nsdecls("w")} w:val="DefaultParagraphFont"/>')
        )

        # 4. Circular basedOn chain (A -> B -> A) (ERROR)
        s_a = doc.styles.add_style("CycleA", WD_STYLE_TYPE.PARAGRAPH)
        s_b = doc.styles.add_style("CycleB", WD_STYLE_TYPE.PARAGRAPH)
        s_a._style_elm.append(  # pyright: ignore[reportPrivateUsage]
            parse_xml(f'<w:basedOn {nsdecls("w")} w:val="{s_b.style_id}"/>')
        )
        s_b._style_elm.append(  # pyright: ignore[reportPrivateUsage]
            parse_xml(f'<w:basedOn {nsdecls("w")} w:val="{s_a.style_id}"/>')
        )
        assert qn("w:basedOn").endswith("basedOn")

        report = doc.lint()
        base_issues = [i for i in report.issues if isinstance(i, InconsistentBaseStyle)]
        reasons = {i.style_id: i.reason for i in base_issues}
        assert reasons["OrphanCustom"] == "missing_base_style"
        assert reasons["BadBaseMissing"] == "missing_target"
        assert reasons["BadBaseMismatch"] == "type_mismatch"
        assert reasons["CycleA"] == "cycle"
        assert reasons["CycleB"] == "cycle"


class DescribeReportOutputsAndTidy:
    def it_serializes_to_json_and_sarif_and_filters_by_severity(self):
        doc = Document()
        doc.add_table(rows=1, cols=2, col_widths=[Inches(4.0), Inches(4.0)])
        doc.add_heading("", level=1)

        report = doc.lint()
        assert len(report.errors) == 1
        assert len(report.warnings) == 1

        # Severity filter
        only_errors = report.filter("error")
        assert len(only_errors.issues) == 1
        assert isinstance(only_errors.issues[0], TableTooWide)

        # JSON output
        parsed_json = json.loads(report.to_json())
        assert parsed_json["clean"] is False
        assert parsed_json["counts"] == {"error": 1, "warning": 1, "info": 0}
        assert [i["code"] for i in parsed_json["issues"]] == ["TableTooWide", "EmptyHeading"]

        # SARIF 2.1.0 output
        sarif = report.to_sarif(artifact_uri="report.docx")
        assert sarif["version"] == "2.1.0"
        runs = cast("list[dict[str, object]]", sarif["runs"])
        assert len(runs) == 1
        results = cast("list[dict[str, object]]", runs[0]["results"])
        assert len(results) == 2
        assert results[0]["ruleId"] == "TableTooWide"
        assert results[0]["level"] == "error"
        assert results[1]["ruleId"] == "EmptyHeading"
        assert results[1]["level"] == "warning"

        # Aggregated multi-doc SARIF helper
        multi_sarif = lint_report_to_sarif([("a.docx", report), ("b.docx", report)])
        multi_runs = cast("list[dict[str, object]]", multi_sarif["runs"])
        multi_results = cast("list[dict[str, object]]", multi_runs[0]["results"])
        assert len(multi_results) == 4

    def it_tidies_safe_issues_and_round_trips_cleanly(self):
        doc = Document()
        h1 = doc.add_heading("Report", level=1)
        h1.paragraph_format.keep_with_next = False
        body = doc.add_paragraph("Some body text.")
        body.paragraph_format.widow_control = False
        doc.add_table(rows=2, cols=2, col_widths=[Inches(3.0), Inches(6.0)])
        doc.add_picture(BytesIO(_png_bytes(720, 360)))

        before = doc.lint()
        assert len(before.issues) == 4

        fixes = doc.tidy()
        assert len(fixes) == 4
        assert doc.lint().is_clean

        reloaded = _round_trip(doc)
        assert reloaded.lint().is_clean
        assert reloaded.tables[0].total_width == Inches(6.0)
        assert reloaded.inline_shapes[0].width == Inches(6.0)
        assert reloaded.inline_shapes[0].height == Inches(3.0)
        assert reloaded.paragraphs[0].paragraph_format.keep_with_next is True
        assert reloaded.paragraphs[1].paragraph_format.widow_control is True


class DescribeLintOnSave:
    def it_defaults_to_off_and_supports_warn_and_raise_modes(
        self, tmp_path: Path, caplog: pytest.LogCaptureFixture
    ):
        doc = Document()
        doc.add_table(rows=1, cols=2, col_widths=[Inches(4.0), Inches(4.0)])
        assert doc.lint_on_save == "off"

        # "off" saves silently without raising
        out_off = tmp_path / "off.docx"
        doc.save(str(out_off))
        assert out_off.is_file()

        # "warn" logs warnings and still writes the file
        doc.lint_on_save = "warn"
        out_warn = tmp_path / "warn.docx"
        with caplog.at_level(logging.WARNING, logger="power_docx.document"):
            doc.save(str(out_warn))
        assert out_warn.is_file()
        assert any("TableTooWide" in rec.message for rec in caplog.records)

        # "raise" aborts before writing the file
        doc.lint_on_save = "raise"
        out_raise = tmp_path / "raise.docx"
        with pytest.raises(LintError, match="TableTooWide") as excinfo:
            doc.save(str(out_raise))
        assert not out_raise.exists()
        assert excinfo.value.report is not None

        # After tidy(), "raise" saves cleanly
        doc.tidy()
        doc.save(str(out_raise))
        assert out_raise.is_file()

        # Invalid mode raises ValueError
        with pytest.raises(ValueError, match="lint_on_save"):
            doc.lint_on_save = "strict"  # type: ignore[assignment]
