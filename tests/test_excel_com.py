"""The real thing: print a real workbook through the Excel installed on this PC."""

from __future__ import annotations

import sys
from pathlib import Path

import pytest

from excel_to_pdf.workbook import HIDDEN, KIND_CHART, Selection, default_output_path

pytestmark = pytest.mark.skipif(
    sys.platform != "win32", reason="Excel automation only runs on Windows"
)

pytest.importorskip("win32com.client")
pypdf = pytest.importorskip("pypdf")

from excel_to_pdf import excel  # noqa: E402  (after the platform skip)
from tests.make_test_workbook import build  # noqa: E402


@pytest.fixture(scope="module")
def workbook(tmp_path_factory) -> Path:
    folder = tmp_path_factory.mktemp("workbook")
    return build(folder / "Print test.xlsx")


@pytest.fixture(scope="module")
def excel_ready() -> str:
    try:
        return excel.excel_version()
    except excel.ExcelError as exc:  # pragma: no cover - only without Excel
        pytest.skip(str(exc))


def page_count(pdf: Path) -> int:
    from pypdf import PdfReader

    return len(PdfReader(str(pdf)).pages)


def test_excel_is_installed(excel_ready):
    assert excel_ready.split(".")[0].isdigit()


def test_lists_every_sheet_with_its_real_settings(workbook, excel_ready):
    sheets = excel.read_sheets(workbook)
    names = [s.name for s in sheets]
    assert names == ["Summary", "Landscape", "HiddenNotes", "Chart1"]
    by_name = {s.name: s for s in sheets}
    assert by_name["Summary"].visibility != HIDDEN
    assert "A1:F20" in by_name["Summary"].print_area.replace("$", "")
    assert by_name["Landscape"].orientation == "landscape"
    assert by_name["HiddenNotes"].visibility == HIDDEN
    assert not by_name["HiddenNotes"].printable
    assert by_name["Chart1"].kind == KIND_CHART


def test_prints_only_the_ticked_sheets(workbook, excel_ready, tmp_path):
    sheets = excel.read_sheets(workbook)
    selection = Selection(sheets)
    selection.select_none()
    selection.set("Summary", True)
    selection.set("Landscape", True)

    expected = 0
    session = excel.WorkbookSession(workbook)
    try:
        session.open()
        for name in selection.chosen_names():
            expected += int(session.workbook.Sheets(name).PageSetup.Pages.Count)
        result = session.export(selection.chosen_names(), tmp_path / "picked.pdf")
    finally:
        session.close()

    assert result.pdf_path.exists()
    assert result.size_bytes > 1000
    assert result.sheet_count == 2
    assert page_count(result.pdf_path) == expected
    assert expected >= 2


def test_one_sheet_alone_is_one_document(workbook, excel_ready, tmp_path):
    sheets = excel.read_sheets(workbook)
    session = excel.WorkbookSession(workbook)
    try:
        session.open()
        expected = int(session.workbook.Sheets("Summary").PageSetup.Pages.Count)
        result = session.export(["Summary"], tmp_path / "single.pdf")
    finally:
        session.close()
    assert page_count(result.pdf_path) == expected


def test_chart_sheet_prints_too(workbook, excel_ready, tmp_path):
    session = excel.WorkbookSession(workbook)
    try:
        session.open()
        result = session.export(["Chart1"], tmp_path / "chart.pdf")
    finally:
        session.close()
    assert page_count(result.pdf_path) == 1


def test_hidden_sheet_is_refused(workbook, excel_ready, tmp_path):
    session = excel.WorkbookSession(workbook)
    try:
        session.open()
        with pytest.raises(excel.ExcelError) as caught:
            session.export(["HiddenNotes"], tmp_path / "hidden.pdf")
    finally:
        session.close()
    assert "Hidden" in str(caught.value)
    assert not (tmp_path / "hidden.pdf").exists()


def test_all_visible_sheets_print_more_than_one_alone(workbook, excel_ready, tmp_path):
    session = excel.WorkbookSession(workbook)
    try:
        session.open()
        everything = session.export(
            [s.name for s in session.sheets if s.printable], tmp_path / "all.pdf"
        )
        single = session.export(["Summary"], tmp_path / "one.pdf")
    finally:
        session.close()
    assert page_count(everything.pdf_path) > page_count(single.pdf_path)


def test_a_file_that_is_not_a_workbook_fails_with_a_sentence(tmp_path, excel_ready):
    broken = tmp_path / "broken.xlsx"
    broken.write_bytes(b"this is not a workbook")
    with pytest.raises(excel.ExcelError) as caught:
        excel.read_sheets(broken)
    assert "Excel" in str(caught.value)


def test_output_defaults_next_to_the_workbook(workbook):
    assert default_output_path(workbook) == workbook.parent / "Print test.pdf"
