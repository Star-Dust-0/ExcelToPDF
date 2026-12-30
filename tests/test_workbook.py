from pathlib import Path

import pytest

from excel_to_pdf.workbook import (
    HIDDEN,
    KIND_CHART,
    VISIBLE,
    Selection,
    SheetInfo,
    default_output_path,
    format_print_area,
    human_size,
    is_supported_workbook,
    sheet_summary,
    unique_output_path,
)


def sheets():
    return [
        SheetInfo("Summary"),
        SheetInfo("Data", print_area="$A$1:$H$40", orientation="landscape"),
        SheetInfo("Chart1", kind=KIND_CHART),
        SheetInfo("Notes", visibility=HIDDEN),
    ]


@pytest.mark.parametrize("name,expected", [
    ("Book.xlsx", True),
    ("Book.XLSM", True),
    ("book.xlsb", True),
    ("book.xls", True),
    ("book.csv", False),
    ("book.pdf", False),
    ("book", False),
])
def test_supported_workbook(name, expected):
    assert is_supported_workbook(name) is expected


def test_default_output_path_keeps_name_and_folder(tmp_path):
    source = tmp_path / "Q3 Report.xlsx"
    assert default_output_path(source) == tmp_path / "Q3 Report.pdf"


def test_default_output_path_honours_output_folder(tmp_path):
    source = tmp_path / "Q3 Report.xlsx"
    other = tmp_path / "pdfs"
    assert default_output_path(source, other) == other / "Q3 Report.pdf"


def test_unique_output_path_never_overwrites(tmp_path):
    first = tmp_path / "Report.pdf"
    assert unique_output_path(first) == first
    first.write_bytes(b"%PDF-1.4")
    assert unique_output_path(first) == tmp_path / "Report (2).pdf"
    (tmp_path / "Report (2).pdf").write_bytes(b"%PDF-1.4")
    assert unique_output_path(first) == tmp_path / "Report (3).pdf"


def test_visible_sheets_are_ticked_and_hidden_ones_are_not():
    selection = Selection(sheets())
    assert selection.chosen_names() == ["Summary", "Data", "Chart1"]
    assert selection.error() is None


def test_hidden_sheet_cannot_be_ticked_by_hand():
    selection = Selection(sheets())
    selection.set("Notes", True)
    assert "Notes" not in selection.chosen_names()


def test_select_all_can_include_hidden_sheets():
    selection = Selection(sheets())
    selection.select_all()
    assert "Notes" not in selection.chosen_names()
    selection.select_all(include_hidden=True)
    assert selection.chosen_names() == ["Summary", "Data", "Chart1", "Notes"]


def test_select_none_needs_at_least_one_sheet():
    selection = Selection(sheets())
    selection.select_none()
    assert selection.chosen_names() == []
    assert selection.error() == "Tick at least one sheet to print."


def test_selection_keeps_workbook_order_not_click_order():
    selection = Selection(sheets())
    selection.select_none()
    for name in ("Notes", "Chart1", "Summary"):
        selection.set(name, True)
    assert selection.chosen_names() == ["Summary", "Chart1"]


def test_empty_workbook_is_reported():
    assert Selection([]).error() == "This workbook has no sheets."


def test_toggle_round_trips():
    selection = Selection(sheets())
    selection.toggle("Data")
    assert not selection.is_chosen("Data")
    selection.toggle("Data")
    assert selection.is_chosen("Data")


def test_print_area_is_shown_without_dollars():
    assert format_print_area("$A$1:$H$40") == "A1:H40"
    assert format_print_area("") == ""


def test_sheet_labels():
    data = SheetInfo("Data", print_area="$A$1:$H$40")
    hidden = SheetInfo("Notes", visibility=HIDDEN)
    chart = SheetInfo("Chart1", kind=KIND_CHART)
    assert data.print_area_label == "A1:H40"
    assert data.state_label == ""
    assert hidden.state_label == "Hidden"
    assert chart.kind_label == "Chart"


def test_sheet_summary_counts_charts_and_hidden_sheets():
    assert sheet_summary(sheets()) == "4 sheets - 1 chart - 1 hidden"
    assert sheet_summary([SheetInfo("Only")]) == "1 sheet"


def test_human_size():
    assert human_size(512) == "512 B"
    assert human_size(2048) == "2.0 KB"
    assert human_size(5 * 1024 * 1024) == "5.0 MB"
