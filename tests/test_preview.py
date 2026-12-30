from pathlib import Path

import pytest

from excel_to_pdf.preview import read_sheets
from excel_to_pdf.workbook import HIDDEN, KIND_CHART, Selection

from tests.make_test_workbook import build


@pytest.fixture(scope="module")
def workbook(tmp_path_factory) -> Path:
    return build(tmp_path_factory.mktemp("preview") / "Preview.xlsx")


def test_preview_lists_the_same_sheets_in_the_same_order(workbook):
    sheets = read_sheets(workbook)
    assert [s.name for s in sheets] == ["Summary", "Landscape", "HiddenNotes", "Chart1"]
    by_name = {s.name: s for s in sheets}
    assert by_name["HiddenNotes"].visibility == HIDDEN
    assert by_name["Chart1"].kind == KIND_CHART
    assert by_name["Landscape"].orientation == "landscape"
    assert "A1:F20" in by_name["Summary"].print_area_label.replace(" ", "")


def test_preview_selection_prints_only_visible_sheets(workbook):
    selection = Selection(read_sheets(workbook))
    assert selection.chosen_names() == ["Summary", "Landscape", "Chart1"]
