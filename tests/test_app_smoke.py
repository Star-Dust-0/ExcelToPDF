"""Build the real window and load a workbook into it, on Windows."""

from __future__ import annotations

import sys
import time
from pathlib import Path

import pytest

pytestmark = pytest.mark.skipif(sys.platform != "win32", reason="the window is Windows only")

pytest.importorskip("tkinter")
pytest.importorskip("customtkinter")

from excel_to_pdf.app import App  # noqa: E402
from excel_to_pdf.preview import read_sheets  # noqa: E402
from tests.make_test_workbook import build  # noqa: E402


@pytest.fixture(scope="module")
def workbook(tmp_path_factory) -> Path:
    return build(tmp_path_factory.mktemp("window") / "Window test.xlsx")


def pump(app, seconds: float = 1.0) -> None:
    deadline = time.time() + seconds
    while time.time() < deadline:
        app.update()
        time.sleep(0.02)


def test_window_opens_with_its_sheet_list(workbook):
    app = App(reader=read_sheets)
    try:
        pump(app, 0.4)
        assert app.title() == "ExcelToPDF"
        app.load_workbook(workbook)
        deadline = time.time() + 10
        while time.time() < deadline and not app.sheets:
            pump(app, 0.1)
        assert [s.name for s in app.sheets] == ["Summary", "Landscape", "HiddenNotes", "Chart1"]
        assert app.selection.count() == 3
        assert app.workbook_path == workbook
        assert app.output_path.name == "Window test.pdf"
    finally:
        app.destroy()


def test_select_all_and_none_update_the_selection(workbook):
    app = App(reader=read_sheets)
    try:
        pump(app, 0.4)
        app.load_workbook(workbook)
        deadline = time.time() + 10
        while time.time() < deadline and not app.sheets:
            pump(app, 0.1)
        app._bulk(False)
        assert app.selection.count() == 0
        assert app.selection.error() == "Tick at least one sheet to print."
        app._bulk(True)
        assert app.selection.count() == 3
    finally:
        app.destroy()


def test_theme_switch_rebuilds_the_window(workbook):
    app = App(reader=read_sheets)
    try:
        pump(app, 0.4)
        app.change_theme("light")
        pump(app, 0.3)
        assert app.mode == "light"
        app.change_theme("dark")
        pump(app, 0.3)
        assert app.mode == "dark"
    finally:
        app.destroy()
