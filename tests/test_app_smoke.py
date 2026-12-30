"""Build the real window and load a workbook into it, on Windows.

One window for the whole module: tkinter does not survive a second Tk root in
the same process, and the app itself only ever makes one.
"""

from __future__ import annotations

import sys
import time

import pytest

pytestmark = pytest.mark.skipif(sys.platform != "win32", reason="the window is Windows only")

pytest.importorskip("tkinter")
pytest.importorskip("customtkinter")

from excel_to_pdf.app import App  # noqa: E402
from excel_to_pdf.preview import read_sheets  # noqa: E402
from tests.make_test_workbook import build  # noqa: E402


def pump(app, seconds: float = 0.2) -> None:
    deadline = time.time() + seconds
    while time.time() < deadline:
        app.update()
        time.sleep(0.02)


@pytest.fixture(scope="module")
def app(tmp_path_factory):
    workbook = build(tmp_path_factory.mktemp("window") / "Window test.xlsx")
    window = App(reader=read_sheets)
    pump(window, 0.4)
    window.load_workbook(workbook)
    deadline = time.time() + 20
    while time.time() < deadline and not window.sheets:
        pump(window, 0.1)
    window.workbook_file = workbook
    yield window
    window.destroy()


def test_window_opens_with_its_sheet_list(app):
    assert app.title() == "ExcelToPDF"
    assert [s.name for s in app.sheets] == ["Summary", "Landscape", "HiddenNotes", "Chart1"]
    assert app.selection.count() == 3
    assert app.workbook_path == app.workbook_file
    assert app.output_path.name == "Window test.pdf"


def test_select_all_and_none_update_the_selection(app):
    app._bulk(False)
    pump(app, 0.1)
    assert app.selection.count() == 0
    assert app.selection.error() == "Tick at least one sheet to print."
    app._bulk(True)
    pump(app, 0.1)
    assert app.selection.count() == 3


def test_theme_switch_rebuilds_the_window(app):
    app.change_theme("light")
    pump(app, 0.3)
    assert app.mode == "light"
    app.change_theme("dark")
    pump(app, 0.3)
    assert app.mode == "dark"
    assert app.selection.count() == 3
