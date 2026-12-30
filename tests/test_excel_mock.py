"""The Excel sequencing, checked against a stand-in for the COM object model.

GitHub's Windows runners have no Excel installed, so this suite is what proves
the selection order, the export arguments and the cleanup on every push.
tests/test_excel_com.py does the same against real Excel wherever it exists.
"""

from __future__ import annotations

import pytest

from excel_to_pdf import excel
from excel_to_pdf.workbook import HIDDEN, KIND_CHART


class FakePageSetup:
    def __init__(self, print_area="", orientation=1):
        self.PrintArea = print_area
        self.Orientation = orientation


class FakeSheet:
    def __init__(self, app, name, kind=-4167, visible=-1, print_area="", orientation=1):
        self._app = app
        self.Name = name
        self.Type = kind
        self.Visible = visible
        self.PageSetup = FakePageSetup(print_area, orientation)

    def Select(self, Replace=True):
        if self.Visible != -1:
            raise RuntimeError("cannot select a hidden sheet")
        if Replace:
            self._app.selected = [self.Name]
        elif self.Name not in self._app.selected:
            self._app.selected.append(self.Name)


class FakeSheets:
    def __init__(self, sheets):
        self._sheets = sheets

    def __iter__(self):
        return iter(self._sheets)

    def __call__(self, name):
        for sheet in self._sheets:
            if sheet.Name == name:
                return sheet
        raise KeyError(name)


class FakeWorkbook:
    def __init__(self, sheets):
        self.Sheets = FakeSheets(sheets)
        self.closed_with = None

    def Close(self, SaveChanges=True):
        self.closed_with = SaveChanges


class FakeApp:
    def __init__(self, sheets):
        self.workbook = FakeWorkbook(sheets)
        self.selected: list[str] = []
        self.opened_with = None
        self.quit_called = False
        self.Hwnd = 0
        self.Workbooks = self

    # Workbooks.Open
    def Open(self, **kwargs):
        self.opened_with = kwargs
        return self.workbook

    @property
    def ActiveSheet(self):
        for sheet in self.workbook.Sheets:
            if sheet.Name == self.selected[-1]:
                return _ExportTarget(self, sheet)
        raise RuntimeError("nothing selected")

    def Quit(self):
        self.quit_called = True


class _ExportTarget:
    """Stands in for the active sheet: exporting the group writes the PDF."""

    def __init__(self, app, sheet):
        self._app = app
        self._sheet = sheet

    def ExportAsFixedFormat(self, **kwargs):
        self._app.export_kwargs = kwargs
        self._app.exported_from = self._sheet.Name
        with open(kwargs["Filename"], "wb") as handle:
            handle.write(b"%PDF-1.4\n% fake pdf written by the stand-in\n")


@pytest.fixture
def fake_app(monkeypatch, tmp_path):
    sheets = [
        FakeSheet(None, "Summary", print_area="$A$1:$F$20"),
        FakeSheet(None, "Wide", print_area="$A$1:$K$40", orientation=2),
        FakeSheet(None, "HiddenNotes", visible=0),
        FakeSheet(None, "Chart1", kind=-4109),
    ]
    app = FakeApp(sheets)
    for sheet in sheets:
        sheet._app = app
    monkeypatch.setattr(excel, "_new_excel", lambda: app)
    monkeypatch.setattr(excel, "_quit", lambda app, workbook: (app.Quit(), workbook and workbook.Close(False)))
    workbook = tmp_path / "Book.xlsx"
    workbook.write_bytes(b"PK fake workbook")
    return app, workbook


def test_open_is_read_only_and_macros_are_off(fake_app):
    app, workbook = fake_app
    session = excel.WorkbookSession(workbook)
    session.open()
    assert app.opened_with["ReadOnly"] is True
    assert app.opened_with["UpdateLinks"] == excel.XL_UPDATE_LINKS_NEVER
    assert app.AutomationSecurity == excel.MSO_AUTOMATION_SECURITY_FORCE_DISABLE
    assert app.DisplayAlerts is False
    session.close()


def test_sheets_are_read_with_their_real_settings(fake_app):
    app, workbook = fake_app
    session = excel.WorkbookSession(workbook)
    sheets = session.open()
    by_name = {s.name: s for s in sheets}
    assert [s.name for s in sheets] == ["Summary", "Wide", "HiddenNotes", "Chart1"]
    assert by_name["Summary"].print_area == "$A$1:$F$20"
    assert by_name["Wide"].orientation == "landscape"
    assert by_name["HiddenNotes"].visibility == HIDDEN
    assert by_name["Chart1"].kind == KIND_CHART
    session.close()


def test_export_selects_the_ticked_sheets_in_workbook_order(fake_app, tmp_path):
    app, workbook = fake_app
    session = excel.WorkbookSession(workbook)
    session.open()
    result = session.export(["Chart1", "Summary"], tmp_path / "out.pdf")
    assert app.selected == ["Summary", "Chart1"]
    assert app.export_kwargs["Type"] == excel.XL_TYPE_PDF
    assert app.export_kwargs["IgnorePrintAreas"] is False
    assert app.export_kwargs["OpenAfterPublish"] is False
    assert result.sheet_count == 2
    assert result.pdf_path.exists()
    assert result.size_bytes > 0
    session.close()


def test_export_removes_an_older_pdf_first(fake_app, tmp_path):
    app, workbook = fake_app
    target = tmp_path / "out.pdf"
    target.write_bytes(b"old bytes that are longer than the new ones" * 10)
    session = excel.WorkbookSession(workbook)
    session.open()
    session.export(["Summary"], target)
    assert target.read_bytes().startswith(b"%PDF-1.4")
    session.close()


def test_hidden_sheets_are_refused_before_excel_is_touched(fake_app, tmp_path):
    app, workbook = fake_app
    session = excel.WorkbookSession(workbook)
    session.open()
    with pytest.raises(excel.ExcelError) as caught:
        session.export(["HiddenNotes"], tmp_path / "no.pdf")
    assert "Hidden" in str(caught.value)
    assert not (tmp_path / "no.pdf").exists()
    session.close()


def test_empty_selection_is_refused(fake_app, tmp_path):
    app, workbook = fake_app
    session = excel.WorkbookSession(workbook)
    session.open()
    with pytest.raises(excel.ExcelError):
        session.export([], tmp_path / "no.pdf")
    session.close()


def test_close_quits_without_saving(fake_app):
    app, workbook = fake_app
    session = excel.WorkbookSession(workbook)
    session.open()
    session.close()
    assert app.quit_called is True
    assert app.workbook.closed_with is False
    assert session.workbook is None


def test_a_password_protected_file_says_so(fake_app, monkeypatch):
    app, workbook = fake_app

    def refuse(**kwargs):
        raise RuntimeError("The password you supplied is not correct.")

    monkeypatch.setattr(app, "Open", refuse)
    session = excel.WorkbookSession(workbook)
    with pytest.raises(excel.ExcelError) as caught:
        session.open()
    assert "password protected" in str(caught.value).lower()


def test_a_locked_file_says_so(fake_app, monkeypatch):
    app, workbook = fake_app

    def refuse(**kwargs):
        raise RuntimeError("The file is in use by another program.")

    monkeypatch.setattr(app, "Open", refuse)
    with pytest.raises(excel.ExcelError) as caught:
        excel.WorkbookSession(workbook).open()
    assert "locked" in str(caught.value).lower()


def test_a_missing_file_says_so(tmp_path):
    with pytest.raises(excel.ExcelError) as caught:
        excel.read_sheets(tmp_path / "gone.xlsx")
    assert "not there any more" in str(caught.value)


def test_progress_is_reported(fake_app, tmp_path):
    app, workbook = fake_app
    seen: list[str] = []
    session = excel.WorkbookSession(workbook)
    session.open()
    session.export(["Summary"], tmp_path / "p.pdf", progress=seen.append)
    session.close()
    assert any("Printing" in line for line in seen)
    assert seen[-1] == "Done."
