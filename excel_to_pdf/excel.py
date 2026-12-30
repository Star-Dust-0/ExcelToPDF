"""The Excel side: open a workbook in a private Excel instance and print sheets.

Excel does the printing, so print areas, page setup, headers, footers, scaling
and page breaks come out exactly as Excel makes them. Nothing here needs Excel
to be visible, and the workbook is opened read-only and never saved.
"""

from __future__ import annotations

import gc
import os
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Sequence

from .workbook import (
    HIDDEN,
    KIND_CHART,
    KIND_OTHER,
    KIND_WORKSHEET,
    VERY_HIDDEN,
    VISIBLE,
    SheetInfo,
)

XL_TYPE_PDF = 0
XL_QUALITY_STANDARD = 0
XL_SHEET_WORKSHEET = -4167
XL_SHEET_CHART = -4109
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3
XL_UPDATE_LINKS_NEVER = 0


class ExcelError(RuntimeError):
    """Something Excel refused or could not do, in words a user can act on."""


@dataclass
class ExportResult:
    pdf_path: Path
    size_bytes: int
    sheet_count: int

    @property
    def size_mb(self) -> float:
        return self.size_bytes / (1024 * 1024)


ProgressCallback = Callable[[str], None]


def _noop(_: str) -> None:
    pass


def _com_error_text(exc: BaseException) -> str:
    """Pull the readable part out of a pywintypes.com_error."""
    text = ""
    args = getattr(exc, "args", ())
    if args and isinstance(args[0], int):
        text = str(args[2]) if len(args) > 2 and args[2] else ""
        if not text and len(args) > 1:
            text = str(args[1])
    else:
        text = str(exc)
    return text.strip() or str(exc)


def _new_excel():
    import win32com.client  # imported here so the pure modules stay testable

    try:
        return win32com.client.DispatchEx("Excel.Application")
    except Exception as exc:  # noqa: BLE001 - reported to the user as a sentence
        raise ExcelError(
            "Microsoft Excel could not be started. ExcelToPDF needs the desktop "
            "version of Excel installed on this PC (Microsoft 365 or Excel 2016 "
            "or newer)."
        ) from exc


def excel_version() -> str:
    """'16.0' - used by the About window and by the tests to prove Excel exists."""
    app = _new_excel()
    try:
        return str(app.Version)
    finally:
        _quit(app, None)


def _quit(app, workbook) -> None:
    hwnd = 0
    pid = 0
    try:
        hwnd = int(app.Hwnd)
    except Exception:  # noqa: BLE001 - a closed Excel has no window
        hwnd = 0
    if hwnd:
        try:
            import win32process

            pid = win32process.GetWindowThreadProcessId(hwnd)[1]
        except Exception:  # noqa: BLE001
            pid = 0
    if workbook is not None:
        try:
            workbook.Close(SaveChanges=False)
        except Exception:  # noqa: BLE001
            pass
    try:
        app.Quit()
    except Exception:  # noqa: BLE001
        pass
    del workbook
    del app
    gc.collect()
    if pid:
        _terminate_if_alive(pid)


def _terminate_if_alive(pid: int, wait_seconds: float = 2.0) -> None:
    """Excel sometimes lingers after Quit; only ever kill the instance we made."""
    if pid <= 0:
        return
    deadline = time.time() + wait_seconds
    while time.time() < deadline:
        if not _pid_alive(pid):
            return
        time.sleep(0.1)
    if not _pid_alive(pid):
        return
    try:
        import ctypes

        PROCESS_TERMINATE = 0x0001
        handle = ctypes.windll.kernel32.OpenProcess(PROCESS_TERMINATE, False, pid)
        if handle:
            ctypes.windll.kernel32.TerminateProcess(handle, 1)
            ctypes.windll.kernel32.CloseHandle(handle)
    except Exception:  # noqa: BLE001
        pass


def _pid_alive(pid: int) -> bool:
    try:
        import ctypes

        SYNCHRONIZE = 0x00100000
        handle = ctypes.windll.kernel32.OpenProcess(SYNCHRONIZE, False, pid)
        if not handle:
            return False
        try:
            return ctypes.windll.kernel32.WaitForSingleObject(handle, 0) == 0x102
        finally:
            ctypes.windll.kernel32.CloseHandle(handle)
    except Exception:  # noqa: BLE001
        return False


def _visibility_name(value) -> str:
    try:
        number = int(value)
    except Exception:  # noqa: BLE001
        return VISIBLE
    return {0: HIDDEN, 2: VERY_HIDDEN}.get(number, VISIBLE)


def _kind_name(value) -> str:
    try:
        number = int(value)
    except Exception:  # noqa: BLE001
        return KIND_OTHER
    if number == XL_SHEET_WORKSHEET:
        return KIND_WORKSHEET
    if number == XL_SHEET_CHART:
        return KIND_CHART
    return KIND_OTHER


class WorkbookSession:
    """One open workbook in its own hidden Excel instance."""

    def __init__(self, path: str | Path):
        self.path = Path(path)
        self.app = None
        self.workbook = None
        self.sheets: list[SheetInfo] = []

    def __enter__(self) -> "WorkbookSession":
        self.open()
        return self

    def __exit__(self, *exc_info) -> None:
        self.close()

    def open(self) -> list[SheetInfo]:
        if not self.path.exists():
            raise ExcelError(f"The file is not there any more: {self.path}")
        self.app = _new_excel()
        try:
            self.app.Visible = False
            self.app.DisplayAlerts = False
            self.app.ScreenUpdating = False
            self.app.EnableEvents = False
            self.app.AskToUpdateLinks = False
            self.app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
            try:
                self.workbook = self.app.Workbooks.Open(
                    Filename=str(self.path),
                    UpdateLinks=XL_UPDATE_LINKS_NEVER,
                    ReadOnly=True,
                    IgnoreReadOnlyRecommended=True,
                    AddToMru=False,
                    Notify=False,
                )
            except Exception as exc:  # noqa: BLE001
                raise self._open_error(exc) from exc
            self.sheets = self._read_sheets()
            return self.sheets
        except BaseException:
            self.close()
            raise

    def _open_error(self, exc: BaseException) -> ExcelError:
        text = _com_error_text(exc)
        lowered = text.lower()
        if "password" in lowered:
            return ExcelError(
                "This workbook is password protected. Remove the password in Excel, "
                "then try again."
            )
        if "in use" in lowered or "being used" in lowered or "locked" in lowered:
            return ExcelError(
                "Excel says the file is locked or in use by another program. Close it "
                "and try again."
            )
        return ExcelError(f"Excel could not open {self.path.name}: {text}")

    def _read_sheets(self) -> list[SheetInfo]:
        found: list[SheetInfo] = []
        for sheet in self.workbook.Sheets:
            name = str(sheet.Name)
            kind = _kind_name(getattr(sheet, "Type", XL_SHEET_WORKSHEET))
            visibility = _visibility_name(getattr(sheet, "Visible", -1))
            print_area = ""
            orientation = ""
            if kind == KIND_WORKSHEET:
                try:
                    print_area = str(sheet.PageSetup.PrintArea or "")
                except Exception:  # noqa: BLE001 - a protected sheet may refuse
                    print_area = ""
                try:
                    orientation = {1: "portrait", 2: "landscape"}.get(
                        int(sheet.PageSetup.Orientation), ""
                    )
                except Exception:  # noqa: BLE001
                    orientation = ""
            found.append(
                SheetInfo(
                    name=name,
                    kind=kind,
                    visibility=visibility,
                    print_area=print_area,
                    orientation=orientation,
                )
            )
        return found

    def export(
        self,
        names: Sequence[str],
        pdf_path: str | Path,
        progress: ProgressCallback | None = None,
    ) -> ExportResult:
        """Print exactly these sheets, in workbook order, into one PDF."""
        say = progress or _noop
        if self.workbook is None:
            raise ExcelError("No workbook is open.")
        wanted = [s for s in self.sheets if s.name in set(names)]
        if not wanted:
            raise ExcelError("Tick at least one sheet to print.")
        blocked = [s.name for s in wanted if not s.printable]
        if blocked:
            raise ExcelError(
                "Hidden sheets cannot be printed by Excel: " + ", ".join(blocked)
            )

        target = Path(pdf_path)
        target.parent.mkdir(parents=True, exist_ok=True)
        if target.exists():
            try:
                os.remove(target)
            except OSError as exc:
                raise ExcelError(
                    f"The PDF cannot be replaced because it is open in another program: {target}"
                ) from exc

        say(f"Printing {len(wanted)} sheet{'s' if len(wanted) != 1 else ''} with Excel...")
        try:
            first = True
            for sheet in wanted:
                self.workbook.Sheets(sheet.name).Select(Replace=first)
                first = False
            self.app.ActiveSheet.ExportAsFixedFormat(
                Type=XL_TYPE_PDF,
                Filename=str(target),
                Quality=XL_QUALITY_STANDARD,
                IncludeDocProperties=True,
                IgnorePrintAreas=False,
                OpenAfterPublish=False,
            )
        except Exception as exc:  # noqa: BLE001
            text = _com_error_text(exc)
            raise ExcelError(
                f"Excel could not print this selection: {text}. A sheet with nothing "
                "on it, or a print area outside the sheet, is the usual reason."
            ) from exc

        if not target.exists() or target.stat().st_size == 0:
            raise ExcelError(
                "Excel reported success but wrote no PDF. Try one sheet on its own to "
                "find the sheet that fails."
            )
        say("Done.")
        return ExportResult(
            pdf_path=target, size_bytes=target.stat().st_size, sheet_count=len(wanted)
        )

    def close(self) -> None:
        _quit(self.app, self.workbook)
        self.app = None
        self.workbook = None


def read_sheets(path: str | Path) -> list[SheetInfo]:
    """Open the workbook, list its sheets, close it again."""
    session = WorkbookSession(path)
    try:
        return session.open()
    finally:
        session.close()


def export_sheets(
    path: str | Path,
    names: Sequence[str],
    pdf_path: str | Path,
    progress: ProgressCallback | None = None,
) -> ExportResult:
    session = WorkbookSession(path)
    try:
        session.open()
        return session.export(names, pdf_path, progress)
    finally:
        session.close()
