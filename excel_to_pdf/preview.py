"""List a workbook's sheets without starting Excel.

Excel stays the source of truth when printing; this is the fast read the window
uses for its preview, and the path the packaged build is checked with on a
machine that has no Excel installed.
"""

from __future__ import annotations

from pathlib import Path

from .workbook import HIDDEN, KIND_CHART, KIND_WORKSHEET, VERY_HIDDEN, VISIBLE, SheetInfo

_STATE = {"visible": VISIBLE, "hidden": HIDDEN, "veryhidden": VERY_HIDDEN}


def read_sheets(path: str | Path) -> list[SheetInfo]:
    import openpyxl
    from openpyxl.chartsheet.chartsheet import Chartsheet

    workbook = openpyxl.load_workbook(str(path), data_only=True, keep_vba=str(path).lower().endswith(".xlsm"))
    found: list[SheetInfo] = []
    for sheet in getattr(workbook, "_sheets", []):
        state = _STATE.get(str(getattr(sheet, "sheet_state", "visible")).lower(), VISIBLE)
        if isinstance(sheet, Chartsheet):
            found.append(SheetInfo(name=sheet.title, kind=KIND_CHART, visibility=state))
            continue
        area = ""
        try:
            area = str(sheet.print_area or "")
        except Exception:  # noqa: BLE001
            area = ""
        orientation = ""
        try:
            orientation = str(sheet.page_setup.orientation or "").lower()
        except Exception:  # noqa: BLE001
            orientation = ""
        found.append(
            SheetInfo(
                name=sheet.title,
                kind=KIND_WORKSHEET,
                visibility=state,
                print_area=area,
                orientation=orientation,
            )
        )
    return found
