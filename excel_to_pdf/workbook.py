"""Workbook model and the rules that do not need Excel.

Everything here is plain Python so it can be tested on any machine; the COM
layer in :mod:`excel_to_pdf.excel` fills these objects in.
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Sequence

SUPPORTED_EXTENSIONS = {".xlsx", ".xlsm", ".xlsb", ".xls", ".xltx", ".xltm", ".xlt"}

VISIBLE = "visible"
HIDDEN = "hidden"
VERY_HIDDEN = "very hidden"

KIND_WORKSHEET = "worksheet"
KIND_CHART = "chart"
KIND_OTHER = "other"


@dataclass(frozen=True)
class SheetInfo:
    """One sheet as Excel reports it."""

    name: str
    kind: str = KIND_WORKSHEET
    visibility: str = VISIBLE
    print_area: str = ""
    orientation: str = ""

    @property
    def printable(self) -> bool:
        """Hidden sheets cannot be printed by Excel, so they start unticked."""
        return self.visibility == VISIBLE

    @property
    def kind_label(self) -> str:
        return {"worksheet": "Sheet", "chart": "Chart", "other": "Other"}.get(self.kind, "Other")

    @property
    def state_label(self) -> str:
        return {
            VISIBLE: "",
            HIDDEN: "Hidden",
            VERY_HIDDEN: "Very hidden",
        }.get(self.visibility, self.visibility.title())

    @property
    def print_area_label(self) -> str:
        return format_print_area(self.print_area)


def format_print_area(print_area: str) -> str:
    """'$A$1:$H$40' -> 'A1:H40'. Empty stays empty (Excel prints the used range)."""
    text = (print_area or "").strip()
    if not text:
        return ""
    if "!" in text:  # a stored area can carry its sheet name: 'Sheet1'!$A$1:$H$40
        text = text.rsplit("!", 1)[1]
    return text.replace("$", "").replace(",", ", ")


def is_supported_workbook(path: str | Path) -> bool:
    return Path(path).suffix.lower() in SUPPORTED_EXTENSIONS


def default_output_path(workbook_path: str | Path, output_dir: str | Path | None = None) -> Path:
    """``Report.xlsx`` -> ``Report.pdf`` next to it, or inside ``output_dir``."""
    source = Path(workbook_path)
    folder = Path(output_dir) if output_dir else source.parent
    return folder / (source.stem + ".pdf")


def unique_output_path(path: str | Path) -> Path:
    """Never overwrite silently: ``Report.pdf`` -> ``Report (2).pdf``."""
    target = Path(path)
    if not target.exists():
        return target
    stem, suffix, parent = target.stem, target.suffix, target.parent
    index = 2
    while True:
        candidate = parent / f"{stem} ({index}){suffix}"
        if not candidate.exists():
            return candidate
        index += 1


class Selection:
    """Which sheets go into the PDF, always in workbook order."""

    def __init__(self, sheets: Sequence[SheetInfo]):
        self._sheets: list[SheetInfo] = list(sheets)
        self._chosen: set[str] = {s.name for s in self._sheets if s.printable}

    @property
    def sheets(self) -> list[SheetInfo]:
        return list(self._sheets)

    def get(self, name: str) -> SheetInfo | None:
        for sheet in self._sheets:
            if sheet.name == name:
                return sheet
        return None

    def is_chosen(self, name: str) -> bool:
        return name in self._chosen

    def set(self, name: str, chosen: bool) -> None:
        sheet = self.get(name)
        if sheet is None:
            return
        if chosen and not sheet.printable:
            return
        if chosen:
            self._chosen.add(name)
        else:
            self._chosen.discard(name)

    def toggle(self, name: str) -> None:
        self.set(name, not self.is_chosen(name))

    def select_all(self, include_hidden: bool = False) -> None:
        self._chosen = {
            s.name for s in self._sheets if include_hidden or s.printable
        }

    def select_none(self) -> None:
        self._chosen = set()

    def chosen(self) -> list[SheetInfo]:
        return [s for s in self._sheets if s.name in self._chosen]

    def chosen_names(self) -> list[str]:
        return [s.name for s in self._sheets if s.name in self._chosen]

    def count(self) -> int:
        return len(self._chosen)

    def error(self) -> str | None:
        """The reason the current selection cannot be printed, or None."""
        if not self._sheets:
            return "This workbook has no sheets."
        if not self._chosen:
            return "Tick at least one sheet to print."
        return None


def human_size(size_bytes: int) -> str:
    size = float(size_bytes)
    for unit in ("B", "KB", "MB", "GB"):
        if size < 1024 or unit == "GB":
            return f"{size:.0f} {unit}" if unit == "B" else f"{size:.1f} {unit}"
        size /= 1024
    return f"{size:.1f} GB"


def sheet_summary(sheets: Iterable[SheetInfo]) -> str:
    """'5 sheets - 2 charts - 1 hidden' for the file card."""
    sheets = list(sheets)
    parts = [f"{len(sheets)} sheet" + ("" if len(sheets) == 1 else "s")]
    charts = sum(1 for s in sheets if s.kind == KIND_CHART)
    hidden = sum(1 for s in sheets if not s.printable)
    if charts:
        parts.append(f"{charts} chart" + ("" if charts == 1 else "s"))
    if hidden:
        parts.append(f"{hidden} hidden")
    return " - ".join(parts)
