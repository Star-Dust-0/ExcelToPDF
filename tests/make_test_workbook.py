"""Build the workbook the Excel tests print: mixed layout, a hidden sheet and a chart."""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.chart import BarChart, Reference


def build(path: str | Path) -> Path:
    target = Path(path)
    wb = Workbook()

    summary = wb.active
    summary.title = "Summary"
    summary["A1"] = "Quarterly summary"
    summary["A1"].font = Font(bold=True, size=14)
    for row in range(3, 20):
        summary.cell(row=row, column=1, value=f"Item {row - 2}")
        summary.cell(row=row, column=2, value=row * 10)
    summary.print_area = "A1:F20"

    wide = wb.create_sheet("Landscape")
    wide["A1"] = "Wide table"
    for row in range(2, 42):
        for col in range(1, 12):
            wide.cell(row=row, column=col, value=f"{col}-{row}")
    wide.page_setup.orientation = "landscape"
    wide.page_setup.fitToWidth = 1
    wide.sheet_properties.pageSetUpPr.fitToPage = True
    wide.print_area = "A1:K40"

    hidden = wb.create_sheet("HiddenNotes")
    hidden["A1"] = "This sheet is hidden and must never reach the PDF."
    hidden.sheet_state = "hidden"

    chart_sheet = wb.create_chartsheet("Chart1")
    chart = BarChart()
    chart.title = "Numbers"
    data = Reference(summary, min_col=2, min_row=3, max_row=19)
    chart.add_data(data, titles_from_data=False)
    chart_sheet.add_chart(chart)

    wb.save(target)
    return target


if __name__ == "__main__":
    import sys

    print(build(sys.argv[1] if len(sys.argv) > 1 else "test-workbook.xlsx"))
