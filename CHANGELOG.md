# Changelog

## 1.0.0

First release.

- Drop a workbook on the window, or pick it with the file dialog.
- Every sheet is listed with its orientation and print area; chart sheets and hidden sheets are marked.
- Tick all sheets or a custom set, then print them into one PDF in workbook order.
- Excel does the printing, so print areas, page setup, headers, footers and page breaks are Excel's own.
- The workbook opens read-only in a hidden Excel instance and is never saved; macros never run.
- Existing PDFs are never overwritten; the next free name is used.
- Password-protected, locked and empty sheets report a clear message instead of failing silently.
- Light and dark themes following Windows, with a System/Light/Dark switch.
- Built-in update check against the project releases.
- Installer with a desktop shortcut option and a Start Menu entry, a portable zip and a single-file build.
