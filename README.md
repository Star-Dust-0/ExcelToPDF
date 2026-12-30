<div align="center">

<img src="assets/icon.png" alt="ExcelToPDF icon" width="96" height="96">

# ExcelToPDF

**Print the sheets of any workbook into one PDF, through real Excel.**

![Platform](https://img.shields.io/badge/platform-Windows%2010%20%7C%2011-blue)
![Version](https://img.shields.io/badge/version-1.0.0-orange)
![License](https://img.shields.io/badge/license-MIT-green)

[Download](https://github.com/Star-Dust-0/ExcelToPDF/releases/latest) · [Features](#features) · [Screenshot](#screenshot) · [Install](#download-and-install)

</div>

ExcelToPDF opens your workbook in a private, invisible copy of Microsoft Excel, lists every sheet it contains, and prints the sheets you tick into a single PDF. Because Excel does the printing, the result is exactly what Excel would send to a printer: print areas, page setup, orientation, scaling, headers, footers and page breaks all come out the way you set them. The workbook is opened read-only and never saved.

## Features

| Feature | What it does |
| --- | --- |
| **Drop a workbook on the window** | Drag an `.xlsx`, `.xlsm`, `.xlsb` or `.xls` file onto the window, or pick it with the file dialog. |
| **Every sheet listed** | Worksheets and chart sheets, with their orientation and print area shown next to the name, so you can see what will print. |
| **All sheets or a custom set** | Tick what you want, or press Select all. Hidden sheets are listed but stay unticked, because Excel cannot print them. |
| **One PDF out** | The ticked sheets print into one PDF, in workbook order, next to the original file. An existing PDF is never overwritten. |
| **Real Excel printing** | Print areas, page setup, headers and footers, scaling and page breaks are Excel's own, not a re-implementation. |
| **Your file is untouched** | The workbook opens read-only in a hidden Excel instance that closes itself afterwards, and macros never run. |
| **Clear errors** | A password-protected file, a locked file, a sheet with nothing on it: each one gets a sentence that says what to do. |
| **Light and dark** | Follows the Windows theme, with a switch for System, Light and Dark. |
| **Built-in update check** | Checks the project releases and offers the download when a newer version is out. |
| **Nothing leaves the PC** | No account, no telemetry, no upload; the only network call is the update check. |

## Screenshot

<div align="center">

<img src="docs/screenshot-main.png" alt="The ExcelToPDF window in the light theme, with a workbook loaded and its sheets listed" width="860">

<img src="docs/screenshot-dark.png" alt="The same window in the dark theme" width="860">

</div>

## Download and install

The current version is **1.0.0**. Get it from the [latest release](https://github.com/Star-Dust-0/ExcelToPDF/releases/latest):

1. Download the installer and run it, then allow it to install.
2. Open ExcelToPDF, drop a workbook on the window.
3. Tick the sheets, press **Print to PDF**, and the PDF opens next to your workbook.

Three downloads are published for every version:

| Download | What it is |
| --- | --- |
| `ExcelToPDF-v1.0.0-installer-win-x64.exe` | Installs to `C:\Program Files\ExcelToPDF`, with a Start Menu entry and an optional desktop shortcut. |
| `ExcelToPDF-v1.0.0-portable-win-x64.zip` | Extract the folder and run `ExcelToPDF.exe`. Nothing to install. |
| `ExcelToPDF-v1.0.0-full-win-x64.zip` | The single-file build: one `ExcelToPDF.exe` with everything inside. |

## Requirements

- Windows 10 or Windows 11, 64-bit.
- The desktop version of Microsoft Excel: Microsoft 365, or Excel 2016 and newer. ExcelToPDF drives the Excel you already have; it does not ship one.

## Project structure

```
ExcelToPDF/
├── excel_to_pdf/                 the app
│   ├── app.py                    the window
│   ├── excel.py                  Excel automation: open, list sheets, print
│   ├── workbook.py               sheet model and selection rules
│   ├── dnd.py                    drag and drop onto the window
│   ├── theme.py                  colours and the native dark title bar
│   ├── settings.py               theme and last folder
│   └── updater.py                update check
├── tests/                        the test suite, including real Excel printing
├── build/                        PyInstaller specs and the window capture script
├── installer/ExcelToPDF.iss      the Inno Setup installer script
├── assets/                       icon and the icon generator
└── .github/workflows/            CI, release and screenshot workflows
```

## Branches and releases

`main` is the only branch, and every change lands on it. Releases are cut from `main` by the release workflow, which tests the app against real Excel, builds the three downloads, checks the installer, and publishes them on the [releases page](https://github.com/Star-Dust-0/ExcelToPDF/releases). The notes for each version live in `CHANGELOG.md`.

## Privacy

ExcelToPDF works on the file you drop and nothing else. It writes the PDF next to your workbook, keeps its settings in `%APPDATA%\ExcelToPDF`, and sends no document, sheet name or path anywhere. The only network call is the update check against this repository's releases.

## Credit and license

MIT. See [LICENSE](LICENSE).

<div align="center">

**brought to you by [Instinct](https://instinct.com)**

</div>
