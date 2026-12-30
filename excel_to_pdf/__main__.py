"""Entry point, plus a headless self test the build checks the packaged exe with."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path


def _self_test(workbook: str, report: str) -> int:
    from .excel import ExcelError, WorkbookSession
    from .workbook import Selection, default_output_path

    result: dict[str, object] = {"ok": False}
    try:
        path = Path(workbook)
        session = WorkbookSession(path)
        try:
            sheets = session.open()
            selection = Selection(sheets)
            names = selection.chosen_names()
            target = default_output_path(path)
            export = session.export(names, target)
        finally:
            session.close()
        result = {
            "ok": True,
            "workbook": str(path),
            "sheets": [s.name for s in sheets],
            "printed": names,
            "pdf": str(export.pdf_path),
            "bytes": export.size_bytes,
        }
        Path(report).write_text(json.dumps(result, indent=2), encoding="utf-8")
        return 0
    except ExcelError as exc:
        result["error"] = str(exc)
    except Exception as exc:  # noqa: BLE001
        result["error"] = f"{type(exc).__name__}: {exc}"
    Path(report).write_text(json.dumps(result, indent=2), encoding="utf-8")
    return 1


def main(argv: list[str] | None = None) -> int:
    from .log import log

    parser = argparse.ArgumentParser(prog="ExcelToPDF", add_help=True)
    parser.add_argument("--self-test", metavar="WORKBOOK", help=argparse.SUPPRESS)
    parser.add_argument("--report", metavar="FILE", help=argparse.SUPPRESS)
    parser.add_argument("--version", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument(
        "--preview",
        metavar="WORKBOOK",
        help=argparse.SUPPRESS,
    )
    parser.add_argument("workbook", nargs="?", help=argparse.SUPPRESS)
    args, _unknown = parser.parse_known_args(argv)

    if args.version:
        from . import __version__

        print(__version__)
        return 0
    if args.self_test:
        return _self_test(args.self_test, args.report or "self-test.json")

    from .app import main as run_app

    log(f"argv {argv if argv is not None else sys.argv[1:]}")
    if args.preview:
        from .preview import read_sheets

        return run_app(Path(args.preview), reader=read_sheets)
    preload = Path(args.workbook) if args.workbook else None
    return run_app(preload)


if __name__ == "__main__":
    sys.exit(main())
