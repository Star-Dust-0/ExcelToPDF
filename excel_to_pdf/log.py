"""A small log file, so a failure on someone else's PC can be read afterwards."""

from __future__ import annotations

import datetime as _dt
from pathlib import Path

from .settings import APP_FOLDER


def log_path() -> Path:
    import os

    base = os.environ.get("APPDATA") or str(Path.home())
    return Path(base) / APP_FOLDER / "app.log"


def log(message: str) -> None:
    try:
        path = log_path()
        path.parent.mkdir(parents=True, exist_ok=True)
        if path.exists() and path.stat().st_size > 512_000:
            path.write_text("", encoding="utf-8")
        stamp = _dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with path.open("a", encoding="utf-8") as handle:
            handle.write(f"{stamp}  {message}\n")
    except Exception:  # noqa: BLE001 - logging must never break the app
        pass
