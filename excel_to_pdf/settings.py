"""Small settings file: theme and the folder last used."""

from __future__ import annotations

import json
import os
from pathlib import Path
from typing import Any

APP_FOLDER = "ExcelToPDF"
DEFAULTS: dict[str, Any] = {
    "theme": "system",
    "last_folder": "",
    "check_updates": True,
}


def settings_path() -> Path:
    base = os.environ.get("APPDATA") or str(Path.home())
    return Path(base) / APP_FOLDER / "settings.json"


def load() -> dict[str, Any]:
    data = dict(DEFAULTS)
    try:
        raw = settings_path().read_text(encoding="utf-8")
        stored = json.loads(raw)
    except (OSError, ValueError):
        return data
    if isinstance(stored, dict):
        for key in DEFAULTS:
            if key in stored and isinstance(stored[key], type(DEFAULTS[key])):
                data[key] = stored[key]
    return data


def save(values: dict[str, Any]) -> None:
    path = settings_path()
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(values, indent=2), encoding="utf-8")
    except OSError:
        pass
