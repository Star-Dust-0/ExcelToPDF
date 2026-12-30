"""Check the project's releases for a newer version. Silent when offline."""

from __future__ import annotations

import json
import urllib.request
from dataclasses import dataclass

from . import REPO_URL, __version__

RELEASES_API = "https://api.github.com/repos/Star-Dust-0/ExcelToPDF/releases/latest"
TIMEOUT_SECONDS = 6


@dataclass
class UpdateInfo:
    version: str
    url: str


def _as_tuple(text: str) -> tuple[int, ...]:
    parts: list[int] = []
    for chunk in (text or "").lstrip("vV").split("."):
        digits = "".join(ch for ch in chunk if ch.isdigit())
        parts.append(int(digits) if digits else 0)
    while len(parts) < 3:
        parts.append(0)
    return tuple(parts[:3])


def is_newer(remote: str, local: str = __version__) -> bool:
    return _as_tuple(remote) > _as_tuple(local)


def latest() -> UpdateInfo | None:
    """The newest published release when it is newer than this build, else None."""
    request = urllib.request.Request(
        RELEASES_API,
        headers={"Accept": "application/vnd.github+json", "User-Agent": "ExcelToPDF"},
    )
    try:
        with urllib.request.urlopen(request, timeout=TIMEOUT_SECONDS) as response:
            payload = json.loads(response.read().decode("utf-8"))
    except Exception:  # noqa: BLE001 - offline, rate limited, no releases yet
        return None
    tag = str(payload.get("tag_name") or "")
    url = str(payload.get("html_url") or REPO_URL + "/releases/latest")
    if payload.get("draft") or not tag:
        return None
    if is_newer(tag):
        return UpdateInfo(version=tag.lstrip("vV"), url=url)
    return None
