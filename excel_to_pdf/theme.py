"""Fluent-ish colours and the few native Windows touches tkinter cannot do itself."""

from __future__ import annotations

import ctypes
import sys

DARK = {
    "background": "#202020",
    "surface": "#2B2B2B",
    "surface_alt": "#323232",
    "surface_hover": "#3A3A3A",
    "border": "#3D3D3D",
    "text": "#FFFFFF",
    "muted": "#B0B0B0",
    "accent": "#0078D4",
    "accent_hover": "#1A88DF",
    "accent_text": "#FFFFFF",
    "danger": "#FF99A4",
    "success": "#6CCB5F",
    "drop_idle": "#3A3A3A",
    "drop_active": "#0F6CBD",
}

LIGHT = {
    "background": "#F3F3F3",
    "surface": "#FFFFFF",
    "surface_alt": "#F9F9F9",
    "surface_hover": "#F0F0F0",
    "border": "#E1E1E1",
    "text": "#1B1B1B",
    "muted": "#5D5D5D",
    "accent": "#005FB8",
    "accent_hover": "#0A6FC2",
    "accent_text": "#FFFFFF",
    "danger": "#C42B1C",
    "success": "#0F7B0F",
    "drop_idle": "#E8E8E8",
    "drop_active": "#CCE4F7",
}

FONT_FAMILY = "Segoe UI Variable Text"
FONT_FAMILY_DISPLAY = "Segoe UI Variable Display"


def palette(mode: str) -> dict[str, str]:
    return DARK if (mode or "").lower() == "dark" else LIGHT


def enable_dpi_awareness() -> None:
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:  # noqa: BLE001 - older Windows
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:  # noqa: BLE001
            pass


def set_app_user_model_id(app_id: str = "Star-Dust-0.ExcelToPDF") -> None:
    """Keeps the taskbar icon separate from python.exe and lets Windows remember it."""
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(app_id)
    except Exception:  # noqa: BLE001
        pass


def apply_window_style(window, dark: bool) -> None:
    """Dark title bar and rounded corners, the two things Windows draws for us."""
    if sys.platform != "win32":
        return
    try:
        window.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(window.winfo_id())
        if not hwnd:
            hwnd = window.winfo_id()
        DWMWA_USE_IMMERSIVE_DARK_MODE = 20
        DWMWA_WINDOW_CORNER_PREFERENCE = 33
        DWMWCP_ROUND = 2
        value = ctypes.c_int(1 if dark else 0)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(
            hwnd, DWMWA_USE_IMMERSIVE_DARK_MODE, ctypes.byref(value), ctypes.sizeof(value)
        )
        corner = ctypes.c_int(DWMWCP_ROUND)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(
            hwnd, DWMWA_WINDOW_CORNER_PREFERENCE, ctypes.byref(corner), ctypes.sizeof(corner)
        )
    except Exception:  # noqa: BLE001 - cosmetic only
        pass


def system_prefers_dark() -> bool:
    if sys.platform != "win32":
        return True
    try:
        import winreg

        key = winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize",
        )
        with key:
            value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
        return int(value) == 0
    except Exception:  # noqa: BLE001
        return True
