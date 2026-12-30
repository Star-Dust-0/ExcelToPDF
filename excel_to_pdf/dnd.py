"""Drop files on the window.

tkinter has no file drop of its own, so this accepts WM_DROPFILES on the
window's own handle and hands the paths back on the tkinter thread.
"""

from __future__ import annotations

import ctypes
import sys

WM_DROPFILES = 0x0233
GWLP_WNDPROC = -4

_is_windows = sys.platform == "win32"

if _is_windows:  # pragma: no cover - only importable on Windows
    from ctypes import wintypes

    WNDPROC = ctypes.WINFUNCTYPE(
        ctypes.c_longlong, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM
    )
else:  # pragma: no cover
    WNDPROC = None


def drag_query_files(hdrop: int) -> list[str]:
    """Read the file names out of an HDROP, the way the shell does."""
    shell32 = ctypes.windll.shell32
    shell32.DragQueryFileW.argtypes = [
        ctypes.c_void_p,
        ctypes.c_uint,
        ctypes.c_wchar_p,
        ctypes.c_uint,
    ]
    shell32.DragQueryFileW.restype = ctypes.c_uint
    count = shell32.DragQueryFileW(ctypes.c_void_p(hdrop), 0xFFFFFFFF, None, 0)
    paths: list[str] = []
    for index in range(count):
        length = shell32.DragQueryFileW(ctypes.c_void_p(hdrop), index, None, 0)
        buffer = ctypes.create_unicode_buffer(length + 1)
        shell32.DragQueryFileW(ctypes.c_void_p(hdrop), index, buffer, length + 1)
        paths.append(buffer.value)
    return paths


class DropTarget:
    """Keeps the window procedure alive for as long as the window exists."""

    def __init__(self, window, on_drop):
        self.window = window
        self.on_drop = on_drop
        self.hwnd = 0
        self.old_proc = 0
        self.proc = None

    def install(self) -> bool:
        if not _is_windows:
            return False
        try:
            user32 = ctypes.windll.user32
            self.hwnd = user32.GetParent(self.window.winfo_id()) or self.window.winfo_id()
            ctypes.windll.shell32.DragAcceptFiles(ctypes.c_void_p(self.hwnd), True)
            self.proc = WNDPROC(self._wndproc)
            set_long = getattr(user32, "SetWindowLongPtrW", user32.SetWindowLongW)
            set_long.restype = ctypes.c_void_p
            set_long.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_void_p]
            self.old_proc = set_long(
                ctypes.c_void_p(self.hwnd),
                GWLP_WNDPROC,
                ctypes.cast(self.proc, ctypes.c_void_p),
            )
            return bool(self.old_proc)
        except Exception:  # noqa: BLE001 - the Browse button still works
            return False

    def _wndproc(self, hwnd, msg, wparam, lparam):
        if msg == WM_DROPFILES:
            try:
                paths = drag_query_files(int(wparam))
                ctypes.windll.shell32.DragFinish(ctypes.c_void_p(int(wparam)))
                if paths:
                    self.window.after(0, lambda p=paths: self.on_drop(p))
            except Exception:  # noqa: BLE001
                pass
            return 0
        user32 = ctypes.windll.user32
        call = getattr(user32, "CallWindowProcW", user32.CallWindowProcA)
        call.restype = ctypes.c_longlong
        call.argtypes = [
            ctypes.c_void_p,
            ctypes.c_void_p,
            ctypes.c_uint,
            ctypes.c_void_p,
            ctypes.c_void_p,
        ]
        return call(
            ctypes.c_void_p(self.old_proc), ctypes.c_void_p(hwnd), msg, wparam, lparam
        )

    def remove(self) -> None:
        if not _is_windows or not self.hwnd or not self.old_proc:
            return
        try:
            user32 = ctypes.windll.user32
            set_long = getattr(user32, "SetWindowLongPtrW", user32.SetWindowLongW)
            set_long.restype = ctypes.c_void_p
            set_long.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_void_p]
            set_long(ctypes.c_void_p(self.hwnd), GWLP_WNDPROC, ctypes.c_void_p(self.old_proc))
        except Exception:  # noqa: BLE001
            pass


def hook_drop(window, on_drop) -> DropTarget:
    target = DropTarget(window, on_drop)
    target.install()
    return target
