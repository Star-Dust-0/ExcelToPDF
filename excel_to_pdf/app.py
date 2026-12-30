"""The window: drop a workbook, tick the sheets, print one PDF."""

from __future__ import annotations

import os
import queue
import subprocess
import sys
import threading
import webbrowser
from pathlib import Path

import customtkinter as ctk
from tkinter import filedialog, messagebox

from . import APP_NAME, __version__, updater
from . import settings, theme
from .log import log
from .dnd import hook_drop
from .excel import ExcelError, WorkbookSession
from .workbook import (
    KIND_CHART,
    Selection,
    SheetInfo,
    default_output_path,
    human_size,
    is_supported_workbook,
    sheet_summary,
    unique_output_path,
)

WINDOW_W, WINDOW_H = 940, 660


def resource_path(relative: str) -> Path:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent.parent))
    return base / relative


class App(ctk.CTk):
    def __init__(self, preload: Path | None = None, reader=None) -> None:
        super().__init__()
        self.reader = reader or self._read_with_excel
        self.settings = settings.load()
        self.mode = self._resolve_mode(self.settings.get("theme", "system"))
        ctk.set_appearance_mode(self.mode)
        self.palette = theme.palette(self.mode)

        self.workbook_path: Path | None = None
        self.sheets: list[SheetInfo] = []
        self.selection = Selection([])
        self.output_path: Path | None = None
        self.last_pdf: Path | None = None
        self.busy = False
        self.update_info = None
        self._queue: queue.Queue = queue.Queue()
        self._pump_id = None

        self.title(APP_NAME)
        self.geometry(self._start_geometry())
        self.minsize(780, 520)
        self.configure(fg_color=self.palette["background"])
        self._set_icon()

        log(f"start {__version__} python={sys.version.split()[0]}")
        self._build()
        self.drop_target = None
        self.after(200, self._hook_drop)
        self._pump_id = self.after(60, self._pump)
        self.bind("<Control-o>", lambda _e: self.browse())
        self.bind("<Control-O>", lambda _e: self.browse())
        self.bind("<Control-p>", lambda _e: self.start_export())
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(150, self._style_window)
        self.after(600, self._check_updates_async)
        if preload is not None and preload.exists():
            self.after(250, lambda: self.load_workbook(preload))

    # ---------------------------------------------------------------- theme

    def _resolve_mode(self, mode: str) -> str:
        if mode in ("dark", "light"):
            return mode
        return "dark" if theme.system_prefers_dark() else "light"

    def _start_geometry(self) -> str:
        """Never open taller or wider than the screen the window lands on."""
        try:
            screen_w = self.winfo_screenwidth()
            screen_h = self.winfo_screenheight()
        except Exception:  # noqa: BLE001
            return f"{WINDOW_W}x{WINDOW_H}"
        width = min(WINDOW_W, max(760, screen_w - 80))
        height = min(WINDOW_H, max(520, screen_h - 140))
        left = max(0, (screen_w - width) // 2)
        top = max(0, (screen_h - height) // 3)
        return f"{width}x{height}+{left}+{top}"

    def _style_window(self) -> None:
        theme.apply_window_style(self, self.mode == "dark")

    def _set_icon(self) -> None:
        ico = resource_path("assets/icon.ico")
        png = resource_path("assets/icon.png")
        try:
            if ico.exists():
                self.iconbitmap(str(ico))
            elif png.exists():
                from tkinter import PhotoImage

                self.iconphoto(True, PhotoImage(file=str(png)))
        except Exception:  # noqa: BLE001 - cosmetic only
            pass

    def change_theme(self, choice: str) -> None:
        wanted = choice.lower()
        if wanted == self.settings.get("theme") and wanted in ("dark", "light"):
            return
        self.settings["theme"] = wanted
        settings.save(self.settings)
        self.mode = self._resolve_mode(wanted)
        ctk.set_appearance_mode(self.mode)
        self.palette = theme.palette(self.mode)
        self.configure(fg_color=self.palette["background"])
        self._build()
        self.after(80, self._style_window)

    # ---------------------------------------------------------------- layout

    def _build(self) -> None:
        for child in self.winfo_children():
            if isinstance(child, ctk.CTkFrame):
                child.destroy()
        p = self.palette
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", padx=24, pady=(18, 8))
        header.grid_columnconfigure(0, weight=1)
        titles = ctk.CTkFrame(header, fg_color="transparent")
        titles.grid(row=0, column=0, sticky="w")
        ctk.CTkLabel(
            titles,
            text=APP_NAME,
            font=ctk.CTkFont(theme.FONT_FAMILY_DISPLAY, 26, "bold"),
            text_color=p["text"],
        ).grid(row=0, column=0, sticky="w")
        ctk.CTkLabel(
            titles,
            text="Tick the sheets you want, then print them into one PDF.",
            font=ctk.CTkFont(theme.FONT_FAMILY, 13),
            text_color=p["muted"],
        ).grid(row=1, column=0, sticky="w", pady=(2, 0))
        switcher = ctk.CTkSegmentedButton(
            header,
            values=["System", "Light", "Dark"],
            command=self.change_theme,
            font=ctk.CTkFont(theme.FONT_FAMILY, 12),
            selected_color=p["accent"],
            selected_hover_color=p["accent_hover"],
            unselected_color=p["surface_alt"],
            unselected_hover_color=p["surface_hover"],
            text_color=p["text"],
            height=30,
        )
        current = {"system": "System", "light": "Light", "dark": "Dark"}[
            self.settings.get("theme", "system")
        ]
        switcher.set(current)
        switcher.grid(row=0, column=1, sticky="e")

        self.update_banner = ctk.CTkFrame(self, fg_color=p["surface"], corner_radius=8)
        self.update_banner.grid_columnconfigure(0, weight=1)
        self.update_label = ctk.CTkLabel(
            self.update_banner,
            text="",
            font=ctk.CTkFont(theme.FONT_FAMILY, 13),
            text_color=p["text"],
            anchor="w",
        )
        self.update_label.grid(row=0, column=0, sticky="ew", padx=14, pady=10)
        ctk.CTkButton(
            self.update_banner,
            text="Download",
            width=110,
            height=28,
            corner_radius=6,
            font=ctk.CTkFont(theme.FONT_FAMILY, 12),
            fg_color=p["accent"],
            hover_color=p["accent_hover"],
            text_color=p["accent_text"],
            command=self._open_update,
        ).grid(row=0, column=1, padx=(0, 12))

        body = ctk.CTkFrame(self, fg_color="transparent")
        body.grid(row=2, column=0, sticky="nsew", padx=24, pady=(0, 0))
        body.grid_columnconfigure(0, weight=1)
        body.grid_rowconfigure(1, weight=1)
        self._build_file_card(body)
        self._build_sheet_card(body)
        self._build_footer()

    def _build_file_card(self, parent) -> None:
        p = self.palette
        card = ctk.CTkFrame(parent, fg_color=p["surface"], corner_radius=10, border_width=1,
                            border_color=p["border"])
        card.grid(row=0, column=0, sticky="ew", pady=(6, 12))
        card.grid_columnconfigure(0, weight=1)
        if self.workbook_path is None:
            card.configure(border_width=2, border_color=p["drop_idle"])
            inner = ctk.CTkFrame(card, fg_color="transparent")
            inner.grid(row=0, column=0, sticky="ew", padx=20, pady=18)
            inner.grid_columnconfigure(0, weight=1)
            ctk.CTkLabel(
                inner,
                text="Drop a workbook here",
                font=ctk.CTkFont(theme.FONT_FAMILY, 17, "bold"),
                text_color=p["text"],
            ).grid(row=0, column=0, sticky="w")
            ctk.CTkLabel(
                inner,
                text="Excel files: .xlsx, .xlsm, .xlsb, .xls",
                font=ctk.CTkFont(theme.FONT_FAMILY, 12),
                text_color=p["muted"],
            ).grid(row=1, column=0, sticky="w", pady=(2, 0))
            ctk.CTkButton(
                inner,
                text="Choose a file",
                width=140,
                height=34,
                corner_radius=6,
                font=ctk.CTkFont(theme.FONT_FAMILY, 13),
                fg_color=p["accent"],
                hover_color=p["accent_hover"],
                text_color=p["accent_text"],
                command=self.browse,
            ).grid(row=0, column=1, rowspan=2, padx=(16, 0))
            card.bind("<Button-1>", lambda _e: self.browse())
            inner.bind("<Button-1>", lambda _e: self.browse())
            return

        info = ctk.CTkFrame(card, fg_color="transparent")
        info.grid(row=0, column=0, sticky="ew", padx=18, pady=14)
        info.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(
            info,
            text=self.workbook_path.name,
            font=ctk.CTkFont(theme.FONT_FAMILY, 16, "bold"),
            text_color=p["text"],
            anchor="w",
        ).grid(row=0, column=0, sticky="ew")
        ctk.CTkLabel(
            info,
            text=f"{self.workbook_path.parent}  -  {human_size(self.workbook_path.stat().st_size)}"
            if self.workbook_path.exists() else str(self.workbook_path.parent),
            font=ctk.CTkFont(theme.FONT_FAMILY, 11),
            text_color=p["muted"],
            anchor="w",
        ).grid(row=1, column=0, sticky="ew", pady=(2, 0))
        ctk.CTkLabel(
            info,
            text=sheet_summary(self.sheets),
            font=ctk.CTkFont(theme.FONT_FAMILY, 12),
            text_color=p["muted"],
            anchor="w",
        ).grid(row=2, column=0, sticky="ew", pady=(6, 0))
        ctk.CTkButton(
            info,
            text="Change file",
            width=120,
            height=32,
            corner_radius=6,
            font=ctk.CTkFont(theme.FONT_FAMILY, 12),
            fg_color=p["surface_alt"],
            hover_color=p["surface_hover"],
            text_color=p["text"],
            command=self.browse,
        ).grid(row=0, column=1, rowspan=3, padx=(16, 0))

    def _build_sheet_card(self, parent) -> None:
        p = self.palette
        card = ctk.CTkFrame(parent, fg_color=p["surface"], corner_radius=10, border_width=1,
                            border_color=p["border"])
        card.grid(row=1, column=0, sticky="nsew")
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(1, weight=1)

        head = ctk.CTkFrame(card, fg_color="transparent")
        head.grid(row=0, column=0, sticky="ew", padx=18, pady=(14, 6))
        head.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(
            head,
            text="Sheets",
            font=ctk.CTkFont(theme.FONT_FAMILY, 15, "bold"),
            text_color=p["text"],
        ).grid(row=0, column=0, sticky="w")
        self.count_label = ctk.CTkLabel(
            head,
            text=self._count_text(),
            font=ctk.CTkFont(theme.FONT_FAMILY, 12),
            text_color=p["muted"],
        )
        self.count_label.grid(row=0, column=1, sticky="w", padx=(10, 0))
        ctk.CTkButton(
            head, text="Select all", width=90, height=26, corner_radius=6,
            font=ctk.CTkFont(theme.FONT_FAMILY, 12), fg_color=p["surface_alt"],
            hover_color=p["surface_hover"], text_color=p["text"],
            command=lambda: self._bulk(True),
        ).grid(row=0, column=2, padx=(0, 8))
        ctk.CTkButton(
            head, text="None", width=70, height=26, corner_radius=6,
            font=ctk.CTkFont(theme.FONT_FAMILY, 12), fg_color=p["surface_alt"],
            hover_color=p["surface_hover"], text_color=p["text"],
            command=lambda: self._bulk(False),
        ).grid(row=0, column=3)

        self.sheet_scroll = ctk.CTkScrollableFrame(
            card, fg_color="transparent", corner_radius=0,
            scrollbar_button_color=p["surface_alt"],
            scrollbar_button_hover_color=p["surface_hover"],
        )
        self.sheet_scroll.grid(row=1, column=0, sticky="nsew", padx=(10, 6), pady=(0, 10))
        self.sheet_scroll.grid_columnconfigure(0, weight=1)
        self.sheet_vars: dict[str, ctk.BooleanVar] = {}
        if not self.sheets:
            ctk.CTkLabel(
                self.sheet_scroll,
                text="No workbook open yet.",
                font=ctk.CTkFont(theme.FONT_FAMILY, 13),
                text_color=p["muted"],
            ).grid(row=0, column=0, sticky="w", padx=10, pady=14)
        for index, sheet in enumerate(self.sheets):
            self._add_sheet_row(index, sheet)

    def _add_sheet_row(self, index: int, sheet: SheetInfo) -> None:
        p = self.palette
        row = ctk.CTkFrame(self.sheet_scroll, fg_color=p["surface_alt"], corner_radius=6)
        row.grid(row=index, column=0, sticky="ew", padx=4, pady=3)
        row.grid_columnconfigure(0, weight=1)
        var = ctk.BooleanVar(value=self.selection.is_chosen(sheet.name))
        self.sheet_vars[sheet.name] = var
        box = ctk.CTkCheckBox(
            row,
            text=sheet.name,
            variable=var,
            font=ctk.CTkFont(theme.FONT_FAMILY, 13),
            text_color=p["text"] if sheet.printable else p["muted"],
            fg_color=p["accent"],
            hover_color=p["accent_hover"],
            border_color=p["muted"],
            checkbox_width=18,
            checkbox_height=18,
            corner_radius=4,
            command=lambda name=sheet.name: self._toggle(name),
        )
        box.grid(row=0, column=0, sticky="w", padx=14, pady=9)
        if not sheet.printable:
            box.configure(state="disabled")
        detail_parts = []
        if sheet.kind == KIND_CHART:
            detail_parts.append("Chart")
        if sheet.state_label:
            detail_parts.append(sheet.state_label)
        if sheet.orientation:
            detail_parts.append(sheet.orientation.title())
        if sheet.print_area_label:
            detail_parts.append(sheet.print_area_label)
        ctk.CTkLabel(
            row,
            text="   ".join(detail_parts),
            font=ctk.CTkFont(theme.FONT_FAMILY, 11),
            text_color=p["muted"],
            anchor="e",
        ).grid(row=0, column=1, sticky="e", padx=14)

    def _build_footer(self) -> None:
        p = self.palette
        footer = ctk.CTkFrame(self, fg_color="transparent")
        footer.grid(row=3, column=0, sticky="ew", padx=24, pady=(12, 16))
        footer.grid_columnconfigure(0, weight=1)
        self.status_label = ctk.CTkLabel(
            footer,
            text="",
            font=ctk.CTkFont(theme.FONT_FAMILY, 12),
            text_color=p["muted"],
            anchor="w",
        )
        self.status_label.grid(row=0, column=0, sticky="ew")
        self.progress = ctk.CTkProgressBar(
            footer, height=4, corner_radius=2,
            progress_color=p["accent"], fg_color=p["surface_alt"],
        )
        self.progress.grid(row=1, column=0, sticky="ew", pady=(6, 0))
        self.progress.set(0)
        self.progress.grid_remove()

        buttons = ctk.CTkFrame(footer, fg_color="transparent")
        buttons.grid(row=0, column=1, rowspan=2, padx=(16, 0), sticky="e")
        self.open_pdf_button = ctk.CTkButton(
            buttons, text="Open PDF", width=110, height=36, corner_radius=6,
            font=ctk.CTkFont(theme.FONT_FAMILY, 13), fg_color=p["surface_alt"],
            hover_color=p["surface_hover"], text_color=p["text"],
            command=self._open_pdf, state="disabled" if not self.last_pdf else "normal",
        )
        self.open_pdf_button.grid(row=0, column=0, padx=(0, 8))
        self.folder_button = ctk.CTkButton(
            buttons, text="Open folder", width=110, height=36, corner_radius=6,
            font=ctk.CTkFont(theme.FONT_FAMILY, 13), fg_color=p["surface_alt"],
            hover_color=p["surface_hover"], text_color=p["text"],
            command=self._open_folder,
        )
        self.folder_button.grid(row=0, column=1, padx=(0, 8))
        self.print_button = ctk.CTkButton(
            buttons, text="Print to PDF", width=150, height=36, corner_radius=6,
            font=ctk.CTkFont(theme.FONT_FAMILY, 14, "bold"), fg_color=p["accent"],
            hover_color=p["accent_hover"], text_color=p["accent_text"],
            command=self.start_export,
        )
        self.print_button.grid(row=0, column=2)
        self._update_footer()

    def _count_text(self) -> str:
        if not self.sheets:
            return ""
        total = len(self.sheets)
        chosen = self.selection.count()
        return f"{chosen} of {total} selected"

    def _update_footer(self) -> None:
        if self.count_label.winfo_exists():
            self.count_label.configure(text=self._count_text())
        if self.workbook_path and self.sheets:
            target = self.output_path or default_output_path(self.workbook_path)
            if self.status_label.cget("text") in ("", "Done."):
                self.status_label.configure(text=f"Saves to {target}")
        if self.last_pdf:
            self.open_pdf_button.configure(state="normal")

    # ---------------------------------------------------------------- actions

    def _hook_drop(self) -> None:
        self.drop_target = hook_drop(self, self._on_drop)

    def _on_drop(self, paths: list[str]) -> None:
        for path in paths:
            if is_supported_workbook(path):
                self.load_workbook(Path(path))
                return
        messagebox.showwarning(
            APP_NAME,
            "That is not an Excel workbook. Drop a .xlsx, .xlsm, .xlsb or .xls file.",
        )

    def browse(self) -> None:
        if self.busy:
            return
        start = self.settings.get("last_folder") or str(Path.home() / "Documents")
        chosen = filedialog.askopenfilename(
            title="Choose a workbook",
            filetypes=[
                ("Excel workbooks", "*.xlsx *.xlsm *.xlsb *.xls *.xltx *.xltm"),
                ("All files", "*.*"),
            ],
            initialdir=start,
        )
        if chosen:
            self.load_workbook(Path(chosen))

    def load_workbook(self, path: Path) -> None:
        log(f"load {path}")
        if self.busy:
            return
        if not is_supported_workbook(path):
            messagebox.showwarning(APP_NAME, "Choose an Excel workbook (.xlsx, .xlsm, .xlsb, .xls).")
            return
        self._set_busy(True, f"Reading {path.name} with Excel...")
        threading.Thread(target=self._load_worker, args=(path,), daemon=True).start()

    @staticmethod
    def _read_with_excel(path: Path) -> list[SheetInfo]:
        session = WorkbookSession(path)
        try:
            return session.open()
        finally:
            session.close()

    def _load_worker(self, path: Path) -> None:
        try:
            import pythoncom

            pythoncom.CoInitialize()
        except Exception:  # noqa: BLE001 - not needed on some builds
            pass
        try:
            sheets = self.reader(path)
            self._post(lambda: self._loaded(path, sheets))
        except ExcelError as exc:
            self._post(lambda: self._failed(str(exc)))
        except Exception as exc:  # noqa: BLE001
            self._post(lambda: self._failed(f"Could not read the workbook: {exc}"))

    def _loaded(self, path: Path, sheets: list[SheetInfo]) -> None:
        log(f"loaded {path.name}: {[s.name for s in sheets]}")
        self.workbook_path = path
        self.sheets = sheets
        self.selection = Selection(sheets)
        self.output_path = default_output_path(path)
        self.settings["last_folder"] = str(path.parent)
        settings.save(self.settings)
        self._set_busy(False, "")
        self._build()
        self._update_footer()

    def _failed(self, message: str) -> None:
        log(f"failed: {message}")
        self._set_busy(False, "")
        self.status_label.configure(text=message, text_color=self.palette["danger"])
        messagebox.showerror(APP_NAME, message)

    def _toggle(self, name: str) -> None:
        self.selection.set(name, self.sheet_vars[name].get())
        self._update_footer()

    def _bulk(self, select: bool) -> None:
        if select:
            self.selection.select_all()
        else:
            self.selection.select_none()
        for name, var in self.sheet_vars.items():
            var.set(self.selection.is_chosen(name))
        self._update_footer()

    def start_export(self) -> None:
        if self.busy:
            return
        if self.workbook_path is None or not self.sheets:
            self.browse()
            return
        problem = self.selection.error()
        if problem:
            self.status_label.configure(text=problem, text_color=self.palette["danger"])
            return
        target = unique_output_path(default_output_path(self.workbook_path))
        self.output_path = target
        self._set_busy(True, "Starting Excel...")
        names = self.selection.chosen_names()
        threading.Thread(
            target=self._export_worker, args=(self.workbook_path, names, target), daemon=True
        ).start()

    def _export_worker(self, path: Path, names: list[str], target: Path) -> None:
        try:
            import pythoncom

            pythoncom.CoInitialize()
        except Exception:  # noqa: BLE001
            pass
        try:
            session = WorkbookSession(path)
            try:
                session.open()
                result = session.export(names, target, progress=self._progress)
            finally:
                session.close()
            self._post(lambda: self._exported(result.pdf_path, result.size_bytes))
        except ExcelError as exc:
            self._post(lambda: self._failed(str(exc)))
        except Exception as exc:  # noqa: BLE001
            self._post(lambda: self._failed(f"Printing failed: {exc}"))

    def _pump(self) -> None:
        """Run worker results on the tkinter thread, the only thread allowed to touch it."""
        try:
            while True:
                task = self._queue.get_nowait()
                task()
        except queue.Empty:
            pass
        except Exception:  # noqa: BLE001 - one bad result must not stop the window
            pass
        self._pump_id = self.after(60, self._pump)

    def _post(self, task) -> None:
        self._queue.put(task)

    def _progress(self, message: str) -> None:
        self._post(lambda: self.status_label.configure(text=message))

    def _exported(self, pdf: Path, size: int) -> None:
        log(f"exported {pdf} ({size} bytes)")
        self.last_pdf = pdf
        self._set_busy(False, f"Saved {pdf.name}  -  {human_size(size)}")
        self.status_label.configure(text_color=self.palette["success"])

    def _set_busy(self, busy: bool, message: str) -> None:
        self.busy = busy
        state = "disabled" if busy else "normal"
        for button in (self.print_button, self.folder_button, self.open_pdf_button):
            button.configure(state=state)
        if busy:
            self.progress.grid()
            self.progress.configure(mode="indeterminate")
            self.progress.start()
        else:
            self.progress.stop()
            self.progress.configure(mode="determinate")
            self.progress.set(1 if self.last_pdf else 0)
            self.progress.grid_remove()
        if message:
            self.status_label.configure(text=message, text_color=self.palette["muted"])

    # ---------------------------------------------------------------- outputs

    def _open_pdf(self) -> None:
        if self.last_pdf and self.last_pdf.exists():
            os.startfile(str(self.last_pdf))  # noqa: S606 - opening our own file

    def _open_folder(self) -> None:
        folder = (self.last_pdf.parent if self.last_pdf else
                  self.workbook_path.parent if self.workbook_path else None)
        if folder and Path(folder).exists():
            subprocess.Popen(["explorer", str(folder)])

    # ---------------------------------------------------------------- updates

    def _check_updates_async(self) -> None:
        if not self.settings.get("check_updates", True):
            return
        threading.Thread(target=self._check_updates, daemon=True).start()

    def _check_updates(self) -> None:
        info = updater.latest()
        if info:
            self.update_info = info
            self._post(self._show_update)

    def _show_update(self) -> None:
        if not self.update_info:
            return
        self.update_label.configure(
            text=f"Version {self.update_info.version} is available. You have {__version__}."
        )
        self.update_banner.grid(row=1, column=0, sticky="ew", padx=24, pady=(0, 4))
        self.update_banner.lift()

    def _open_update(self) -> None:
        if self.update_info:
            webbrowser.open(self.update_info.url)

    def about(self) -> None:
        messagebox.showinfo(
            f"About {APP_NAME}",
            f"{APP_NAME} {__version__}\n\n"
            "Print any workbook's sheets into one PDF through real Excel, so print "
            "areas, page setup, headers and footers come out exactly as Excel makes "
            "them.\n\n"
            f"{REPO_URL}\n\nbrought to you by Instinct - https://instinct.com",
        )

    def _on_close(self) -> None:
        if self._pump_id is not None:
            try:
                self.after_cancel(self._pump_id)
            except Exception:  # noqa: BLE001
                pass
            self._pump_id = None
        try:
            if self.drop_target is not None:
                self.drop_target.remove()
        except Exception:  # noqa: BLE001
            pass
        self.destroy()


def main(preload: Path | None = None, reader=None) -> int:
    theme.enable_dpi_awareness()
    theme.set_app_user_model_id()
    app = App(preload=preload, reader=reader)
    app.mainloop()
    return 0
