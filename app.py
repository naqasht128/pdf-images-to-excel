import os
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText
from datetime import datetime
import ctypes

from table_extractor import TableExtractor, collect_input_files


# ── VS Code Dark+ Palette (from blueprint) ──────────────────────────
BG_DARK = "#1e1e1e"       # Main Window Background
CARD_BG = "#252526"       # Cards, Frames & Dialog Surfaces
BORDER_COLOR = "#383838"  # Subtle borders & dividers
INPUT_BG = "#2d2d2d"      # Entry fields & text consoles
TEXT_WHITE = "#ffffff"    # High-contrast headings
TEXT_MAIN = "#cccccc"     # Body text & primary labels
TEXT_MUTED = "#8b949e"    # Subtitles, captions & timestamps
ACCENT_GREEN = "#238636"  # Primary actions (Start)
ACCENT_GREEN_HOVER = "#2ea043"
ACCENT_BLUE = "#007acc"   # Links, secondary accents
BTN_SEC_BG = "#3a3d41"    # Secondary buttons
BTN_SEC_HOVER = "#45494e"
UPDATE_BANNER_BG = "#1a314c"  # Royal blue update banner
UI_FONT = ("Segoe UI", 9)
MONO_FONT = ("Consolas", 9)

CURRENT_VERSION = "2.0.0"
LATEST_VERSION = "2.1.0"  # Simulated latest version for update banner demo


def set_dark_title_bar(window: tk.Tk | tk.Toplevel):
    """Enables Windows 10/11 native immersive dark mode title bar."""
    if sys.platform != "win32":
        return
    try:
        window.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(window.winfo_id())
        DWMWA_USE_IMMERSIVE_DARK_MODE = 20
        value = ctypes.c_int(1)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(
            hwnd, DWMWA_USE_IMMERSIVE_DARK_MODE, ctypes.byref(value), ctypes.sizeof(value)
        )
    except Exception:
        pass
class _StreamRedirector:
    """Redirect stdout/stderr writes to the UI log callback."""

    def __init__(self, log_fn):
        self.log_fn = log_fn
        self._buf = ""

    def write(self, text: str):
        if not text:
            return
        self._buf += text
        while "\n" in self._buf:
            line, self._buf = self._buf.split("\n", 1)
            if line.strip():
                self.log_fn(line)

    def flush(self):
        if self._buf.strip():
            self.log_fn(self._buf.strip())
            self._buf = ""


class PdfImagesToExcelApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("PDF & Images to Excel")
        self.root.geometry("820x650")
        self.root.minsize(700, 540)
        self.root.configure(bg=BG_DARK)

        set_dark_title_bar(root)

        # Window icon (title bar + taskbar)
        try:
            ico_path = "assets/app.ico"
            if getattr(sys, 'frozen', False):
                ico_path = os.path.join(sys._MEIPASS, "assets", "app.ico")
            self.root.iconbitmap(ico_path)
        except Exception:
            pass

        self.input_paths = []
        self.is_running = False
        self.update_available = LATEST_VERSION != CURRENT_VERSION
        self._build_ui()
        self._center_window()
        self._kickoff_update_check()
        # Ensure dark title bar applies after window is fully created
        self.root.after(100, lambda: set_dark_title_bar(self.root))

    # ── Styling ────────────────────────────────────────────────

    def _configure_styles(self, style: ttk.Style):
        try:
            style.theme_use("clam")
        except tk.TclError:
            return

        style.configure(".", font=UI_FONT, foreground=TEXT_MAIN, background=BG_DARK)
        style.configure("TFrame", background=BG_DARK)
        style.configure("Card.TFrame", background=CARD_BG, bordercolor=BORDER_COLOR,
                        relief="solid", borderwidth=1)
        style.configure("TLabelframe", background=CARD_BG, bordercolor=BORDER_COLOR,
                        relief="solid", borderwidth=1)
        style.configure("TLabelframe.Label", background=CARD_BG, foreground=ACCENT_BLUE,
                        font=UI_FONT)
        style.configure("TEntry", fieldbackground=INPUT_BG, bordercolor=BORDER_COLOR,
                        insertcolor=ACCENT_BLUE, lightcolor=BORDER_COLOR,
                        darkcolor=BORDER_COLOR, padding=5)
        style.map("TEntry", bordercolor=[("focus", ACCENT_BLUE)])
        style.configure("TButton", font=UI_FONT, background=BTN_SEC_BG,
                        foreground=TEXT_WHITE, bordercolor=BORDER_COLOR,
                        lightcolor=BTN_SEC_BG, darkcolor=BTN_SEC_BG, padding=(8, 4))
        style.map("TButton",
                  background=[("active", BTN_SEC_HOVER), ("pressed", BTN_SEC_HOVER)],
                  bordercolor=[("active", BORDER_COLOR)],
                  foreground=[("disabled", TEXT_MUTED)])
        style.configure("Primary.TButton", font=UI_FONT, background=ACCENT_GREEN,
                        foreground=TEXT_WHITE, bordercolor=ACCENT_GREEN,
                        lightcolor=ACCENT_GREEN, darkcolor=ACCENT_GREEN, padding=(10, 5))
        style.map("Primary.TButton",
                  background=[("active", ACCENT_GREEN_HOVER), ("pressed", ACCENT_GREEN)],
                  foreground=[("disabled", TEXT_MUTED)])
        style.configure("Accent.TButton", font=UI_FONT, background=ACCENT_BLUE,
                        foreground=TEXT_WHITE, bordercolor=ACCENT_BLUE,
                        lightcolor=ACCENT_BLUE, darkcolor=ACCENT_BLUE, padding=(8, 4))
        style.map("Accent.TButton",
                  background=[("active", "#0089d0"), ("pressed", "#0070a8")],
                  foreground=[("disabled", TEXT_MUTED)])
        style.configure("Horizontal.TProgressbar", troughcolor=INPUT_BG,
                        bordercolor=BORDER_COLOR, background=ACCENT_GREEN,
                        lightcolor=ACCENT_GREEN, darkcolor=ACCENT_GREEN)
        style.configure("TCheckbutton", background=CARD_BG, foreground=TEXT_MAIN, font=UI_FONT)
        style.map("TCheckbutton", background=[("disabled", CARD_BG)],
                  foreground=[("disabled", TEXT_MUTED)])

    # ── UI construction ────────────────────────────────────────

    def _build_ui(self):
        style = ttk.Style(self.root)
        self._configure_styles(style)

        container = tk.Frame(self.root, bg=BG_DARK)
        container.pack(fill="both", expand=True, padx=14, pady=12)

        # ── Header ──
        header = tk.Frame(container, bg=BG_DARK)
        header.pack(fill="x", pady=(0, 8))

        title_row = tk.Frame(header, bg=BG_DARK)
        title_row.pack(fill="x")

        ttk.Label(title_row, text="PDF & Images to Excel", font=("Segoe UI", 13, "bold"),
                  foreground=TEXT_WHITE, background=BG_DARK).pack(side="left")
        ttk.Label(title_row, text=f"  v{CURRENT_VERSION}", font=UI_FONT,
                  foreground=TEXT_MUTED, background=BG_DARK).pack(side="left", padx=(4, 0))
        ttk.Button(title_row, text="ⓘ About", command=self._show_about,
                   style="TButton").pack(side="right")

        ttk.Label(header, text="Extract tables from PDFs and images into formatted Excel workbooks",
                  font=UI_FONT, foreground=TEXT_MUTED, background=BG_DARK).pack(anchor="w", pady=(3, 0))

        # ── Dynamic Update Banner (royal blue) ──
        self.update_banner = tk.Frame(container, bg=UPDATE_BANNER_BG, height=32)
        self.update_banner.pack_propagate(False)

        banner_inner = tk.Frame(self.update_banner, bg=UPDATE_BANNER_BG)
        banner_inner.pack(fill="both", expand=True, padx=10, pady=4)

        self.update_msg = tk.Label(banner_inner, text="",
                                   font=UI_FONT, foreground=TEXT_WHITE,
                                   bg=UPDATE_BANNER_BG, anchor="w")
        self.update_msg.pack(side="left", fill="x", expand=True)

        banner_btns = tk.Frame(banner_inner, bg=UPDATE_BANNER_BG)
        banner_btns.pack(side="right")

        self.update_btn = tk.Button(banner_btns, text="⬇ Update Now",
                                    font=UI_FONT, bg=ACCENT_GREEN, fg=TEXT_WHITE,
                                    bd=0, padx=8, pady=2, cursor="hand2",
                                    command=self._update_now)
        self.update_btn.pack(side="left", padx=(0, 5))

        self.close_update_btn = tk.Button(banner_btns, text="✕",
                                          font=UI_FONT, bg=UPDATE_BANNER_BG,
                                          fg=TEXT_MUTED, bd=0, padx=5, pady=2,
                                          cursor="hand2", command=self._hide_update_banner)
        self.close_update_btn.pack(side="left")

        self._hide_update_banner()

        # ── 1. Input section card ──
        input_frame = ttk.LabelFrame(container, text="1  ·  Select Input Files / PDFs / Folder",
                                     style="TLabelframe", padding=8)
        input_frame.pack(fill="x", pady=(0, 7))

        # Files box — always visible, bordered, short from bottom
        box_outer = tk.Frame(input_frame, bg=BORDER_COLOR, highlightbackground=BORDER_COLOR,
                             highlightthickness=1)
        box_outer.pack(fill="x", pady=(0, 6))

        box_inner = tk.Frame(box_outer, bg=CARD_BG)
        box_inner.pack(fill="both", expand=True, padx=1, pady=1)

        self.empty_hint = tk.Label(box_inner,
                                   text="No files added yet — click “Add Images / PDFs” or “Add Folder” to begin.",
                                   font=UI_FONT, foreground=TEXT_MUTED, bg=CARD_BG)
        self.empty_hint.pack(anchor="center", pady=(10, 6))

        self.file_listbox = tk.Listbox(box_inner, height=5, selectmode=tk.EXTENDED,
                                       bg=INPUT_BG, fg=TEXT_MAIN, selectbackground=ACCENT_BLUE,
                                       selectforeground=TEXT_WHITE, activestyle="none",
                                       borderwidth=0, highlightthickness=0, font=UI_FONT)
        self.file_listbox.bind("<Delete>", lambda _e: self._remove_selected())
        scrollbar = ttk.Scrollbar(box_inner, orient="vertical", command=self.file_listbox.yview)
        self.file_listbox.configure(yscrollcommand=scrollbar.set)
        self.file_listbox.pack(side="left", fill="both", expand=True, padx=(6, 0), pady=(0, 6))
        scrollbar.pack(side="right", fill="y", padx=(0, 6), pady=(0, 6))

        # One row of all buttons below the box
        btn_row = ttk.Frame(input_frame, style="TFrame")
        btn_row.pack(fill="x")
        ttk.Button(btn_row, text="📄 Add Images / PDFs", command=self._add_files).pack(side="left", padx=(0, 5))
        ttk.Button(btn_row, text="📁 Add Folder", command=self._add_folder).pack(side="left", padx=(0, 5))
        ttk.Button(btn_row, text="🗑️ Remove Selected", command=self._remove_selected).pack(side="left", padx=(0, 5))
        ttk.Button(btn_row, text="🧹 Clear All", command=self._clear_all).pack(side="left")

        # ── 2. Destination section card ──
        output_frame = ttk.LabelFrame(container, text="2  ·  Destination Excel File",
                                      style="TLabelframe", padding=8)
        output_frame.pack(fill="x", pady=(0, 7))

        out_row = ttk.Frame(output_frame, style="TFrame")
        out_row.pack(fill="x", pady=(0, 5))
        self.output_var = tk.StringVar(value=str(Path.cwd() / "extracted_tables.xlsx"))
        ttk.Entry(out_row, textvariable=self.output_var).pack(side="left", fill="x", expand=True, padx=(0, 5))
        ttk.Button(out_row, text="Browse…", command=self._browse_output).pack(side="left")

        self.separate_sheets_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            output_frame,
            text="Create a separate Excel sheet per page / image   "
                 "(leave unchecked to combine all tables into one sheet)",
            variable=self.separate_sheets_var,
        ).pack(anchor="w", pady=(2, 0))

        # ── 3. Processing section card ──
        progress_frame = ttk.LabelFrame(container, text="3  ·  Processing Progress",
                                        style="TLabelframe", padding=8)
        progress_frame.pack(fill="x", pady=(0, 7))

        ctrl_row = ttk.Frame(progress_frame, style="TFrame")
        ctrl_row.pack(fill="x", pady=(0, 5))

        self.run_btn = ttk.Button(ctrl_row, text="▶  Start Processing",
                                  command=self._start_processing, style="Primary.TButton")
        self.run_btn.pack(side="left", padx=(0, 8))

        self.open_btn = ttk.Button(ctrl_row, text="📂  Open Output Excel",
                                   command=self._open_output, style="Accent.TButton", state="disabled")
        self.open_btn.pack(side="left", padx=(0, 12))

        self.progress = ttk.Progressbar(ctrl_row, mode="determinate", style="Horizontal.TProgressbar")
        self.progress.pack(side="left", fill="x", expand=True, padx=(0, 8))

        self.pct_var = tk.StringVar(value="0%")
        self.status_var = tk.StringVar(value="Idle")
        ttk.Label(ctrl_row, textvariable=self.pct_var, width=5, anchor="e",
                  font=UI_FONT, foreground=ACCENT_GREEN).pack(side="left", padx=(0, 5))
        ttk.Label(ctrl_row, textvariable=self.status_var, font=UI_FONT,
                  foreground=TEXT_MUTED).pack(side="left")

        stats_row = ttk.Frame(progress_frame, style="TFrame")
        stats_row.pack(fill="x", pady=(5, 0))
        self.total_var = tk.StringVar(value="Total: 0")
        self.ok_var = tk.StringVar(value="OK: 0")
        self.err_var = tk.StringVar(value="Errors: 0")
        ttk.Label(stats_row, textvariable=self.total_var, font=UI_FONT,
                  foreground=TEXT_MUTED).pack(side="left")
        ttk.Label(stats_row, text="   |   ", font=UI_FONT,
                  foreground=TEXT_MUTED).pack(side="left")
        ttk.Label(stats_row, textvariable=self.ok_var, font=UI_FONT,
                  foreground=ACCENT_GREEN).pack(side="left")
        ttk.Label(stats_row, text="   |   ", font=UI_FONT,
                  foreground=TEXT_MUTED).pack(side="left")
        ttk.Label(stats_row, textvariable=self.err_var, font=UI_FONT,
                  foreground=TEXT_MUTED).pack(side="left")

        # ── 4. Activity Log card ──
        log_frame = ttk.LabelFrame(container, text="Activity Log",
                                   style="TLabelframe", padding=8)
        log_frame.pack(fill="both", expand=True)

        self.log_box = ScrolledText(log_frame, height=9, state="disabled", wrap="word",
                                    bg=INPUT_BG, fg=TEXT_MAIN, borderwidth=0,
                                    highlightthickness=0, font=MONO_FONT, padx=8, pady=6)
        self.log_box.pack(fill="both", expand=True)
        self.log_box.tag_configure("info", foreground=TEXT_MAIN)
        self.log_box.tag_configure("success", foreground=ACCENT_GREEN)
        self.log_box.tag_configure("error", foreground="#f44336")
        self.log_box.tag_configure("warn", foreground="#f0ad4e")

        # Keyboard shortcuts
        self.root.bind("<Control-o>", lambda _e: self._add_files())

    # ── Helpers ────────────────────────────────────────────────

    def _center_window(self):
        self.root.update_idletasks()
        width = max(self.root.winfo_width(), 820)
        height = max(self.root.winfo_height(), 650)
        x = (self.root.winfo_screenwidth() - width) // 2
        y = (self.root.winfo_screenheight() - height) // 2
        self.root.geometry(f"{width}x{height}+{x}+{y}")
        set_dark_title_bar(self.root)

    def _log(self, msg: str, level: str = "info"):
        def _append():
            self.log_box.configure(state="normal")
            stamp = datetime.now().strftime("%H:%M:%S")
            self.log_box.insert("end", f"[{stamp}] {msg}\n", level)
            self.log_box.see("end")
            self.log_box.configure(state="disabled")

        self.root.after(0, _append)

    def _refresh_listbox(self):
        self.file_listbox.delete(0, "end")
        for p in self.input_paths:
            self.file_listbox.insert("end", str(p))
        if self.input_paths:
            self.empty_hint.pack_forget()
        else:
            self.empty_hint.pack(anchor="center", pady=(10, 6))

    # ── Update system (blueprint UI) ───────────────────────────

    def _kickoff_update_check(self):
        """Background update check (non-blocking). Wired to Supabase/GitHub later."""
        def worker():
            import time
            time.sleep(1.5)
            if self.update_available:
                self.root.after(0, self._show_update_banner)

        threading.Thread(target=worker, daemon=True).start()

    def _show_update_banner(self):
        self.update_msg.configure(
            text=f"ℹ New Update Available: PDF & Images to Excel v{LATEST_VERSION}"
        )
        self.update_banner.pack(fill="x", pady=(0, 7))

    def _hide_update_banner(self):
        self.update_banner.pack_forget()

    def _update_now(self):
        messagebox.showinfo("Update",
                            f"Downloading PDF & Images to Excel v{LATEST_VERSION}...\n"
                            "Update server integration can be wired here (Supabase + GitHub Releases).")

    def _check_update_about(self):
        if self.update_available:
            messagebox.showinfo("Update Available",
                                f"A new version v{LATEST_VERSION} is available.\n"
                                "Update server integration can be wired here (Supabase + GitHub Releases).")
        else:
            messagebox.showinfo("Up to Date",
                                f"You are already on the latest version v{CURRENT_VERSION}.")

    def _show_about(self):
        dlg = tk.Toplevel(self.root)
        dlg.title("About")
        dlg.configure(bg=CARD_BG)
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.resizable(False, False)

        dlg_width, dlg_height = 400, 300
        x = self.root.winfo_rootx() + (self.root.winfo_width() - dlg_width) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - dlg_height) // 2
        dlg.geometry(f"{dlg_width}x{dlg_height}+{x}+{y}")

        card = tk.Frame(dlg, bg=CARD_BG)
        card.pack(fill="both", expand=True, padx=16, pady=14)

        tk.Label(card, text="PDF & Images to Excel", font=("Segoe UI", 13, "bold"),
                 fg=TEXT_WHITE, bg=CARD_BG).pack(anchor="w")
        tk.Label(card, text=f"v{CURRENT_VERSION}", font=UI_FONT,
                 fg=ACCENT_BLUE, bg=CARD_BG).pack(anchor="w", pady=(2, 10))
        tk.Label(card, text="Extract tables from PDFs and images into formatted Excel workbooks.",
                 font=UI_FONT, fg=TEXT_MAIN, bg=CARD_BG, wraplength=360, justify="left").pack(anchor="w", pady=(0, 12))

        # Support card
        sup_card = tk.Frame(card, bg=BG_DARK, bd=1, relief="solid", highlightbackground=BORDER_COLOR, highlightthickness=1)
        sup_card.pack(fill="x", pady=(0, 12))
        sup_inner = tk.Frame(sup_card, bg=BG_DARK)
        sup_inner.pack(fill="x", padx=9, pady=9)
        tk.Label(sup_inner, text="💬 Support & Developer", font=UI_FONT,
                 fg=TEXT_MUTED, bg=BG_DARK).pack(anchor="w")
        tk.Label(sup_inner, text="WhatsApp: click to chat   |   Email: support@example.com",
                 font=UI_FONT, fg=TEXT_MAIN, bg=BG_DARK).pack(anchor="w", pady=(2, 0))
        tk.Label(sup_inner, text="Portal: https://example.com", font=UI_FONT,
                 fg=ACCENT_BLUE, bg=BG_DARK, cursor="hand2").pack(anchor="w")

        # Update button row
        btn_frame = tk.Frame(card, bg=CARD_BG)
        btn_frame.pack(fill="x", pady=(0, 10))
        ttk.Button(btn_frame, text="🔄 Check for Update", command=self._check_update_about,
                   style="Accent.TButton").pack(side="left", padx=(0, 8))
        ttk.Button(btn_frame, text="Close", command=dlg.destroy, style="TButton").pack(side="left")

    # ── Actions ────────────────────────────────────────────────

    def _add_files(self):
        files = filedialog.askopenfilenames(
            title="Select Images or PDFs",
            filetypes=[
                ("Images and PDFs", "*.pdf *.png *.jpg *.jpeg *.bmp *.tif *.tiff *.webp"),
                ("PDF Files", "*.pdf"),
                ("Image Files", "*.png *.jpg *.jpeg *.bmp *.tif *.tiff *.webp"),
                ("All Files", "*.*"),
            ],
        )
        if files:
            self._append_paths(list(files))

    def _add_folder(self):
        folder = filedialog.askdirectory(title="Select Folder Containing Images or PDFs")
        if folder:
            self._append_paths([folder])

    def _append_paths(self, raw_paths):
        found = collect_input_files(raw_paths)
        if not found:
            messagebox.showwarning("No Supported Files",
                                   "No supported PDF or image files found at the selected path(s).")
            return
        existing = set(self.input_paths)
        added = 0
        for p in found:
            if p not in existing:
                self.input_paths.append(p)
                existing.add(p)
                added += 1
        self._refresh_listbox()
        self._log(f"Added {added} file(s). Total queued: {len(self.input_paths)}")

    def _remove_selected(self):
        selected = list(self.file_listbox.curselection())
        for idx in reversed(selected):
            del self.input_paths[idx]
        self._refresh_listbox()

    def _clear_all(self):
        self.input_paths.clear()
        self._refresh_listbox()

    def _browse_output(self):
        out = filedialog.asksaveasfilename(
            title="Save Excel Output As",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
            initialfile="extracted_tables.xlsx",
        )
        if out:
            self.output_var.set(out)

    def _open_output(self):
        out_path = Path(self.output_var.get().strip())
        if out_path.exists():
            os.startfile(str(out_path))
        else:
            messagebox.showerror("File Not Found", f"Output file not found:\n{out_path}")

    def _start_processing(self):
        if self.is_running:
            return
        if not self.input_paths:
            messagebox.showwarning("No Inputs",
                                   "Please add at least one image, PDF, or folder.")
            return
        out_str = self.output_var.get().strip()
        if not out_str:
            messagebox.showwarning("No Destination",
                                   "Please specify a destination Excel (.xlsx) path.")
            return

        self.is_running = True
        self.run_btn.configure(text="⏳  Processing…", state="disabled")
        self.open_btn.configure(state="disabled")
        self.progress["value"] = 0
        self.pct_var.set("0%")
        self.status_var.set("Processing…")
        self.total_var.set(f"Total: {len(self.input_paths)}")
        self.ok_var.set("OK: 0")
        self.err_var.set("Errors: 0")

        out_path = Path(out_str)
        separate = self.separate_sheets_var.get()
        files = list(self.input_paths)

        def worker():
            old_stdout, old_stderr = sys.stdout, sys.stderr
            redirector = _StreamRedirector(self._log)
            sys.stdout = redirector
            sys.stderr = redirector
            try:
                extractor = TableExtractor(log_fn=self._log)
                extractor.process_files(
                    input_files=files,
                    output_xlsx=out_path,
                    separate_sheets=separate,
                    progress_fn=self._update_progress,
                )
                self.root.after(0, lambda: self._on_success(out_path))
            except Exception as exc:
                self._log(f"ERROR: {exc}")
                self.root.after(0, lambda: messagebox.showerror("Processing Failed", str(exc)))
            finally:
                redirector.flush()
                sys.stdout, sys.stderr = old_stdout, old_stderr
                self.root.after(0, self._on_finished)

        threading.Thread(target=worker, daemon=True).start()

    def _update_progress(self, current: int, total: int):
        pct = (current / total) * 100 if total else 0

        def _apply():
            self.progress.configure(value=pct)
            self.pct_var.set(f"{int(round(pct))}%")
            self.status_var.set(f"Processing file {current} of {total}…" if total else "Processing…")

        self.root.after(0, _apply)

    def _on_success(self, out_path: Path):
        self.open_btn.configure(state="normal")
        self.ok_var.set(f"OK: {len(self.input_paths)}")
        self.status_var.set("Completed")
        messagebox.showinfo("Done", f"Tables extracted successfully to:\n{out_path}")

    def _on_finished(self):
        self.is_running = False
        self.run_btn.configure(text="▶  Start Processing", state="normal")


def main():
    root = tk.Tk()
    PdfImagesToExcelApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
