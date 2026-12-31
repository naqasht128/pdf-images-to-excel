import hashlib
import json
import os
import queue
import subprocess
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.request
import uuid
import webbrowser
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
UI_FONT = ("Segoe UI", 9)
MONO_FONT = ("Consolas", 9)

CURRENT_VERSION = "2.0.15"
GITHUB_LATEST_API = "https://api.github.com/repos/naqasht128/pdf-images-to-excel/releases/latest"
ACTIVATE_URL = "https://pdfimagestoexcel.vercel.app/api/activate"
LICENSE_DIR = Path(os.environ.get("APPDATA", Path.home())) / "JPG-PDF-to-Excel"
LICENSE_FILE = LICENSE_DIR / "license.json"


def resource_path(relative_path: str) -> str:
    """Resolve asset path for both source runs and PyInstaller bundles."""
    base_path = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base_path, relative_path)


def get_machine_id() -> str:
    """Return a stable, hashed machine identifier."""
    raw = f"{uuid.getnode()}-{os.environ.get('COMPUTERNAME', 'pc')}"
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:24]


def verify_license_online(key: str, machine_id: str) -> tuple[bool, dict]:
    """Validate license key against Vercel/Supabase API."""
    payload = json.dumps({"key": key.strip().upper(), "machine_id": machine_id}).encode("utf-8")
    req = urllib.request.Request(
        ACTIVATE_URL,
        data=payload,
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=12) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            return bool(data.get("valid")), data
    except urllib.error.HTTPError as e:
        try:
            data = json.loads(e.read().decode("utf-8"))
            return False, data
        except Exception:
            return False, {"error": f"Server returned HTTP {e.code}"}
    except Exception as e:
        return False, {"error": f"Connection failed: {e}"}


def load_saved_license() -> dict | None:
    if not LICENSE_FILE.exists():
        return None
    try:
        return json.loads(LICENSE_FILE.read_text(encoding="utf-8"))
    except Exception:
        return None


def save_license(info: dict):
    LICENSE_DIR.mkdir(parents=True, exist_ok=True)
    LICENSE_FILE.write_text(json.dumps(info, indent=2), encoding="utf-8")


def ensure_licensed(root: tk.Tk) -> dict | None:
    """Verify saved license or prompt user for a serial key."""
    machine_id = get_machine_id()
    saved = load_saved_license()
    if saved and saved.get("key"):
        ok, resp = verify_license_online(saved["key"], machine_id)
        if ok:
            info = {
                "key": saved["key"],
                "plan": resp.get("plan", "1 Year"),
                "expires_at": resp.get("expires_at") or "Lifetime",
            }
            save_license(info)
            return info
        # Offline / server-unreachable fallback: allow until local expiry date
        err = str(resp.get("error", ""))
        if err.startswith("Connection failed:") or err.startswith("Server returned HTTP 5"):
            exp = saved.get("expires_at")
            if exp == "Lifetime":
                return saved
            if exp:
                try:
                    from datetime import datetime, timezone
                    exp_dt = datetime.fromisoformat(str(exp).replace("Z", "+00:00"))
                    if exp_dt.tzinfo is None:
                        exp_dt = exp_dt.replace(tzinfo=timezone.utc)
                    if exp_dt > datetime.now(timezone.utc):
                        return saved
                except Exception:
                    pass

    # Show activation dialog
    result: dict | None = None
    scale = max(1.0, root.winfo_fpixels("1i") / 96.0)
    dlg = tk.Toplevel(root)
    dlg.title("Activate JPG-PDF to Excel")
    dlg.configure(bg=BG_DARK)
    dlg.resizable(False, False)
    if sys.platform == "win32":
        dlg.attributes("-toolwindow", True)
    set_dark_title_bar(dlg)

    w, h = int(460 * scale), int(340 * scale)
    sw, sh = dlg.winfo_screenwidth(), dlg.winfo_screenheight()
    dlg.geometry(f"{w}x{h}+{(sw - w) // 2}+{(sh - h) // 2}")

    frame = tk.Frame(dlg, bg=BG_DARK, padx=18, pady=16)
    frame.pack(fill="both", expand=True)

    tk.Label(frame, text="License Activation Required", font=("Segoe UI", 12, "bold"),
             fg=TEXT_WHITE, bg=BG_DARK).pack(anchor="w")
    tk.Label(frame, text="Send your Machine Hardware ID to receive a serial key.", font=UI_FONT,
             fg=TEXT_MUTED, bg=BG_DARK).pack(anchor="w", pady=(2, 10))

    # Machine Hardware ID Card
    hw_card = tk.Frame(frame, bg=CARD_BG, bd=1, relief="solid", highlightbackground=BORDER_COLOR, highlightthickness=1)
    hw_card.pack(fill="x", pady=(0, 12))
    hw_inner = tk.Frame(hw_card, bg=CARD_BG)
    hw_inner.pack(fill="x", padx=10, pady=8)
    tk.Label(hw_inner, text="MACHINE HARDWARE ID", font=("Segoe UI", 8, "bold"),
             fg=TEXT_MUTED, bg=CARD_BG).pack(anchor="w")
    hw_row = tk.Frame(hw_inner, bg=CARD_BG)
    hw_row.pack(fill="x", pady=(4, 0))
    hw_var = tk.StringVar(value=machine_id)
    hw_entry = tk.Entry(hw_row, textvariable=hw_var, state="readonly", readonlybackground=INPUT_BG,
                        fg="#4ec9b0", relief="flat", font=("Consolas", 10, "bold"))
    hw_entry.pack(side="left", fill="x", expand=True, ipady=4, padx=(0, 6))
    tk.Button(
        hw_row,
        text="Copy ID",
        command=lambda: (dlg.clipboard_clear(), dlg.clipboard_append(machine_id)),
        bg=BTN_SEC_BG,
        fg=TEXT_WHITE,
        activebackground=BTN_SEC_HOVER,
        activeforeground=TEXT_WHITE,
        relief="flat",
        font=UI_FONT,
        padx=10,
        pady=3,
        cursor="hand2",
    ).pack(side="right")

    tk.Label(frame, text="Enter Serial Key:", font=UI_FONT,
             fg=TEXT_MAIN, bg=BG_DARK).pack(anchor="w", pady=(0, 4))

    key_var = tk.StringVar()
    entry = tk.Entry(frame, textvariable=key_var, bg=INPUT_BG, fg=TEXT_WHITE,
                     insertbackground=TEXT_WHITE, relief="flat", font=("Consolas", 11))
    entry.pack(fill="x", ipady=6, pady=(0, 8))
    entry.focus_set()

    # Right-click context menu (Cut / Copy / Paste / Select All)
    ctx_menu = tk.Menu(entry, tearoff=0, bg=CARD_BG, fg=TEXT_WHITE, activebackground=ACCENT_BLUE, activeforeground=TEXT_WHITE)
    ctx_menu.add_command(label="Cut", command=lambda: entry.event_generate("<<Cut>>"))
    ctx_menu.add_command(label="Copy", command=lambda: entry.event_generate("<<Copy>>"))
    ctx_menu.add_command(label="Paste", command=lambda: entry.event_generate("<<Paste>>"))
    ctx_menu.add_separator()
    ctx_menu.add_command(label="Select All", command=lambda: entry.select_range(0, tk.END))
    entry.bind("<Button-3>", lambda e: ctx_menu.tk_popup(e.x_root, e.y_root))

    err_var = tk.StringVar(value="")
    tk.Label(frame, textvariable=err_var, font=UI_FONT, fg="#f85149", bg=BG_DARK).pack(anchor="w", pady=(0, 10))

    def on_activate():
        nonlocal result
        k = key_var.get().strip().upper()
        if not k:
            err_var.set("Please enter a serial key.")
            return
        err_var.set("Verifying…")
        dlg.update_idletasks()
        ok, resp = verify_license_online(k, machine_id)
        if ok:
            result = {
                "key": k,
                "plan": resp.get("plan", "1 Year"),
                "expires_at": resp.get("expires_at") or "Lifetime",
            }
            save_license(result)
            dlg.destroy()
        else:
            err_var.set(resp.get("error", "Invalid license key."))

    btn_row = tk.Frame(frame, bg=BG_DARK)
    btn_row.pack(fill="x")
    tk.Button(btn_row, text="Activate", command=on_activate, bg=ACCENT_GREEN, fg=TEXT_WHITE,
              activebackground=ACCENT_GREEN_HOVER, activeforeground=TEXT_WHITE,
              relief="flat", font=("Segoe UI", 9, "bold"), padx=16, pady=6, cursor="hand2").pack(side="left")
    tk.Button(btn_row, text="Exit", command=dlg.destroy, bg=BTN_SEC_BG, fg=TEXT_WHITE,
              activebackground=BTN_SEC_HOVER, activeforeground=TEXT_WHITE,
              relief="flat", font=UI_FONT, padx=14, pady=6, cursor="hand2").pack(side="right")

    dlg.bind("<Return>", lambda _e: on_activate())
    dlg.wait_window()
    return result


def enable_dpi_awareness():
    """Enable crisp DPI scaling on Windows 10/11."""
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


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
    def __init__(self, root: tk.Tk, license_info: dict | None = None):
        self.root = root
        self.license_info = license_info or {}
        self.scale = max(1.0, self.root.winfo_fpixels("1i") / 96.0)
        self.root.title("JPG-PDF to Excel")
        self.root.geometry(f"{int(626 * self.scale)}x{int(560 * self.scale)}")
        self.root.minsize(int(552 * self.scale), int(480 * self.scale))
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
        self._build_ui()
        self._center_window()
        # Ensure dark title bar applies after window is fully created
        self.root.after(100, lambda: set_dark_title_bar(self.root))
        self.root.after(800, self._check_for_updates_async)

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
        self.container = container

        # Update notification banner (hidden by default)
        self.update_banner = tk.Frame(container, bg="#1f6feb", padx=10, pady=6)

        # ── Header ──
        header = tk.Frame(container, bg=BG_DARK)
        header.pack(fill="x", pady=(0, 8))

        title_row = tk.Frame(header, bg=BG_DARK)
        title_row.pack(fill="x")

        ttk.Label(title_row, text="JPG-PDF to Excel", font=("Segoe UI", 13, "bold"),
                  foreground=TEXT_WHITE, background=BG_DARK).pack(side="left")
        ttk.Label(title_row, text=f"  v{CURRENT_VERSION}", font=UI_FONT,
                  foreground=TEXT_MUTED, background=BG_DARK).pack(side="left", padx=(4, 0))
        ttk.Button(title_row, text="ⓘ About", command=self._show_about,
                   style="TButton").pack(side="right")

        ttk.Label(header, text="Extract tables from JPG, PDFs and images into formatted Excel workbooks",
                  font=UI_FONT, foreground=TEXT_MUTED, background=BG_DARK).pack(anchor="w", pady=(3, 0))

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
        self.output_var = tk.StringVar(value="")
        ttk.Entry(out_row, textvariable=self.output_var).pack(side="left", fill="x", expand=True, padx=(0, 5))
        ttk.Button(out_row, text="Browse…", command=self._browse_output).pack(side="left")

        self.single_file_var = tk.BooleanVar(value=True)
        self.separate_files_var = tk.BooleanVar(value=False)

        def _toggle_single():
            if self.single_file_var.get():
                self.separate_files_var.set(False)

        def _toggle_separate():
            if self.separate_files_var.get():
                self.single_file_var.set(False)

        cb_row = tk.Frame(output_frame, bg=CARD_BG)
        cb_row.pack(anchor="w", pady=(2, 0))
        def _make_checkbox(parent, text, var, cmd):
            wrap = tk.Frame(parent, bg=CARD_BG, cursor="hand2")
            box = tk.Canvas(
                wrap, width=16, height=16,
                bg=INPUT_BG, bd=0,
                highlightbackground=BORDER_COLOR, highlightthickness=1,
            )
            box.pack(side="left", padx=(0, 6))
            lbl = tk.Label(wrap, text=text, font=UI_FONT, fg=TEXT_MAIN, bg=CARD_BG)
            lbl.pack(side="left")

            def _refresh(*_):
                box.delete("all")
                if var.get():
                    box.configure(bg=ACCENT_GREEN, highlightbackground=ACCENT_GREEN)
                    box.create_line(
                        3, 8, 6.5, 11.5, 13, 4.5,
                        fill=TEXT_WHITE, width=2, capstyle="round", joinstyle="round",
                    )
                else:
                    box.configure(bg=INPUT_BG, highlightbackground=BORDER_COLOR)

            def _on_click(_e=None):
                var.set(not var.get())
                cmd()

            var.trace_add("write", _refresh)
            _refresh()
            for w in (wrap, box, lbl):
                w.bind("<Button-1>", _on_click)
            return wrap

        _make_checkbox(cb_row, "Single File (combine all into one sheet)",
                       self.single_file_var, _toggle_single).pack(side="left", padx=(0, 15))
        _make_checkbox(cb_row, "Separate Files (sheet per page / image)",
                       self.separate_files_var, _toggle_separate).pack(side="left")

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
        width = max(self.root.winfo_width(), int(626 * self.scale))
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

    def _show_about(self):
        dlg = tk.Toplevel(self.root)
        dlg.title("About JPG-PDF to Excel")
        dlg.configure(bg=BG_DARK)
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.resizable(False, False)
        if sys.platform == "win32":
            dlg.attributes("-toolwindow", True)
        set_dark_title_bar(dlg)

        dlg_width = int(460 * self.scale)
        dlg_height = int(380 * self.scale)
        x = self.root.winfo_rootx() + (self.root.winfo_width() - dlg_width) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - dlg_height) // 2
        dlg.geometry(f"{dlg_width}x{dlg_height}+{x}+{y}")

        card = tk.Frame(dlg, bg=BG_DARK)
        card.pack(fill="both", expand=True, padx=18, pady=16)

        tk.Label(card, text=f"JPG-PDF to Excel v{CURRENT_VERSION}", font=("Segoe UI", 14, "bold"),
                 fg=TEXT_WHITE, bg=BG_DARK).pack(anchor="center", pady=(4, 4))
        tk.Label(card, text="Extract tables from PDFs and images into formatted Excel workbooks",
                 font=UI_FONT, fg=TEXT_MUTED, bg=BG_DARK, wraplength=int(410 * self.scale), justify="center").pack(anchor="center", pady=(0, 14))

        # Status card
        status_card = tk.Frame(card, bg=CARD_BG, bd=1, relief="solid", highlightbackground=BORDER_COLOR, highlightthickness=1)
        status_card.pack(fill="x", pady=(0, 10))
        status_inner = tk.Frame(status_card, bg=CARD_BG)
        status_inner.pack(fill="x", padx=12, pady=10)
        tk.Label(status_inner, text="Status: Active Subscription", font=("Segoe UI", 10, "bold"),
                 fg="#3fb950", bg=CARD_BG).pack(anchor="w")
        tk.Label(status_inner, text=f"Key: {self.license_info.get('key', 'Active')}", font=MONO_FONT,
                 fg=TEXT_MAIN, bg=CARD_BG).pack(anchor="w", pady=(4, 0))
        tk.Label(status_inner, text=f"Plan: {self.license_info.get('plan', '1 Year')} | Expires: {str(self.license_info.get('expires_at', 'Lifetime'))[:10]}",
                 font=UI_FONT, fg=TEXT_MUTED, bg=CARD_BG).pack(anchor="w", pady=(2, 0))

        # Developer & Support card
        sup_card = tk.Frame(card, bg=CARD_BG, bd=1, relief="solid", highlightbackground=BORDER_COLOR, highlightthickness=1)
        sup_card.pack(fill="x", pady=(0, 16))
        sup_inner = tk.Frame(sup_card, bg=CARD_BG)
        sup_inner.pack(fill="x", padx=12, pady=10)
        tk.Label(sup_inner, text="Developer & Support Information", font=("Segoe UI", 10, "bold"),
                 fg=TEXT_WHITE, bg=CARD_BG).pack(anchor="w", pady=(0, 4))
        tk.Label(sup_inner, text="TN Developers Co.", font=UI_FONT,
                 fg=TEXT_MAIN, bg=CARD_BG).pack(anchor="w", pady=(0, 2))
        tk.Label(sup_inner, text="Email: tahir.naqash4@gmail.com", font=UI_FONT,
                 fg=TEXT_MUTED, bg=CARD_BG).pack(anchor="w")
        tk.Label(sup_inner, text="WhatsApp: +92 333 9962474", font=UI_FONT,
                 fg=TEXT_MUTED, bg=CARD_BG).pack(anchor="w")

        btn_frame = tk.Frame(card, bg=BG_DARK)
        btn_frame.pack(fill="x", side="bottom")
        tk.Button(
            btn_frame,
            text="🔄  Check for Updates",
            command=lambda: self._check_for_updates_async(interactive=True, parent=dlg),
            bg=ACCENT_BLUE,
            fg=TEXT_WHITE,
            activebackground="#005a9e",
            activeforeground=TEXT_WHITE,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=14,
            pady=6,
            cursor="hand2",
        ).pack(side="left")
        tk.Button(
            btn_frame,
            text="Close",
            command=dlg.destroy,
            bg=BTN_SEC_BG,
            fg=TEXT_WHITE,
            activebackground=BTN_SEC_HOVER,
            activeforeground=TEXT_WHITE,
            relief="flat",
            font=UI_FONT,
            padx=14,
            pady=6,
            cursor="hand2",
        ).pack(side="right")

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
        separate = self.separate_files_var.get()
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
            self.progress["value"] = pct
            self.pct_var.set(f"{int(round(pct))}%")
            if current == 0 and total > 0:
                self.status_var.set(f"Processing 1 of {total}…")
            elif total > 0:
                self.status_var.set(f"Processed {current} of {total}…")
            else:
                self.status_var.set("Processing…")

        self.root.after(0, _apply)

    def _on_success(self, out_path: Path):
        self.open_btn.configure(state="normal")
        self.ok_var.set(f"OK: {len(self.input_paths)}")
        self.status_var.set("Completed")

        dlg = tk.Toplevel(self.root)
        dlg.title("Done")
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.resizable(False, False)
        if sys.platform == "win32":
            dlg.attributes("-toolwindow", True)
        set_dark_title_bar(dlg)

        w, h = int(420 * self.scale), int(155 * self.scale)
        x = self.root.winfo_rootx() + (self.root.winfo_width() - w) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - h) // 2
        dlg.geometry(f"{w}x{h}+{x}+{y}")

        frame = ttk.Frame(dlg, padding=16)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text=f"Tables extracted successfully to:\n{out_path}",
                  wraplength=int(380 * self.scale), justify="left").pack(anchor="w", pady=(0, 14))

        btn_row = ttk.Frame(frame)
        btn_row.pack(fill="x", side="bottom")
        ttk.Button(btn_row, text="Open Excel",
                   command=lambda: (os.startfile(str(out_path)), dlg.destroy())).pack(side="left", padx=(0, 8))
        ttk.Button(btn_row, text="Open Folder",
                   command=lambda: (os.startfile(str(out_path.parent)), dlg.destroy())).pack(side="left")
        ttk.Button(btn_row, text="Close", command=dlg.destroy).pack(side="right")

    def _on_finished(self):
        self.is_running = False
        self.run_btn.configure(text="▶  Start Processing", state="normal")

    # ── Auto-Update ────────────────────────────────────────────

    @staticmethod
    def _parse_ver(v: str) -> tuple[int, ...]:
        return tuple(int(x) for x in v.lstrip("v").split(".") if x.isdigit())

    def _check_for_updates_async(self, interactive: bool = False, parent: tk.Toplevel | None = None):
        def worker():
            try:
                req = urllib.request.Request(
                    GITHUB_LATEST_API,
                    headers={"User-Agent": "JPG-PDF-to-Excel"},
                )
                with urllib.request.urlopen(req, timeout=8) as resp:
                    data = json.loads(resp.read().decode("utf-8"))
                tag = data.get("tag_name", "")
                if tag and self._parse_ver(tag) > self._parse_ver(CURRENT_VERSION):
                    assets = data.get("assets", [])
                    setup_url = next(
                        (a["browser_download_url"] for a in assets if a.get("name", "").endswith(".exe")),
                        "",
                    )
                    if interactive:
                        def _ask():
                            if setup_url and messagebox.askyesno(
                                "Update Available",
                                f"New version {tag} is available.\n\nDownload and install now?",
                                parent=parent,
                            ):
                                if parent:
                                    parent.destroy()
                                self._download_and_install_update(setup_url)
                        self.root.after(0, _ask)
                    else:
                        self.root.after(0, lambda: self._show_update_banner(tag, setup_url))
                elif interactive:
                    self.root.after(0, lambda: messagebox.showinfo(
                        "Up to Date",
                        f"You are already on the latest version (v{CURRENT_VERSION}).",
                        parent=parent,
                    ))
            except Exception:
                if interactive:
                    self.root.after(0, lambda: messagebox.showwarning(
                        "Update Check",
                        "Could not check for updates right now.",
                        parent=parent,
                    ))

        threading.Thread(target=worker, daemon=True).start()

    def _show_update_banner(self, tag: str, setup_url: str):
        for w in self.update_banner.winfo_children():
            w.destroy()
        tk.Label(
            self.update_banner,
            text=f"🚀  New version {tag} is available!",
            font=("Segoe UI", 9, "bold"),
            fg=TEXT_WHITE,
            bg="#1f6feb",
        ).pack(side="left")
        tk.Button(
            self.update_banner,
            text="×",
            command=self.update_banner.pack_forget,
            bg="#1f6feb",
            fg=TEXT_WHITE,
            activebackground="#1158c7",
            activeforeground=TEXT_WHITE,
            relief="flat",
            font=("Segoe UI", 10, "bold"),
            padx=6,
            cursor="hand2",
        ).pack(side="right")
        tk.Button(
            self.update_banner,
            text="Update Now",
            command=lambda: self._download_and_install_update(setup_url, tag),
            bg=ACCENT_GREEN,
            fg=TEXT_WHITE,
            activebackground=ACCENT_GREEN_HOVER,
            activeforeground=TEXT_WHITE,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=2,
            cursor="hand2",
        ).pack(side="right", padx=(0, 6))
        self.update_banner.pack(fill="x", pady=(0, 8), before=self.container.winfo_children()[1])

    def _download_and_install_update(self, url: str, tag: str = ""):
        if not url.endswith(".exe"):
            webbrowser.open(url)
            return
        UpdateDialog(self.root, url, tag)


class UpdateDialog(tk.Toplevel):
    """Modal dialog displaying download progress and applying the update."""

    def __init__(self, parent: tk.Tk, url: str, version_tag: str = ""):
        super().__init__(parent)
        self.parent = parent
        self.url = url
        self.version_tag = version_tag
        self.cancelled = False
        self.temp_file: Path | None = None

        self.withdraw()
        self.title("Updating JPG-PDF to Excel")
        self.configure(bg=BG_DARK)
        self.resizable(False, False)
        self.transient(parent)

        try:
            icon_file = resource_path("assets/app.ico")
            if os.path.exists(icon_file):
                self.iconbitmap(icon_file)
        except Exception:
            pass

        w, h = 420, 195
        px = parent.winfo_rootx() + (parent.winfo_width() // 2) - (w // 2)
        py = parent.winfo_rooty() + (parent.winfo_height() // 2) - (h // 2)
        self.geometry(f"{w}x{h}+{max(0, px)}+{max(0, py)}")

        container = tk.Frame(self, bg=BG_DARK, padx=16, pady=16)
        container.pack(fill="both", expand=True)

        title_text = f"Downloading Update ({self.version_tag})..." if self.version_tag else "Downloading Update..."
        tk.Label(
            container,
            text=title_text,
            font=("Segoe UI", 11, "bold"),
            fg=TEXT_WHITE,
            bg=BG_DARK,
        ).pack(anchor="w", pady=(0, 6))

        self.lbl_status = tk.Label(
            container,
            text="Connecting to update server...",
            font=UI_FONT,
            fg=TEXT_MAIN,
            bg=BG_DARK,
        )
        self.lbl_status.pack(anchor="w", pady=(0, 8))

        self.prog = ttk.Progressbar(container, mode="determinate")
        self.prog.pack(fill="x", pady=(0, 10))

        self.lbl_details = tk.Label(
            container,
            text="0% (0.0 MB)",
            font=UI_FONT,
            fg=TEXT_MUTED,
            bg=BG_DARK,
        )
        self.lbl_details.pack(anchor="w", pady=(0, 12))

        btn_box = tk.Frame(container, bg=BG_DARK)
        btn_box.pack(fill="x")

        self.cancel_btn = tk.Button(
            btn_box,
            text="Cancel",
            command=self.cancel,
            bg=BTN_SEC_BG,
            fg=TEXT_WHITE,
            activebackground=BTN_SEC_HOVER,
            activeforeground=TEXT_WHITE,
            relief="flat",
            font=UI_FONT,
            padx=14,
            pady=4,
            cursor="hand2",
        )
        self.cancel_btn.pack(side="right")

        self.queue: queue.Queue = queue.Queue()
        self.protocol("WM_DELETE_WINDOW", self.cancel)

        try:
            hwnd = ctypes.windll.user32.GetParent(self.winfo_id())
            ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(ctypes.c_int(1)), 4)
        except Exception:
            pass

        self.update_idletasks()
        self.deiconify()
        self.grab_set()

        self._poll_queue()
        threading.Thread(target=self._download_worker, daemon=True).start()

    def _poll_queue(self):
        try:
            while True:
                msg = self.queue.get_nowait()
                kind = msg[0]
                if kind == "progress":
                    self._update_progress(*msg[1:])
                elif kind == "progress_indeterminate":
                    self._update_progress_indeterminate(msg[1])
                elif kind == "complete":
                    self._on_download_complete()
                elif kind == "error":
                    self._on_error(msg[1])
                elif kind == "cancelled":
                    if self.winfo_exists():
                        self.destroy()
                    return
        except queue.Empty:
            pass
        if self.winfo_exists():
            self.after(50, self._poll_queue)

    def cancel(self):
        self.cancelled = True
        self.lbl_status.configure(text="Cancelling download...")
        self.cancel_btn.configure(state="disabled")

    def _download_worker(self):
        try:
            tpath = Path(tempfile.gettempdir()) / f"JPG-PDF-to-Excel-Setup_{int(time.time())}.exe"
            self.temp_file = tpath
            req = urllib.request.Request(
                self.url,
                headers={
                    "User-Agent": "JPG-PDF-to-Excel",
                    "Accept-Encoding": "identity",
                },
            )
            with urllib.request.urlopen(req, timeout=60) as resp:
                total = 0
                cl = resp.headers.get("Content-Length")
                if cl:
                    try:
                        total = int(cl)
                    except (ValueError, TypeError):
                        pass

                downloaded = 0
                if total > 0:
                    self.queue.put(("progress", 0, 0.0, total / (1024 * 1024)))
                else:
                    self.queue.put(("progress_indeterminate", 0.0))

                with open(tpath, "wb") as f:
                    while True:
                        if self.cancelled:
                            break
                        chunk = resp.read(65536)
                        if not chunk:
                            break
                        f.write(chunk)
                        downloaded += len(chunk)
                        d_mb = downloaded / (1024 * 1024)
                        if total > 0:
                            pct = min(100, max(0, int((downloaded / total) * 100)))
                            t_mb = total / (1024 * 1024)
                            self.queue.put(("progress", pct, d_mb, t_mb))
                        else:
                            self.queue.put(("progress_indeterminate", d_mb))

            if self.cancelled:
                try:
                    if tpath.exists():
                        tpath.unlink()
                except Exception:
                    pass
                self.queue.put(("cancelled",))
                return

            self.queue.put(("complete",))
        except Exception as exc:
            self.queue.put(("error", str(exc)))

    def _update_progress(self, pct: int, downloaded_mb: float, total_mb: float):
        if not self.winfo_exists():
            return
        if str(self.prog["mode"]) != "determinate":
            self.prog.configure(mode="determinate")
        self.prog.configure(maximum=100, value=pct)
        self.lbl_status.configure(text="Downloading update package...")
        self.lbl_details.configure(text=f"{pct}% ({downloaded_mb:.1f} MB / {total_mb:.1f} MB)")

    def _update_progress_indeterminate(self, downloaded_mb: float):
        if not self.winfo_exists():
            return
        if str(self.prog["mode"]) != "indeterminate":
            self.prog.configure(mode="indeterminate")
        self.prog.step(4)
        self.lbl_status.configure(text="Downloading update package...")
        self.lbl_details.configure(text=f"Downloading... ({downloaded_mb:.1f} MB)")

    def _on_download_complete(self):
        if not self.winfo_exists():
            return
        if str(self.prog["mode"]) != "determinate":
            self.prog.configure(mode="determinate")
        self.prog.configure(maximum=100, value=100)
        self.lbl_status.configure(text="Download complete! Restarting to apply update...")
        self.lbl_details.configure(text="Please wait a moment...")
        self.cancel_btn.configure(state="disabled")
        self.after(800, self._apply_update)

    def _apply_update(self):
        if self.temp_file and self.temp_file.exists():
            _install_and_restart(self.temp_file, self.parent)

    def _on_error(self, err_msg: str):
        if not self.winfo_exists():
            return
        messagebox.showerror("Update Error", f"Failed to download update:\n{err_msg}", parent=self)
        self.destroy()


def _install_and_restart(installer_path: Path, root_window: tk.Tk):
    """Strip PyInstaller/Tk env vars and launch Inno Setup detached."""
    clean_env = os.environ.copy()
    keys_to_remove = [
        k for k in clean_env
        if k.startswith("_PYI")
        or k.startswith("_MEI")
        or k.startswith("PYTHON")
        or k.startswith("TCL")
        or k.startswith("TK")
    ]
    for k in keys_to_remove:
        clean_env.pop(k, None)

    if hasattr(sys, "_MEIPASS"):
        meipass = sys._MEIPASS.lower()
        path_dirs = clean_env.get("PATH", "").split(os.pathsep)
        path_dirs = [p for p in path_dirs if p.lower().rstrip("\\/") != meipass and "_mei" not in p.lower()]
        clean_env["PATH"] = os.pathsep.join(path_dirs)

    try:
        DETACHED_FLAGS = 0x08000000 | 0x00000200
        subprocess.Popen(
            [str(installer_path), "/SILENT", "/CLOSEAPPLICATIONS", "/FORCECLOSEAPPLICATIONS", "/AUTOUPDATE=1"],
            creationflags=DETACHED_FLAGS,
            close_fds=True,
            env=clean_env,
        )
    except Exception:
        subprocess.Popen(
            [str(installer_path), "/CLOSEAPPLICATIONS", "/FORCECLOSEAPPLICATIONS", "/AUTOUPDATE=1"],
            env=clean_env,
        )
    try:
        root_window.destroy()
    except Exception:
        pass
    os._exit(0)


def main():
    enable_dpi_awareness()
    root = tk.Tk()
    root.withdraw()
    license_info = ensure_licensed(root)
    if not license_info:
        root.destroy()
        return
    root.deiconify()
    PdfImagesToExcelApp(root, license_info=license_info)
    root.mainloop()


if __name__ == "__main__":
    main()
