import os
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

from table_extractor import TableExtractor, collect_input_files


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
        self.root.title("PDF & Images to Excel (Table Preserving)")
        self.root.geometry("780x600")
        self.root.minsize(680, 520)

        self.input_paths = []
        self.is_running = False
        self._build_ui()

    def _build_ui(self):
        pad = {"padx": 10, "pady": 6}

        # --- Input Section ---
        input_frame = ttk.LabelFrame(self.root, text="1. Input Images / PDFs / Folder")
        input_frame.pack(fill="both", expand=False, **pad)

        btn_row = ttk.Frame(input_frame)
        btn_row.pack(fill="x", padx=8, pady=6)

        ttk.Button(btn_row, text="Add Images / PDFs...", command=self._add_files).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="Add Folder...", command=self._add_folder).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="Remove Selected", command=self._remove_selected).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="Clear All", command=self._clear_all).pack(side="left")

        path_row = ttk.Frame(input_frame)
        path_row.pack(fill="x", padx=8, pady=(0, 6))
        self.manual_path_var = tk.StringVar()
        ttk.Entry(path_row, textvariable=self.manual_path_var).pack(side="left", fill="x", expand=True, padx=(0, 6))
        ttk.Button(path_row, text="Add Path", command=self._add_manual_path).pack(side="left")

        list_frame = ttk.Frame(input_frame)
        list_frame.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.file_listbox = tk.Listbox(list_frame, height=6, selectmode=tk.EXTENDED)
        self.file_listbox.bind("<Delete>", lambda _e: self._remove_selected())
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.file_listbox.yview)
        self.file_listbox.configure(yscrollcommand=scrollbar.set)
        self.file_listbox.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # --- Output Section ---
        output_frame = ttk.LabelFrame(self.root, text="2. Destination Excel File")
        output_frame.pack(fill="x", **pad)

        out_row = ttk.Frame(output_frame)
        out_row.pack(fill="x", padx=8, pady=6)
        self.output_var = tk.StringVar(value=str(Path.cwd() / "extracted_tables.xlsx"))
        ttk.Entry(out_row, textvariable=self.output_var).pack(side="left", fill="x", expand=True, padx=(0, 6))
        ttk.Button(out_row, text="Browse...", command=self._browse_output).pack(side="left")

        self.separate_sheets_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            output_frame,
            text="Create a separate Excel sheet per page/image (uncheck to combine all into one sheet)",
            variable=self.separate_sheets_var,
        ).pack(anchor="w", padx=8, pady=(0, 6))

        # --- Controls & Progress ---
        ctrl_frame = ttk.Frame(self.root)
        ctrl_frame.pack(fill="x", **pad)

        self.run_btn = ttk.Button(ctrl_frame, text="Start Processing", command=self._start_processing)
        self.run_btn.pack(side="left", padx=(0, 8))

        self.open_btn = ttk.Button(ctrl_frame, text="Open Output Excel", command=self._open_output, state="disabled")
        self.open_btn.pack(side="left", padx=(0, 12))

        self.progress = ttk.Progressbar(ctrl_frame, mode="determinate")
        self.progress.pack(side="left", fill="x", expand=True, padx=(0, 8))

        self.pct_var = tk.StringVar(value="0%")
        ttk.Label(ctrl_frame, textvariable=self.pct_var, width=5, anchor="e").pack(side="left")

        # --- Log Section ---
        log_frame = ttk.LabelFrame(self.root, text="Status Log")
        log_frame.pack(fill="both", expand=True, **pad)

        self.log_box = ScrolledText(log_frame, height=12, state="disabled", wrap="word")
        self.log_box.pack(fill="both", expand=True, padx=8, pady=8)

    def _log(self, msg: str):
        def _append():
            self.log_box.configure(state="normal")
            self.log_box.insert("end", msg + "\n")
            self.log_box.see("end")
            self.log_box.configure(state="disabled")

        self.root.after(0, _append)

    def _refresh_listbox(self):
        self.file_listbox.delete(0, "end")
        for p in self.input_paths:
            self.file_listbox.insert("end", str(p))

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

    def _add_manual_path(self):
        raw = self.manual_path_var.get().strip()
        if not raw:
            return
        self._append_paths([raw])
        self.manual_path_var.set("")

    def _append_paths(self, raw_paths):
        found = collect_input_files(raw_paths)
        if not found:
            messagebox.showwarning("No Supported Files", "No supported PDF or image files found at the selected path(s).")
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
            messagebox.showwarning("No Inputs", "Please add at least one image, PDF, or folder.")
            return
        out_str = self.output_var.get().strip()
        if not out_str:
            messagebox.showwarning("No Destination", "Please specify a destination Excel (.xlsx) path.")
            return

        self.is_running = True
        self.run_btn.configure(state="disabled")
        self.open_btn.configure(state="disabled")
        self.progress["value"] = 0
        self.pct_var.set("0%")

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
        self.root.after(0, _apply)

    def _on_success(self, out_path: Path):
        self.open_btn.configure(state="normal")
        messagebox.showinfo("Done", f"Tables extracted successfully to:\n{out_path}")

    def _on_finished(self):
        self.is_running = False
        self.run_btn.configure(state="normal")


def main():
    root = tk.Tk()
    PdfImagesToExcelApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
