#!/usr/bin/env python
# -*- coding: utf-8 -*-

import os
import threading
import queue
from pathlib import Path
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# Excel writer (xlsx with CSV fallback)
def write_excel(rows, out_path: Path):
    try:
        import openpyxl
        from openpyxl.utils import get_column_letter
        from openpyxl.worksheet.table import Table, TableStyleInfo
    except ImportError:
        import csv
        csv_path = out_path.with_suffix(".csv")
        with csv_path.open("w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(
                f,
                fieldnames=["FullName","Directory","Name","Length","LastAccessTime","LastWriteTime","CreationTime"]
            )
            writer.writeheader()
            writer.writerows(rows)
        return str(csv_path)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Model Usage"

    headers = ["FullName","Directory","Name","Length","LastAccessTime","LastWriteTime","CreationTime"]
    ws.append(headers)
    for r in rows:
        ws.append([r.get(h, "") for h in headers])

    last_row = ws.max_row
    last_col = ws.max_column
    ref = f"A1:{get_column_letter(last_col)}{last_row}"
    table = Table(displayName="ModelUsage", ref=ref)
    style = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False,
                           showLastColumn=False, showRowStripes=True, showColumnStripes=False)
    table.tableStyleInfo = style
    ws.add_table(table)

    ws.freeze_panes = "A2"

    widths = {i: 0 for i in range(1, last_col+1)}
    for row in ws.iter_rows(min_row=1, max_row=last_row, max_col=last_col):
        for cell in row:
            text = str(cell.value) if cell.value is not None else ""
            widths[cell.column] = max(widths[cell.column], min(len(text)+2, 80))
    for col_idx, width in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    for cell in ws["D"][1:]:
        cell.number_format = "#,##0"
    for col in ("E","F","G"):
        for cell in ws[col][1:]:
            cell.number_format = "yyyy-mm-dd hh:mm:ss"

    wb.save(out_path)
    return str(out_path)

def iso(ts: float) -> str:
    try:
        return datetime.fromtimestamp(ts).strftime("%Y-%m-%d %H:%M:%S")
    except Exception:
        return ""

DEFAULT_EXTS = [".safetensors",".ckpt",".pth",".pt",".onnx",".bin",".gguf"]

def iter_model_files(root: Path, exts, stop_event: threading.Event):
    total = 0
    for dirpath, dirnames, filenames in os.walk(root):
        if stop_event.is_set():
            return 0, []
        for fn in filenames:
            if not exts or Path(fn).suffix.lower() in exts:
                total += 1

    def generator():
        for dirpath, dirnames, filenames in os.walk(root):
            if stop_event.is_set():
                return
            for fn in filenames:
                if stop_event.is_set():
                    return
                p = Path(dirpath) / fn
                if not exts or p.suffix.lower() in exts:
                    yield p
    return total, generator()

def collect_rows(paths_iter, progress_queue: queue.Queue, stop_event: threading.Event):
    rows = []
    processed = 0
    for p in paths_iter:
        if stop_event.is_set():
            return [], processed
        try:
            st = p.stat()
            rows.append({
                "FullName": str(p.resolve()),
                "Directory": str(p.parent.resolve()),
                "Name": p.name,
                "Length": st.st_size,
                "LastAccessTime": iso(getattr(st, "st_atime", None)),
                "LastWriteTime": iso(getattr(st, "st_mtime", None)),
                "CreationTime": iso(getattr(st, "st_ctime", None)),
            })
        except (OSError, PermissionError):
            pass
        processed += 1
        if processed % 10 == 0:
            progress_queue.put(processed)
    rows.sort(key=lambda r: (r["LastAccessTime"] == "", r["LastAccessTime"]))
    return rows, processed

class ModelUsageApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("ComfyUI Model Usage Scanner")
        self.geometry("700x260")
        self.resizable(False, False)

        self.model_dir = tk.StringVar(value="")
        self.out_dir = tk.StringVar(value="")
        self.status_text = tk.StringVar(value="Ready.")
        self.progress_var = tk.IntVar(value=0)
        self.progress_max = 100

        self.stop_event = threading.Event()
        self.progress_queue = queue.Queue()
        self.scan_thread = None

        self._build_ui()

    def _build_ui(self):
        frm1 = ttk.LabelFrame(self, text="1) Select ComfyUI models directory")
        frm1.place(x=10, y=10, width=680, height=70)
        ttk.Entry(frm1, textvariable=self.model_dir, width=70).place(x=10, y=10)
        ttk.Button(frm1, text="Browse...", command=self.browse_model_dir).place(x=590, y=8, width=70)

        frm2 = ttk.LabelFrame(self, text="2) Select output folder for Excel")
        frm2.place(x=10, y=85, width=680, height=70)
        ttk.Entry(frm2, textvariable=self.out_dir, width=70).place(x=10, y=10)
        ttk.Button(frm2, text="Browse...", command=self.browse_out_dir).place(x=590, y=8, width=70)

        ttk.Label(self, textvariable=self.status_text).place(x=12, y=160)
        self.prog = ttk.Progressbar(self, orient="horizontal",
                                    length=560, mode="determinate",
                                    maximum=self.progress_max,
                                    variable=self.progress_var)
        self.prog.place(x=12, y=185)

        ttk.Button(self, text="Scan", command=self.on_scan).place(x=590, y=180, width=90)
        ttk.Button(self, text="Cancel", command=self.on_cancel).place(x=590, y=210, width=90)

    def browse_model_dir(self):
        path = filedialog.askdirectory(title="Select ComfyUI models directory")
        if path:
            self.model_dir.set(path)

    def browse_out_dir(self):
        path = filedialog.askdirectory(title="Select output folder")
        if path:
            self.out_dir.set(path)

    def on_scan(self):
        if self.scan_thread and self.scan_thread.is_alive():
            return
        model_path = self.model_dir.get().strip()
        out_path = self.out_dir.get().strip()

        if not model_path:
            messagebox.showerror("Error", "Please select the ComfyUI models directory.")
            return
        if not out_path:
            messagebox.showerror("Error", "Please select the output folder.")
            return
        if not Path(model_path).exists():
            messagebox.showerror("Error", "Models directory does not exist.")
            return
        if not Path(out_path).exists():
            messagebox.showerror("Error", "Output folder does not exist.")
            return

        self.stop_event.clear()
        self.progress_var.set(0)
        self.status_text.set("Counting files...")
        self.prog.configure(mode="determinate")
        self.update_idletasks()

        self.scan_thread = threading.Thread(
            target=self._scan_worker,
            args=(Path(model_path), Path(out_path)),
            daemon=True
        )
        self.scan_thread.start()
        self.after(100, self._poll_progress)

    def _poll_progress(self):
        try:
            while True:
                processed = self.progress_queue.get_nowait()
                self.progress_var.set(min(processed, self.progress_max))
        except queue.Empty:
            pass

        if self.scan_thread and self.scan_thread.is_alive():
            self.after(100, self._poll_progress)

    def _scan_worker(self, root: Path, out_dir: Path):
        try:
            total, paths_iter = iter_model_files(root, DEFAULT_EXTS, self.stop_event)
            if self.stop_event.is_set():
                return
            if total == 0:
                self._set_status("No matching files found.")
                return

            self.progress_max = total
            self.prog.configure(maximum=total)
            self._set_status(f"Scanning {total} files...")

            rows, processed = collect_rows(paths_iter, self.progress_queue, self.stop_event)
            if self.stop_event.is_set():
                return
            self.progress_var.set(processed)

            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            outfile = out_dir / f"model_usage_{ts}.xlsx"
            saved_path = write_excel(rows, outfile)

            self._set_status(f"Saved: {saved_path}")
            messagebox.showinfo("Done", f"Report saved:\\n{saved_path}")
        except Exception as e:
            self._set_status(f"Error: {e}")
            messagebox.showerror("Error", str(e))

    def _set_status(self, text):
        def _u():
            self.status_text.set(text)
        self.after(0, _u)

    def on_cancel(self):
        self.stop_event.set()
        self.destroy()

def main():
    app = ModelUsageApp()
    app.mainloop()

if __name__ == "__main__":
    main()
