#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Model usage inventory -> Excel (or CSV fallback)

Columns: FullName, Directory, Name, Length, LastAccessTime, LastWriteTime, CreationTime

Defaults set to D:\ComfyUI\models with a broad set of subfolders; or use --auto to include all first-level subfolders.
"""

import argparse
from pathlib import Path
from datetime import datetime
from typing import Iterable, List
import os

def iso(ts: float) -> str:
    try:
        return datetime.fromtimestamp(ts).strftime("%Y-%m-%d %H:%M:%S")
    except Exception:
        return ""

def find_files(roots: Iterable[Path], exts: List[str]) -> Iterable[Path]:
    for root in roots:
        if not root.exists():
            continue
        for p in root.rglob("*"):
            if p.is_file() and (not exts or p.suffix.lower() in exts):
                yield p

def collect_rows(paths: Iterable[Path]):
    rows = []
    for p in paths:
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
            continue
    rows.sort(key=lambda r: (r["LastAccessTime"] == "", r["LastAccessTime"]))
    return rows

def write_excel(rows, out_path: Path):
    try:
        import openpyxl
        from openpyxl.utils import get_column_letter
        from openpyxl.worksheet.table import Table, TableStyleInfo
    except ImportError:
        # CSV fallback
        import csv
        csv_path = out_path.with_suffix(".csv")
        with csv_path.open("w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(
                f,
                fieldnames=["FullName","Directory","Name","Length","LastAccessTime","LastWriteTime","CreationTime"]
            )
            writer.writeheader()
            writer.writerows(rows)
        print(f"[i] openpyxl not installed. Wrote CSV instead: {csv_path}")
        print(r"    To get Excel output next time:  pip install openpyxl")
        return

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
    print(f"[✓] Wrote Excel: {out_path}")

def main():
    base = Path(r"D:\ComfyUI\models")
    default_subdirs = [
        "animatediff_models","animatediff_motion_lora","audio_encoders","BiRefNet","checkpoints",
        "clip","clip_interrogator","clip_vision","configs","controlnet","depthanything","diffusers",
        "diffusion_models","embeddings","facedetection","facerestore_models","face_parsing","florence2",
        "gligen","grounding-dino","hypernetworks","insightface","instantid","Joy_caption","joy_caption_two",
        "liveportrait","LLM","loras","luts","model_patches","onnx","photomaker","prompt_generator","RMBG",
        "sam2","sams","SEEDVR2","style_models","text_encoders","unet","upscale_models","vae","vae_approx","yolo"
    ]
    default_roots = [base / d for d in default_subdirs]
    DEFAULT_EXTS = [".safetensors",".ckpt",".pth",".pt",".onnx",".bin",".gguf"]

    parser = argparse.ArgumentParser(description="Inventory model files and write Excel.")
    parser.add_argument("--roots", nargs="*", type=str, default=[str(p) for p in default_roots],
                        help="One or more root folders to scan.")
    parser.add_argument("--ext", nargs="*", type=str, default=DEFAULT_EXTS,
                        help="File extensions to include (with dot).")
    parser.add_argument("--out", type=str, default=str((base.parent / "model_usage.xlsx")),
                        help="Output Excel path (.xlsx). If openpyxl missing, writes .csv instead.")
    parser.add_argument("--auto", action="store_true",
                        help="Include ALL first-level subfolders of the detected models directory (derived from --out or D:\\ComfyUI\\models).")

    args = parser.parse_args()

    # --auto discovers first-level subfolders under models dir
    if args.auto:
        models_base = base
        try:
            out_parent = Path(args.out).expanduser().resolve().parent
            maybe_models = out_parent / "models"
            if maybe_models.exists():
                models_base = maybe_models
        except Exception:
            pass
        roots = [p for p in models_base.iterdir() if p.is_dir()]
    else:
        roots = [Path(r).expanduser() for r in args.roots]

    exts = [e if e.startswith(".") else "."+e for e in args.ext]
    out_path = Path(args.out).expanduser()

    paths = list(find_files(roots, exts))
    rows = collect_rows(paths)
    if not rows:
        print("[!] No files found. Check your --roots/--auto and --ext filters.")
        return

    write_excel(rows, out_path)

if __name__ == "__main__":
    main()
