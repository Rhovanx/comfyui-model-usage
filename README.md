# ComfyUI Model Usage Scanner

A lightweight Windows tool to scan your **ComfyUI models directory** and export a sortable, filterable report of model file metadata (FullName, Directory, Name, Length, LastAccessTime, LastWriteTime, CreationTime). Useful for cleaning up or archiving rarely used models.

---

## 🚀 Features

- GUI mode (Tkinter) — pick model folder + output folder via dialogs, click **Scan**, see progress bar  
- CLI mode — run from command line script for automation  
- Exports `.xlsx` by default (Excel) with `.csv` fallback  
- Scans common model file extensions (`.safetensors`, `.ckpt`, `.pth`, `.pt`, `.onnx`, `.bin`, `.gguf`)  
- Sorts results by oldest **LastAccessTime** to surface cold models first  

---

## 🛠️ Requirements

- Windows 10 / 11  
- Python 3.9+  
- `openpyxl` (for Excel export). If missing, output will be `.csv` instead  

---

## 🧰 Installation

```powershell
# Clone this repo
git clone https://github.com/Rhovanx/comfyui-model-usage.git
cd comfyui-model-usage

# (Optional) Use a virtual environment
python -m venv .venv
.\.venv\Scripts\activate

# Install dependencies
pip install -r requirements.txt
```

---

## 🎯 Usage

### GUI

```powershell
python src/ModelUsageGUI.py
```
1. Click **Browse** to select your ComfyUI `models` folder.  
2. Click **Browse** to select where to save the report.  
3. Click **Scan**. A progress bar will show scanning progress.  
4. After it finishes, a file named like `model_usage_YYYYMMDD_HHMMSS.xlsx` is saved.  

Click **Cancel** anytime to abort and exit.

### CLI (script)

```powershell
python src/model_usage_to_excel.py ^
  --roots "D:\ComfyUI\models\checkpoints" "D:\ComfyUI\models\loras" ^
  --out "D:\ComfyUI\model_usage.xlsx"
```

Or to automatically include **all** first-level subfolders:

```powershell
python src/model_usage_to_excel.py --auto --out "D:\ComfyUI\model_usage.xlsx"
```

---

## 📊 Interpreting the timestamps

- **CreationTime** — when this file copy was created (copying can reset it)  
- **LastWriteTime** — when file was last modified (e.g. overwritten)  
- **LastAccessTime** — when file was last read or opened (i.e., model loaded)  

When cleaning up, **LastAccessTime** is usually the most relevant.

---

## ⚙️ Notes & Tips

### Ensure LastAccessTime updates on Windows

Windows may disable or batch updates to LastAccessTime for performance.  
Check:

```powershell
fsutil behavior query DisableLastAccess
```

You want it to be `0` or `3` (system‑managed). If it's `1`, enable via:

```powershell
fsutil behavior set DisableLastAccess 3
```

Then reboot.

---

## 🧾 License

Published under MIT License — see [LICENSE](LICENSE).

---

## 🏷️ Version / Changelog

See [CHANGELOG.md](CHANGELOG.md).

---

## 🧩 Optional: Build an EXE

If you want a standalone executable:

```powershell
pip install pyinstaller
pyinstaller --noconfirm --onefile --windowed ^
  --name "ComfyUI-Model-Usage-Scanner" src/ModelUsageGUI.py
```

Then attach the `.exe` from `dist/` in your GitHub release.

---

## 🤝 Contributing

Pull requests, issues, and enhancements are welcome. Please include:

- Windows & Python version  
- Steps to reproduce  
- Any logs or screenshots
