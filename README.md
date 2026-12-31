# Right Now DocSmith

A cross-platform document generator and organizing hub for **Windows** and **Kubuntu/Linux**, designed for seamless USB syncing with **LibreOffice on Ubuntu Touch** using **Right Now Lasso**.

## Features
- Create and organize `.odt`, `.ods`, `.odp`, `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.txt`, and `.md` files.
- Scrollable card view with auto-generated thumbnails (via LibreOffice, `pdftoppm`, and built-in PyMuPDF fallback).
- Tagging sidebar, search bar, and custom card colors saved locally in `metadata.json`.
- Real-time folder watching for two-way edits synced back from Ubuntu Touch.
- Opens files directly in your system default app (`os.startfile` on Windows, `xdg-open` on Linux).
- Custom app branding (`docsmith-icon.ico` / `docsmith-icon.svg`) with Windows taskbar ID support.

## Download & Install

### Windows
Download **`RightNowDocSmith-Setup.exe`** from the **Releases** page and run the installer.
- No Python installation required.
- Adds Start Menu and optional Desktop shortcuts with the custom icon.
- After launching, right-click the taskbar icon and choose **Pin to taskbar** if desired.

### Kubuntu / Ubuntu
Download the latest `.deb` from the **Releases** page, then run:

```bash
sudo apt install ./right-now-docsmith_1.0.0_all.deb
```

## Data & Sync Folder
Point **Right Now Lasso** to sync your documents folder with your Ubuntu Touch phone:
- **Windows:** `%LOCALAPPDATA%\RightNowDocSmith\documents`
- **Linux:** `~/.local/share/RightNowDocSmith/documents`

*(Note: LibreOffice is optional for creating and organizing files, but recommended if you want automatic thumbnails generated for Office/OpenDocument files.)*

## Building from Source (Windows)
```powershell
python -m venv .venv
.\.venv\Scripts\python -m pip install PyQt6 python-docx odfpy reportlab openpyxl python-pptx pymupdf pyinstaller
.\.venv\Scripts\pyinstaller --onefile --windowed --clean --name "RightNowDocSmith" --icon="docsmith-icon.ico" --add-data "docsmith-icon.ico;." --add-data "docsmith-icon.svg;." docsmith.py
```
To compile the Windows installer, open `docsmith.iss` in **Inno Setup Compiler** and press `F9`.

## Acknowledgments
Built and ported to Windows with coding assistance from **Google Gemini**.
