<p align="center">
  <img src="assets/banner.png" alt="KeepOrBin — Fast, keyboard-first file triage & cleanup" width="100%" />
</p>

<p align="center">
  <img src="https://img.shields.io/badge/python-3.8%2B-3776AB?style=flat-square&logo=python&logoColor=white" alt="Python 3.8+" />
  <img src="https://img.shields.io/badge/server-zero%20dependencies-3d7a4f?style=flat-square" alt="Zero Dependencies Server" />
  <img src="https://img.shields.io/badge/platform-Windows%20%7C%20Linux%20%7C%20macOS-555555?style=flat-square" alt="Cross-platform" />
  <img src="https://img.shields.io/badge/license-MIT-c2453d?style=flat-square" alt="MIT License" />
  <a href="https://buymeacoffee.com/mertthunder"><img src="https://img.shields.io/badge/Buy%20Me%20a%20Coffee-mrt-FFDD00?style=flat-square&logo=buy-me-a-coffee&logoColor=black" alt="Buy Me a Coffee - mrt" /></a>
</p>

<h3 align="center">Review cluttered folders one item at a time — press <kbd>Y</kbd> to send to Recycle Bin, <kbd>N</kbd> to keep.</h3>

---

## Overview

**KeepOrBin** is a lightweight, keyboard-first file triage and folder cleanup tool. Instead of opening dozens of windows to check what is inside `Downloads`, `Desktop`, or old backup directories, KeepOrBin presents each file and folder one by one with rich, built-in previews so you can make instant decisions without touching your mouse.

Every deletion is **safe by default** — files are moved to your operating system's **Recycle Bin / Trash**, never permanently erased.

<p align="center">
  <img src="assets/preview.png" alt="KeepOrBin UI Showcase" width="90%" />
</p>

---

## Key Features

- **Keyboard-First Workflow** — Rapidly triage hundreds of files using single-key shortcuts (`Y` to trash, `N` to keep, `←` to step back).
- **Universal Built-In Previews** — Inspect almost any file type right inside the stage without launching external apps:
  - **Images**: `.jpg`, `.jpeg`, `.png`, `.gif`, `.webp`, `.bmp`, `.svg`, `.ico`, `.avif`
  - **Video & Audio**: `.mp4`, `.webm`, `.mkv`, `.mov`, `.avi`, `.m4v`, `.mp3`, `.wav`, `.ogg`, `.flac`, `.m4a`, `.aac` (auto-plays and cleanly releases Windows file locks before trashing)
  - **PDF Documents**: Embedded inline viewer
  - **Office Documents (Zero-Dependency XML Parser)**: `.docx`, `.docm`, `.xlsx`, `.xlsm`, `.pptx`, `.odt`, `.ods`, `.odp` — renders headings, paragraphs, slides, and spreadsheet tables directly using Python's standard library
  - **Archives**: `.zip`, `.cbz`, `.tar`, `.gz`, `.tgz`, `.bz2`, `.xz`, plus `.rar` and `.7z` (via `tar`/`bsdtar`) — lists contents and file sizes
  - **Text, Code & Binary Files**: Syntax-friendly plain text preview for `.txt`, `.md`, `.json`, `.csv`, `.py`, `.js`, `.html`, `.css`, `.sql`, logs, etc., with an automatic **hex dump** fallback for binary files
- **Smart Folder Handling** — Folders appear as a single item. Choose per-folder or globally whether to:
  - Inspect them in an interactive **expandable tree view** with a live side-by-side preview pane (`H`), or
  - **Expand** their contents into the queue to review them one by one (`E`).
- **Safe Deletion (Recycle Bin / Trash)** — Uses native Windows `SHFileOperationW` (or `send2trash` when installed) and XDG Trash on Unix systems.
- **Dual Mode (Web or Native Desktop)** — Run `server.py` with **zero third-party dependencies** in your browser, or launch `app.py` as a standalone native desktop window via `pywebview`.
- **100% Local & Sandboxed** — No cloud, no telemetry. The local server strictly restricts file access to the single root folder you select.

---

## Keyboard Shortcuts

| Key | Action |
| :---: | :--- |
| <kbd>Y</kbd> | Send current file or folder to Recycle Bin / Trash |
| <kbd>N</kbd> | Keep current item and move to the next |
| <kbd>←</kbd> | Go back to the previous kept item |
| <kbd>H</kbd> | View current folder as an interactive tree + preview |
| <kbd>E</kbd> | Expand current folder and review its contents one by one |

---

## Quick Start

### Option 1: Zero-Dependency Web Mode (Python Standard Library Only)

No `pip install` required. Just run:

```bash
python server.py
```

This starts a local server on `http://127.0.0.1:8765` and opens it in your default browser.

### Option 2: Native Desktop App (`pywebview`)

Install the optional desktop dependencies:

```bash
pip install -r requirements.txt
```

Then launch the desktop window:

```bash
python app.py
```

### Building a Standalone Windows Executable

You can bundle KeepOrBin into a single `.exe` using PyInstaller:

```bash
pyinstaller DosyaTemizleyici.spec
```

The compiled executable will be generated in the `dist/` directory.

---

## Project Structure

```text
├── app.py                  # Native desktop wrapper (pywebview)
├── server.py               # Local HTTP server, stdlib Office/archive/hex parsers & Trash API
├── index.html              # Single-file dark-mode frontend (HTML/CSS/JS)
├── DosyaTemizleyici.spec   # PyInstaller build specification
├── requirements.txt        # Optional desktop & packaging dependencies
└── assets/
    ├── logo.png            # Application icon
    ├── icon.ico            # Windows executable icon
    ├── banner.png          # README hero banner
    └── preview.png         # UI showcase image
```

---

## Security & Privacy

- KeepOrBin binds exclusively to `127.0.0.1` (localhost).
- All file read/preview/delete endpoints validate that the requested path resides strictly inside the user-selected root directory (`ROOT["path"]`).
- Nothing is ever uploaded or sent over the network.

---

## Support

If you find KeepOrBin useful, you can support [mrt](https://buymeacoffee.com/mertthunder) with a coffee! ☕

---

## License

This project is licensed under the [MIT License](LICENSE).
