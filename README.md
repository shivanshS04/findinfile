# 🔦 Spotlight — Find in Files

> A beautiful, cross-platform desktop app to **search inside documents, PDFs, and spreadsheets** — ranked by keyword coverage.

![Python](https://img.shields.io/badge/Python-3.8%2B-blue?logo=python)
![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-lightgrey)
![GUI](https://img.shields.io/badge/GUI-tkinter-orange)
![License](https://img.shields.io/badge/License-MIT-green)
[![Download](https://img.shields.io/github/v/release/YOUR_USERNAME/spotlight?label=Download%20.exe&logo=windows&color=0078d4)](https://github.com/YOUR_USERNAME/spotlight/releases/latest)

---

## ✨ What is Spotlight?

Spotlight is a **local, offline desktop utility** that lets you search for one or more keywords across entire folders of files — including:

- 📄 **Text & code files** (`.txt`, `.md`, `.py`, `.js`, `.json`, `.html`, `.css`, `.csv`, and many more)
- 📕 **PDF documents** (via `pdfplumber`, `pypdf`, or `pdfminer` — auto-detected)
- 📊 **Excel spreadsheets** (`.xlsx`, `.xls`, `.xlsm` via `openpyxl`)

Results are **ranked by keyword coverage** — files that match all your keywords rise to the top. No cloud, no telemetry, just fast local searching.

---

## 🖼️ Features

| Feature | Description |
|---|---|
| 🔎 **Multi-keyword search** | Add multiple keywords as chips; press Enter to add each one |
| 🧠 **AND / OR matching** | Choose "All keywords" (AND) or "Any keyword" (OR) mode |
| 🔡 **Case-insensitive toggle** | Optionally ignore letter casing |
| 🧩 **Regex support** | Toggle to treat keywords as regular expressions |
| 📁 **Multi-folder search** | Add multiple root folders in one search session |
| 🏆 **Relevance ranking** | Files covering more keywords are listed first |
| 🌗 **Dark / Light theme** | One-click theme switch with fully styled UI |
| 🖱️ **Open on double-click** | Double-click any result to open the file in your default app |
| 🧵 **Non-blocking search** | Search runs in a background thread; UI stays responsive |
| 🛑 **Stop mid-search** | Cancel a long-running search at any time |

---

## ⬇️ Download (Windows)

> **Just want to run the app? No Python needed.**

[![Download Spotlight.exe](https://img.shields.io/badge/Download-Spotlight.exe-0078d4?style=for-the-badge&logo=windows)](https://github.com/YOUR_USERNAME/spotlight/releases/latest)

Grab `Spotlight.exe` from the [latest release](https://github.com/YOUR_USERNAME/spotlight/releases/latest), double-click, and you're done.

---

## 🚀 Getting Started (from source)

### Prerequisites

- Python 3.8 or higher
- `tkinter` (included with most Python installations)

### Install optional dependencies

```bash
pip install pdfplumber openpyxl
```

> `pdfplumber` is needed for PDF support. `openpyxl` is needed for Excel support. Both are optional — the app works without them for text files.

### Run the app

```bash
python main.py
```

### Build a standalone executable (Windows)

The project includes a [PyInstaller](https://pyinstaller.org/) spec file:

```bash
pip install pyinstaller
pyinstaller spotlight.spec
```

The output `.exe` will be placed in the `dist/` folder.

---

## 🎮 How to Use

1. **Add keywords** — Type a keyword in the input box and press `Enter`. Repeat for multiple keywords.
2. **Choose match mode** — Select **All keywords (AND)** or **Any keyword (OR)**.
3. **Set options** — Toggle case sensitivity and regex mode as needed.
4. **Select file types** — Enable/disable Text, PDF, and Excel search.
5. **Add folders** — Click **+ Add folder** to pick one or more directories to search.
6. **Click Search** — Results appear ranked by relevance.
7. **Open a file** — Double-click any result row to open the file.

---

## 📁 Project Structure

```
spotlight/
├── main.py           # Entire application — UI, search logic, custom widgets
├── spotlight.spec    # PyInstaller build configuration
├── .gitignore
└── README.md
```

> The pre-built `.exe` is distributed via [GitHub Releases](https://github.com/YOUR_USERNAME/spotlight/releases) and is not stored in the repository.

---

## 🛠️ Tech Stack & Dependencies

| Library | Role |
|---|---|
| `tkinter` | GUI framework (built into Python) |
| `ttk` (tkinter) | Themed widgets (Treeview) |
| `threading` | Background search to keep UI responsive |
| `re` | Regular expression matching |
| `os` / `pathlib` | File system traversal |
| `pdfplumber` | Primary PDF text extraction |
| `pypdf` | Fallback PDF extraction |
| `pdfminer` | Second fallback PDF extraction |
| `openpyxl` | Excel file reading |
| `PyInstaller` | Packaging into a standalone `.exe` |

---

## 📝 Notes

- Hidden/dot files and folders are automatically skipped during traversal.
- PDF extraction uses a waterfall of three libraries for maximum compatibility.
- The app is entirely self-contained in `main.py` — no separate config files or databases.

---

## 🤝 Contributing

Pull requests are welcome! Feel free to open an issue for bugs or feature requests.

---

## 📜 License

MIT License — free to use, modify, and distribute.
