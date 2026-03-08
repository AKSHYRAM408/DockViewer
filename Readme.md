# ✦ DocViewer

A clean, ad-free Word document viewer built with Python. Open and read `.docx` files instantly — no ads, no subscriptions, no bloat.

---

## Features

- 📄 **Page View** — white pages with shadows, just like a real document editor
- 📜 **Scroll View** — continuous scrolling for quick reading
- 🔍 **Live Search** — highlights all matches as you type
- 🔤 **Font Size Control** — adjust text size (10–18pt)
- ⌨️ **Keyboard Shortcuts** — navigate pages with arrow keys
- 💨 **Lightweight** — no internet connection required

---

## Requirements

- Python 3.10 or higher
- `python-docx` library

---

## Installation

**1. Clone or download this project**

**2. Install the dependency:**
```bash
pip install python-docx
```

**3. Run the app:**
```bash
python app.py
```

---

## Build as a Desktop App (.exe)

To package DocViewer as a standalone Windows executable:

**1. Install PyInstaller:**
```bash
pip install pyinstaller
```

**2. Build the exe:**
```bash
python -m PyInstaller --onefile --windowed --name "DocViewer" app.py
```

**3. Find your app at:**
```
dist/DocViewer.exe
```

Double-click `DocViewer.exe` — no Python installation needed to run it.

**Optional — add a custom icon:**
```bash
python -m PyInstaller --onefile --windowed --name "DocViewer" --icon=icon.ico app.py
```

---

## Keyboard Shortcuts

| Shortcut | Action |
|----------|--------|
| `Ctrl + O` | Open a .docx file |
| `← / →` | Previous / Next page (Page View) |
| `Ctrl + Q` | Quit |

---

## Project Structure

```
AkshyDock/
├── app.py          # Main application
├── README.md       # This file
└── dist/
    └── DocViewer.exe   # Built executable (after PyInstaller)
```

---

## Why DocViewer?

Most free Word viewers are packed with ads or require an account. DocViewer is a simple, private, offline tool that just opens your documents — nothing else.

---

## License

MIT — free to use, modify, and distribute.  