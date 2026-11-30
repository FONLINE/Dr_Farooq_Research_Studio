# Dr. Farooq Research Studio

### Digital Research Archive & Classic 3D Book Reader Studio

> *A free, open-source academic gift from **Dr. Farooq Hussain Shah** to students, teachers, and research scholars around the world.*

[![License: MIT](https://img.shields.io/badge/License-MIT-teal.svg)](LICENSE)
[![Platforms](https://img.shields.io/badge/Platforms-Windows%20%7C%20macOS%20%7C%20Linux-blue.svg)](#simple-installation-no-coding-required)
[![Privacy](https://img.shields.io/badge/Privacy-100%25%20Offline%20%26%20Zero%20Telemetry-brightgreen.svg)](#privacy-guarantee)

**Dr. Farooq Research Studio** turns any computer or external hard drive into an instant, searchable digital library and scholarly reading desk. Index tens of thousands of PDFs, e-books, Word papers, PowerPoint lectures, notes, audio, and video — then search, cite, map concepts, and read in a calm **3D two-page flip-book reader** with full **English (LTR)** and **Urdu/Arabic (RTL)** support.

---

## Key Features

- **Instant Local Search Across 60+ Formats** — Search titles, folders, dates, extensions, ZIP contents, and document snippets across `.pdf`, `.epub`, `.djvu`, `.docx`, `.pptx`, `.xlsx`, `.tex`, `.bib`, `.md`, `.txt`, images, audio, and video without lag.
- **Classic 3D Two-Page Flip-Book Reader** — Hardcover reading desk with 2-page spread or single-page mode, automatic **RTL (Urdu/Arabic)** and **LTR (English)** layout, Paper / Sepia / Night themes, zoom, bookmarks, auto-resume, and optional paper-turn sound.
- **Area Crop & Offline OCR (Urdu / Arabic / English)** — Drag to select any paragraph or diagram on a scanned PDF page to export as PNG or extract editable text locally using Tesseract OCR.
- **Auto-Bibliography Generator** — Generate print-ready alphabetical bibliographies separated cleanly into **Urdu (الف–ی)** and **English (A–Z)** sections.
- **Conceptual Concordance & Knowledge Graph** — Search thinkers and concepts across PDFs, Word docs, PowerPoint slides, and text files to generate an interactive co-occurrence concept web and citation dossier.
- **Smart Non-Destructive Indexing** — Incremental merging skips unchanged files in seconds; offline USB/external drives remain searchable in your catalog with an *Offline* badge until reconnected.
- **Safe Duplicate Quarantine & File Management** — Detect exact SHA-256 duplicates and move them safely to a quarantine folder; reveal files in your OS file manager, move them, or send them to a recoverable bin.
- **Bilingual User Guide Included** — Open the built-in English + Urdu [User Guide](docs/User_Guide.html) directly from the app.

---

## Privacy Guarantee

Your scholarship belongs strictly to you:

- **100% Local Indexing:** All scanning, thumbnail generation, OCR, and database storage happen entirely on your own device.
- **Zero Telemetry & Zero Cloud Uploads:** No analytics, no tracking beacons, no accounts, and no internet connection required.
- **Token-Secured Local Bridge:** The companion localhost bridge (`127.0.0.1:8765`) is protected by a per-user random secret token and origin checks.
- **Standard OS User-Data Storage:** Your database, OCR cache, quarantine folder, and generated library HTML are stored in your operating system's standard user-data directory (via `platformdirs`), never inside read-only program folders:
  - **Windows:** `%LOCALAPPDATA%\DrFarooqResearchStudio`
  - **macOS:** `~/Library/Application Support/DrFarooqResearchStudio`
  - **Linux:** `~/.local/share/DrFarooqResearchStudio`

---

## Simple Installation (No Coding Required)

Download the pre-built standalone app for your operating system from the **[GitHub Releases](../../releases)** page:

### Windows
1. Download `DrFarooq-Research-Studio-Windows-x64.exe` (and optionally its `.sha256` checksum).
2. Double-click the `.exe` to launch.
   - *Note:* Because this is an independent open-source app without a paid signing certificate, Windows SmartScreen may show *"Windows protected your PC"*. Click **More info** -> **Run anyway**.

### macOS
1. Download `DrFarooq-Research-Studio-macOS.zip` and double-click to unzip **Dr. Farooq Research Studio.app**.
2. Drag the app into your **Applications** folder.
3. On first launch, right-click the app -> **Open** -> **Open** to allow an unsigned open-source app.

### Linux
1. Download `DrFarooq-Research-Studio-Linux-x86_64.bin`.
2. Make it executable and run it:
   ```bash
   chmod +x DrFarooq-Research-Studio-Linux-x86_64.bin
   ./DrFarooq-Research-Studio-Linux-x86_64.bin
   ```

> **Verify your download:** See [SECURITY.md](SECURITY.md) for one-line SHA-256 verification commands on Windows, macOS, and Linux.

### Optional: Enable Offline Urdu / Arabic / English OCR
To extract text from scanned (image-only) PDFs, install **Tesseract OCR** with the Urdu (`urd`) and Arabic (`ara`) language packs:
- **Windows:** Download from [UB-Mannheim Tesseract](https://github.com/UB-Mannheim/tesseract/wiki) and select Urdu/Arabic language data during setup.
- **macOS:** `brew install tesseract tesseract-lang`
- **Ubuntu / Debian:** `sudo apt install tesseract-ocr tesseract-ocr-urd tesseract-ocr-ara`

---

## Build & Run from Source (Developers)

### Prerequisites
- Python **3.10 – 3.13+** with Tkinter enabled
  - On Ubuntu/Debian: `sudo apt install python3-tk`
  - On macOS (Homebrew Python): `brew install python-tk`

### 1. Clone & Install Dependencies

```bash
git clone https://github.com/FONLINE/Dr_Farooq_Research_Studio.git
cd Dr_Farooq_Research_Studio

python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate

pip install -r requirements.txt
```

### 2. Run the Application

```bash
python run.py
```

### 3. Run the Test Suite

```bash
python -m unittest discover -s tests -v
```

### 4. Project Structure

```text
Dr_Farooq_Research_Studio/
├── .github/workflows/release.yml   # Automated Windows, macOS & Linux Nuitka builds
├── assets/                         # App icons (.ico, .png) & author photo
├── docs/User_Guide.html            # Bilingual English & Urdu interactive user guide
├── src/dr_farooq_research_studio/
│   ├── paths.py                    # Cross-platform paths, platformdirs, drives & OS helpers
│   └── app.py                      # Indexer, localhost bridge, 3D Reader UI & Tkinter GUI
├── tests/                          # Cross-platform unit tests
├── run.py                          # Application entry point
├── requirements.txt
├── LICENSE
└── SECURITY.md
```

---

## Contributing & License

Contributions, translations, and bug reports from students and developers worldwide are warmly welcome!

This project is open-source software licensed under the **[MIT License](LICENSE)**.
