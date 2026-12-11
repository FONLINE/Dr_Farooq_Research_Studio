# Dr. Farooq Research Studio

### Digital Research Archive & Classic 3D Book Reader

> *A free, open-source academic gift from **Dr. Farooq Hussain Shah** to students, teachers, and research scholars around the world.*

[![License: MIT](https://img.shields.io/badge/License-MIT-teal.svg)](LICENSE)
[![Platforms](https://img.shields.io/badge/Platforms-Windows%20%7C%20macOS%20%7C%20Linux-blue.svg)](#simple-installation-no-coding-required)
[![Privacy](https://img.shields.io/badge/Privacy-100%25%20Offline%20%26%20Zero%20Telemetry-brightgreen.svg)](#privacy-guarantee)

**Dr. Farooq Research Studio** turns any computer or external hard drive into an instant, searchable digital library and scholarly reading desk. Index tens of thousands of PDFs, e-books, Word papers, PowerPoint lectures, notes, audio, and video — then search, cite, map concepts, and read in a calm **3D two-page flip-book reader** with full **English (LTR)** and **Urdu/Arabic (RTL)** support.

---

## Key Features

- **Aligned, Hover-Reactive Desktop GUI** — Modern `ModernActionButton` controls with fixed-width icon alignment so every label lines up cleanly regardless of emoji width, smooth hover/press transitions, directional indicators, and live contextual hover hints in the status bar.
- **Automatic Database Discovery & Multi-Profile Management** — Automatically scans Studio folders and user directories (`Desktop`, `Documents`, `Downloads`) on startup (plus deep PC search via **Find DBs on PC**) to detect existing `.json` databases and present a clear status banner with a one-click picker. **Switch / Load Database Profile (.json)...** is promoted to the #1 top slot, alongside library JSON validation, **Create New Empty Database Profile...**, **Clear Current Database**, and portable `Studio_Data` isolation.
- **High-Speed Parallel & Selective Scanning** — Tick only the file categories you want (`PDF`, `E-Books`, `Word`, `PPT`, `Excel`, `Text`, `Audio`, `Video`, `Images`, `ZIP`) or use **Select All / PDF Only** presets. Uses fast `os.scandir` traversal, instant O(1) skipping of unchanged files, and multi-threaded parallel hashing/metadata extraction with a live progress bar, `files/s` throughput readout, and **Stop Scan** safe cancellation.
- **Dashboard Analytics, Quick Search, Logical Sorting & Tags** — View live counts of PDFs, Docs/PPT, Media, and total GB, jump directly into filtered browser search via **Quick Search**, sort cleanly with leading brackets/numbers ignored, save per-book **Research Tags & Notes** in the Inspector, and reset all filters to Page 1 with **Reset Filters**.
- **Classic 3D Two-Page Flip-Book Reader (Works Even After Reboot)** — Hardcover reading desk with 2-page spread or single-page mode, automatic **RTL (Urdu/Arabic)** and **LTR (English)** layout, **50%–300% Smooth Zoom** (`+ / −`, `Ctrl + Mouse Wheel`, or `Double-Click`) with drag-to-pan, Paper / Sepia / Night themes, bookmarks, auto-resume, optional **Auto-Start Background Bridge**, and automatic **Standalone Browser PDF Fallback** when the desktop app is closed.
- **Area Crop & Permanent Urdu / Arabic / English OCR** — Opt-in download of `urd.traineddata` only when OCR is explicitly launched without a local copy, enhances scanned Nastaliq contrast, and permanently caches extracted text for single PDFs or batch libraries (any page count), plus drag-to-crop area selection in the reader.
- **Dynamic Interactive Bibliography & Publication Print** — Generate alphabetical bibliographies separated cleanly into **Urdu (الف–ی)** and **English (A–Z)** sections with instant multi-word Urdu/English search and `<mark>` highlighting, language filter (`All` / `Urdu Only` / `English Only`), dynamic sorting, empty-section auto-hiding, editable print heading, live Print & Display toggles (**Metadata**, **File Paths**, **Tags & Notes**, **Print Highlights**), publication-ready `@media print` page-break styling, clipboard copy with fallback, and filtered **Download Word (`.doc`)** export.
- **In-Browser & Desktop Conceptual Concordance & Knowledge Graph** — Launch **Concordance** directly from the web library toolbar or desktop GUI to map thinkers and concepts across PDFs, Word docs, PowerPoint slides, and text notes, and export citations to **MS Word**.
- **Smart Non-Destructive Indexing, Duplicate Quarantine & Missing-Link Cleanup** — Incremental merging skips unchanged files in seconds; quarantine verified SHA-256 duplicates safely and clean entries for files removed outside the app.
- **Bilingual User Guide Included** — Open the built-in English + Urdu [User Guide](docs/User_Guide.html) directly from the app.

## Privacy Guarantee

Your scholarship belongs strictly to you:

- **100% Local Indexing:** All scanning, thumbnail generation, OCR, and database storage happen entirely on your own device (with Urdu OCR language data fetched only on explicit user OCR action when missing locally).
- **Zero Telemetry & Zero Cloud Uploads:** No analytics, no tracking beacons, no accounts, and no internet connection required.
- **Hardened Loopback Bridge & Offline CSP:** The companion localhost bridge (`127.0.0.1:8765`) binds strictly to loopback, authenticates via the `X-Studio-Token` header only (`.studio_bridge_token`, mode `0600` on POSIX), enforces strict `Origin` checks, caps JSON `POST` body size, and restricts all file read/open/move/delete/note actions strictly to paths indexed in the active library database. Generated HTML outputs (`My_Ultimate_Library.html`, Bibliography exports, and `Conceptual_Research_Dossier.html`) enforce offline `Content-Security-Policy` headers and sanitize URLs and thumbnails.
- **Portable Mode & Standard OS User-Data Storage:** If an existing `library_database.json` is placed next to the executable, the app automatically runs in **Portable Mode** from that folder; otherwise, all data is stored in your OS user-data directory (via `platformdirs`):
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
