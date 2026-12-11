import base64
from collections import OrderedDict
import concurrent.futures
import datetime
import faulthandler
import functools
import hashlib
import hmac
import html
import http.server
import io
import json
import os
from pathlib import Path
import queue
import re
import secrets
import shutil
import subprocess
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, simpledialog, ttk
import urllib.parse
import urllib.request
import webbrowser
import zipfile
import pymupdf  # PyMuPDF

from . import __version__
from .paths import (
    find_tesseract_binary,
    get_all_drives,
    get_bundle_root,
    get_data_dir,
    get_drive_label,
    get_resource_path,
    get_ui_fonts,
    is_path_online,
    open_with_default_app,
    path_to_file_uri,
    reveal_in_file_manager,
)

try:
    import docx
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

try:
    import pptx
    HAS_PPTX = True
except ImportError:
    HAS_PPTX = False

try:
    from PIL import Image, ImageTk
    HAS_PIL = True
except ImportError:
    HAS_PIL = False

try:
    import pytesseract
    HAS_OCR_LIBS = HAS_PIL
except ImportError:
    HAS_OCR_LIBS = False

pymupdf.TOOLS.mupdf_display_errors(False)

def resolve_active_data_dir() -> Path:
    if getattr(sys, "frozen", False):
        exe_dir = Path(sys.executable).resolve().parent
        if (exe_dir / "library_database.json").is_file():
            return exe_dir
        if (exe_dir / "Studio_Data").is_dir():
            return exe_dir / "Studio_Data"
    else:
        repo_root = Path(__file__).resolve().parents[2]
        local_studio = repo_root / "Studio_Data"
        if local_studio.is_dir() or repo_root.name.upper().endswith(("_DEV", "_TEST", "_BACKUP")):
            local_studio.mkdir(parents=True, exist_ok=True)
            return local_studio
    return get_data_dir()


DATA_DIR = resolve_active_data_dir()


def get_author_photo_path():
    img_path = get_resource_path("assets", "author_photo.jpg")
    if img_path.is_file():
        return str(img_path)
    return ""


def get_embedded_author_photo():
    img_path = get_author_photo_path()
    if img_path:
        try:
            with open(img_path, "rb") as img_f:
                b64 = base64.b64encode(img_f.read()).decode("utf-8")
                return f"data:image/jpeg;base64,{b64}"
        except Exception:
            pass
    return ""


ACTIVE_DB_CFG = DATA_DIR / ".active_database_path"


def resolve_initial_db_file() -> Path:
    try:
        if ACTIVE_DB_CFG.is_file():
            saved = Path(ACTIVE_DB_CFG.read_text(encoding="utf-8").strip())
            if saved.suffix.lower() == ".json" and (saved.is_file() or saved.parent.is_dir()):
                return saved
    except Exception:
        pass
    return DATA_DIR / "library_database.json"


DB_FILE = resolve_initial_db_file()
OCR_CACHE_FILE = DATA_DIR / "ocr_text_cache.json"
HTML_OUTPUT = DB_FILE.resolve().parent / "My_Ultimate_Library.html" if DB_FILE.parent.is_dir() else (DATA_DIR / "My_Ultimate_Library.html")
DOSSIER_OUTPUT = DATA_DIR / "Conceptual_Research_Dossier.html"
QUARANTINE_FOLDER = DATA_DIR / "Duplicate_Books_Quarantine"
TRASH_FOLDER = DATA_DIR / "Deleted_Files_Bin"


def get_active_output_dir() -> Path:
    try:
        p = Path(DB_FILE).resolve().parent
        if p.is_dir():
            return p
    except Exception:
        pass
    return DATA_DIR


def get_html_output_path() -> Path:
    return get_active_output_dir() / "My_Ultimate_Library.html"


STUDIO_HTML_VERSION = "2.5.0"


def get_studio_html_marker() -> str:
    return f'<meta name="studio-html-version" content="{STUDIO_HTML_VERSION}">'


def is_html_interface_stale(html_path=None, db_path=None) -> bool:
    """Return True when an active database exists and its HTML interface is missing or out of sync."""
    hp = Path(html_path) if html_path is not None else Path(HTML_OUTPUT)
    dp = Path(db_path) if db_path is not None else Path(DB_FILE)
    if not dp.is_file():
        return False
    if not hp.is_file() or not (hp.parent / "library_data_1.js").is_file():
        return True
    try:
        if dp.stat().st_mtime > hp.stat().st_mtime:
            return True
        with hp.open("r", encoding="utf-8", errors="ignore") as f:
            head_txt = f.read(4096)
        if get_studio_html_marker() not in head_txt:
            return True
        sig_match = re.search(r'<meta name="studio-db-sig" content="([^"]*)">', head_txt)
        if dp == Path(DB_FILE):
            expected_sig = f"{dp.name}::{DB_INDEX.get_stats()['total']}"
            if not sig_match or html.unescape(sig_match.group(1)) != expected_sig:
                return True
    except OSError:
        return True
    return False


def set_active_db_file(new_path: Path):
    global DB_FILE, HTML_OUTPUT
    DB_FILE = Path(new_path).resolve()
    HTML_OUTPUT = get_html_output_path()
    try:
        DB_INDEX.invalidate()
    except NameError:
        pass
    try:
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        ACTIVE_DB_CFG.write_text(str(DB_FILE), encoding="utf-8")
    except Exception:
        pass


_DB_ENTRY_KEYS = ("title", "path", "folder", "thumb", "type")
_DB_SNIFF_KEYS = ('"title"', '"path"', '"folder"', '"thumb"', '"type"', '"size_mb"')


def validate_database_dict(data) -> tuple[bool, int]:
    """Verify that loaded JSON data resembles a Research Studio library database dict."""
    if not isinstance(data, dict) or not data:
        return False, 0
    valid_count = 0
    for val in data.values():
        if isinstance(val, dict) and any(k in val for k in _DB_ENTRY_KEYS):
            valid_count += 1
    return (valid_count > 0), valid_count


def inspect_database_file(filepath: Path) -> dict | None:
    """Fast-sniff a candidate .json file without loading huge multi-hundred-MB DBs into RAM."""
    try:
        p = Path(filepath)
        if not p.is_file() or p.suffix.lower() != ".json":
            return None
        name_low = p.name.lower()
        if name_low.startswith(".") or name_low == "ocr_text_cache.json":
            return None
        st = p.stat()
        if st.st_size < 16:
            return None
        with p.open("r", encoding="utf-8", errors="ignore") as f:
            head = f.read(8192).lstrip("\ufeff \t\r\n")
        if not head.startswith("{"):
            return None
        if sum(1 for key in _DB_SNIFF_KEYS if key in head) < 2:
            return None

        resolved = p.resolve()
        entry_count = None
        if st.st_size <= 4 * 1024 * 1024:
            try:
                with resolved.open("r", encoding="utf-8") as f:
                    parsed = json.load(f)
                is_valid, cnt = validate_database_dict(parsed)
                if not is_valid:
                    return None
                entry_count = cnt
            except Exception:
                return None

        try:
            active_resolved = Path(DB_FILE).resolve()
            is_active = os.path.normcase(str(resolved)) == os.path.normcase(str(active_resolved))
        except Exception:
            is_active = False

        return {
            "path": resolved,
            "name": resolved.name,
            "size_mb": round(st.st_size / (1024 * 1024), 2),
            "mtime": st.st_mtime,
            "entry_count": entry_count,
            "is_active": is_active,
        }
    except Exception:
        return None


def _scan_json_candidates_shallow(
    base_dir: Path,
    max_depth: int,
    skip_lower: set[str],
    out_paths: list[Path],
    max_dirs: int = 500,
    deadline: float | None = None,
) -> None:
    """Walk base_dir up to max_depth/max_dirs looking for likely Research Studio .json database files."""
    if not base_dir.is_dir():
        return
    stack: list[tuple[Path, int]] = [(base_dir, 0)]
    visited_dirs = 0
    while stack:
        if visited_dirs >= max_dirs or (deadline is not None and time.monotonic() >= deadline):
            break
        cur_dir, depth = stack.pop()
        visited_dirs += 1
        in_studio_dir = cur_dir.name.lower() in {"studio_data", "drfarooqresearchstudio"}
        try:
            with os.scandir(cur_dir) as it:
                for entry in it:
                    try:
                        if entry.is_symlink():
                            continue
                        if entry.is_dir(follow_symlinks=False):
                            if depth < max_depth and entry.name.lower() not in skip_lower:
                                stack.append((Path(entry.path), depth + 1))
                        elif entry.is_file(follow_symlinks=False):
                            low = entry.name.lower()
                            if low.endswith(".json") and not low.startswith(".") and low != "ocr_text_cache.json":
                                if in_studio_dir or "library" in low or "database" in low:
                                    out_paths.append(Path(entry.path))
                    except OSError:
                        continue
        except OSError:
            continue


def discover_existing_databases(extra_roots=None, deep: bool = False) -> list[dict]:
    """Locate existing Research Studio .json databases across Studio folders and user directories."""
    candidates: list[Path] = []

    try:
        active_p = Path(DB_FILE)
        if active_p.is_file() and active_p.stat().st_size > 2:
            candidates.append(active_p)
    except Exception:
        pass

    quick_dirs: list[Path] = [Path(DATA_DIR)]
    try:
        quick_dirs.append(get_data_dir())
    except Exception:
        pass
    try:
        bundle_root = get_bundle_root()
        quick_dirs.append(bundle_root)
        quick_dirs.append(bundle_root / "Studio_Data")
    except Exception:
        pass
    if extra_roots:
        for r in extra_roots:
            rp = Path(r)
            if rp.is_file():
                candidates.append(rp)
            elif rp.is_dir():
                quick_dirs.append(rp)

    for qdir in quick_dirs:
        try:
            if qdir.is_dir():
                for item in qdir.glob("*.json"):
                    candidates.append(item)
        except OSError:
            continue

    home = Path.home()
    quick_deadline = None if deep else (time.monotonic() + 1.2)
    for sub in ("Desktop", "Documents", "Downloads"):
        _scan_json_candidates_shallow(
            home / sub,
            max_depth=2,
            skip_lower=SKIP_DIRS_LOWER,
            out_paths=candidates,
            max_dirs=120 if not deep else 600,
            deadline=quick_deadline,
        )

    if deep:
        for drv in get_all_drives():
            _scan_json_candidates_shallow(
                Path(drv), max_depth=3, skip_lower=SKIP_DIRS_LOWER, out_paths=candidates, max_dirs=800
            )

    seen: set[str] = set()
    results: list[dict] = []
    for cand in candidates:
        try:
            canon = os.path.normcase(os.path.realpath(str(cand)))
        except Exception:
            continue
        if canon in seen:
            continue
        seen.add(canon)
        info = inspect_database_file(cand)
        if info is not None:
            results.append(info)

    results.sort(key=lambda item: (not item["is_active"], -(item["mtime"] or 0.0)))
    return results


MAX_RENDER_MB = 150
CHUNK_SIZE = 8000
LOCAL_PORT = 8765
MAX_BRIDGE_BODY_BYTES = 262144
BRIDGE_TOKEN_FILE = DATA_DIR / ".studio_bridge_token"
DB_LOCK = threading.Lock()
HTML_BUILD_LOCK = threading.Lock()
OCR_LOCK = threading.Lock()
MAIN_TK_ROOT = None


def get_or_create_bridge_token():
    try:
        if BRIDGE_TOKEN_FILE.is_file():
            tok = BRIDGE_TOKEN_FILE.read_text(encoding="utf-8").strip()
            if len(tok) >= 32:
                return tok
    except Exception:
        pass
    tok = secrets.token_hex(32)
    try:
        BRIDGE_TOKEN_FILE.parent.mkdir(parents=True, exist_ok=True)
        BRIDGE_TOKEN_FILE.write_text(tok, encoding="utf-8")
        if os.name != "nt":
            os.chmod(BRIDGE_TOKEN_FILE, 0o600)
    except Exception:
        pass
    return tok


BRIDGE_TOKEN = get_or_create_bridge_token()


MUPDF_LOCK = threading.Lock()


class DatabaseIndexCache:
    """Thread-safe O(1) in-memory key & stats index for the active library database.

    Prevents repeated multi-hundred-MB JSON parsing on bridge requests and GUI refreshes
    while immediately discarding heavy thumbnail/snippet payloads from RAM.
    """

    def __init__(self):
        self._lock = threading.Lock()
        self._sig = None
        self._exact_keys = set()
        self._norm_map = {}
        self._stats = {"total": 0, "pdfs": 0, "docs": 0, "media": 0, "total_gb": 0.0}

    @staticmethod
    def _file_sig(target: Path):
        try:
            resolved = target.resolve()
            st = resolved.stat()
            return (os.path.normcase(str(resolved)), st.st_mtime_ns, st.st_size)
        except OSError:
            return None

    @staticmethod
    def _build_index(db: dict):
        exact = set()
        norm_map = {}
        pdfs = 0
        docs = 0
        media = 0
        total_mb = 0.0
        if isinstance(db, dict):
            for key, val in db.items():
                exact.add(key)
                norm_map[os.path.normcase(os.path.normpath(str(key)))] = key
                if isinstance(val, dict):
                    ftype = val.get("type")
                    if ftype == "pdf":
                        pdfs += 1
                    elif ftype in {"word", "presentation", "spreadsheet", "text", "ebook"}:
                        docs += 1
                    elif ftype in {"audio", "video", "image"}:
                        media += 1
                    try:
                        total_mb += float(val.get("size_mb") or 0)
                    except (TypeError, ValueError):
                        pass
        stats = {
            "total": len(exact),
            "pdfs": pdfs,
            "docs": docs,
            "media": media,
            "total_gb": round(total_mb / 1024.0, 2),
        }
        return exact, norm_map, stats

    def invalidate(self):
        with self._lock:
            self._sig = None
            self._exact_keys = set()
            self._norm_map = {}
            self._stats = {"total": 0, "pdfs": 0, "docs": 0, "media": 0, "total_gb": 0.0}

    def update_from_dict(self, db: dict, filepath=None):
        target = Path(filepath) if filepath is not None else Path(DB_FILE)
        sig = self._file_sig(target)
        exact, norm_map, stats = self._build_index(db)
        with self._lock:
            self._sig = sig
            self._exact_keys = exact
            self._norm_map = norm_map
            self._stats = stats

    def _ensure_fresh(self, filepath=None):
        target = Path(filepath) if filepath is not None else Path(DB_FILE)
        sig = self._file_sig(target)
        with self._lock:
            if sig is not None and self._sig == sig:
                return
        with DB_LOCK:
            sig2 = self._file_sig(target)
            with self._lock:
                if sig2 is not None and self._sig == sig2:
                    return
            if sig2 is not None and target.is_file():
                try:
                    with target.open("r", encoding="utf-8") as f:
                        data = json.load(f)
                except Exception:
                    data = {}
            else:
                data = {}
            exact, norm_map, stats = self._build_index(data)
            if isinstance(data, dict):
                data.clear()
            with self._lock:
                self._sig = sig2
                self._exact_keys = exact
                self._norm_map = norm_map
                self._stats = stats

    def find_key(self, target_path: str, filepath=None) -> str | None:
        if not target_path:
            return None
        self._ensure_fresh(filepath)
        norm_q = os.path.normcase(os.path.normpath(str(target_path)))
        with self._lock:
            if target_path in self._exact_keys:
                return target_path
            hit = self._norm_map.get(norm_q)
            if hit is not None:
                return hit
            try:
                real_q = os.path.normcase(os.path.realpath(str(target_path)))
                if real_q != norm_q:
                    return self._norm_map.get(real_q)
            except Exception:
                pass
            return None

    def get_stats(self, filepath=None) -> dict:
        self._ensure_fresh(filepath)
        with self._lock:
            return dict(self._stats)

    def get_cached_stats_nowait(self, filepath=None) -> dict | None:
        target = Path(filepath) if filepath is not None else Path(DB_FILE)
        sig = self._file_sig(target)
        with self._lock:
            if sig is not None and self._sig == sig:
                return dict(self._stats)
            if sig is None and not target.exists():
                return {"total": 0, "pdfs": 0, "docs": 0, "media": 0, "total_gb": 0.0}
            return None


DB_INDEX = DatabaseIndexCache()


class PDFPageCache:
    """Thread-safe LRU cache for open PyMuPDF documents and rendered JPEG pages."""

    def __init__(self, max_docs=6, max_pages=64):
        self.max_docs = max_docs
        self.max_pages = max_pages
        self._docs = OrderedDict()   # path -> (mtime, doc)
        self._pages = OrderedDict()  # (path, mtime, p_idx, scale, max_dim) -> (total_pages, b64)

    def _get_doc(self, path, mtime):
        entry = self._docs.get(path)
        if entry is not None:
            cached_mtime, doc = entry
            if cached_mtime == mtime and not doc.is_closed:
                self._docs.move_to_end(path)
                return doc
            try:
                doc.close()
            except Exception:
                pass
            self._docs.pop(path, None)

        doc = pymupdf.open(path)
        self._docs[path] = (mtime, doc)
        self._docs.move_to_end(path)
        while len(self._docs) > self.max_docs:
            _, (_, old_doc) = self._docs.popitem(last=False)
            try:
                old_doc.close()
            except Exception:
                pass
        return doc

    def render_page(self, path, page_num, scale=1.6, jpg_quality=80, max_dim=1800):
        try:
            mtime = os.path.getmtime(path)
        except OSError:
            mtime = 0.0

        with MUPDF_LOCK:
            doc = self._get_doc(path, mtime)
            total_pages = len(doc)
            if total_pages == 0:
                raise ValueError("PDF has 0 pages.")
            p_idx = max(0, min(total_pages - 1, page_num - 1))
            cache_key = (path, mtime, p_idx, scale, max_dim)
            if cache_key in self._pages:
                self._pages.move_to_end(cache_key)
                t_pages, img_b64 = self._pages[cache_key]
                return p_idx + 1, t_pages, img_b64

            page = doc[p_idx]
            rect = page.rect
            longest = max(float(rect.width), float(rect.height), 1.0)
            eff_scale = max(0.2, min(float(scale), float(max_dim) / longest))
            pix = page.get_pixmap(matrix=pymupdf.Matrix(eff_scale, eff_scale), alpha=False)
            jpg_bytes = pix.tobytes("jpeg", jpg_quality=jpg_quality)

        img_b64 = base64.b64encode(jpg_bytes).decode("utf-8")
        with MUPDF_LOCK:
            self._pages[cache_key] = (total_pages, img_b64)
            self._pages.move_to_end(cache_key)
            while len(self._pages) > self.max_pages:
                self._pages.popitem(last=False)
            return p_idx + 1, total_pages, img_b64

    def invalidate_path(self, path):
        with MUPDF_LOCK:
            entry = self._docs.pop(path, None)
            if entry is not None:
                _, doc = entry
                try:
                    doc.close()
                except Exception:
                    pass
            stale_keys = [k for k in self._pages if k[0] == path]
            for k in stale_keys:
                self._pages.pop(k, None)


PDF_CACHE = PDFPageCache()


TESSDATA_DIR = DATA_DIR / "tessdata"
_TESSDATA_URLS = {
    "urd.traineddata": "https://github.com/tesseract-ocr/tessdata_fast/raw/main/urd.traineddata",
    "ara.traineddata": "https://github.com/tesseract-ocr/tessdata_fast/raw/main/ara.traineddata",
}
_MAX_TESSDATA_BYTES = 25 * 1024 * 1024


def ensure_urdu_tessdata(allow_download: bool = False):
    """Ensure urd.traineddata & ara.traineddata exist locally; only download on explicit OCR action."""
    urd_dest = TESSDATA_DIR / "urd.traineddata"
    if urd_dest.is_file() and urd_dest.stat().st_size >= 100000:
        return True
    try:
        avail = set(pytesseract.get_languages(config=""))
        if "urd" in avail:
            return True
    except Exception:
        pass
    if not allow_download:
        return False
    try:
        TESSDATA_DIR.mkdir(parents=True, exist_ok=True)
        for fname, url in _TESSDATA_URLS.items():
            dest = TESSDATA_DIR / fname
            if dest.is_file() and dest.stat().st_size >= 100000:
                continue
            tmp_dest = TESSDATA_DIR / f"{fname}.tmp.{os.getpid()}"
            req = urllib.request.Request(url, headers={"User-Agent": f"DrFarooqResearchStudio/{__version__}"})
            total = 0
            try:
                with urllib.request.urlopen(req, timeout=20) as resp, tmp_dest.open("wb") as out_f:
                    while True:
                        chunk = resp.read(65536)
                        if not chunk:
                            break
                        total += len(chunk)
                        if total > _MAX_TESSDATA_BYTES:
                            raise ValueError("Downloaded tessdata exceeded maximum allowed size.")
                        out_f.write(chunk)
                if total >= 100000:
                    os.replace(tmp_dest, dest)
                elif tmp_dest.exists():
                    tmp_dest.unlink()
            except Exception:
                if tmp_dest.exists():
                    try:
                        tmp_dest.unlink()
                    except Exception:
                        pass
        return urd_dest.is_file()
    except Exception:
        return urd_dest.is_file()


def get_tesseract_ocr_args():
    """Return (lang_str, extra_config) using local TESSDATA_DIR if Urdu pack is stored there."""
    urd_local = TESSDATA_DIR / "urd.traineddata"
    if urd_local.is_file():
        tdir = str(TESSDATA_DIR).replace("\\", "/")
        if any(bad in tdir for bad in ('"', "\r", "\n")):
            tdir = ""
        langs = "urd+ara" if (TESSDATA_DIR / "ara.traineddata").is_file() else "urd"
        if tdir:
            return langs, f'--tessdata-dir "{tdir}" --psm 6'
        return langs, "--psm 6"
    try:
        avail = set(pytesseract.get_languages(config=""))
        if "urd" in avail:
            return ("urd+ara+eng" if "ara" in avail else "urd+eng"), "--psm 6"
        if "ara" in avail:
            return "ara+eng", "--psm 6"
    except Exception:
        pass
    return "eng", "--psm 6"


def preprocess_pil_for_urdu_ocr(pil_img):
    """Enhance contrast, upscale, and sharpen scanned Nastaliq pages for cleaner OCR."""
    from PIL import ImageEnhance, ImageFilter
    gray = pil_img.convert("L")
    w, h = gray.size
    if w < 1600:
        scale = min(2.2, 1800 / max(1, w))
        gray = gray.resize((int(w * scale), int(h * scale)), Image.Resampling.LANCZOS)
    gray = ImageEnhance.Contrast(gray).enhance(1.75)
    gray = gray.filter(ImageFilter.SHARPEN)
    return gray


def configure_tesseract():
    if not HAS_OCR_LIBS:
        return False
    binary = find_tesseract_binary()
    if binary:
        pytesseract.pytesseract.tesseract_cmd = binary
        return True
    return False


TESSERACT_READY = configure_tesseract()

SUPPORTED_EXTS = {
    ".pdf": "pdf",
    ".epub": "ebook",
    ".mobi": "ebook",
    ".djvu": "ebook",
    ".azw3": "ebook",
    ".fb2": "ebook",
    ".chm": "ebook",
    ".docx": "word",
    ".doc": "word",
    ".rtf": "word",
    ".odt": "word",
    ".pages": "word",
    ".tex": "word",
    ".bib": "word",
    ".pptx": "presentation",
    ".ppt": "presentation",
    ".ppsx": "presentation",
    ".pps": "presentation",
    ".odp": "presentation",
    ".key": "presentation",
    ".xlsx": "spreadsheet",
    ".xls": "spreadsheet",
    ".xlsm": "spreadsheet",
    ".csv": "spreadsheet",
    ".ods": "spreadsheet",
    ".tsv": "spreadsheet",
    ".txt": "text",
    ".md": "text",
    ".log": "text",
    ".py": "code",
    ".html": "code",
    ".htm": "code",
    ".json": "code",
    ".js": "code",
    ".css": "code",
    ".xml": "code",
    ".zip": "archive",
    ".rar": "archive",
    ".7z": "archive",
    ".tar": "archive",
    ".gz": "archive",
    ".iso": "archive",
    ".exe": "software",
    ".msi": "software",
    ".bat": "software",
    ".apk": "software",
    ".jpg": "image",
    ".jpeg": "image",
    ".png": "image",
    ".webp": "image",
    ".svg": "image",
    ".gif": "image",
    ".bmp": "image",
    ".tiff": "image",
    ".tif": "image",
    ".ico": "image",
    ".heic": "image",
    ".mp3": "audio",
    ".wav": "audio",
    ".m4a": "audio",
    ".ogg": "audio",
    ".flac": "audio",
    ".aac": "audio",
    ".wma": "audio",
    ".opus": "audio",
    ".amr": "audio",
    ".mid": "audio",
    ".mp4": "video",
    ".mkv": "video",
    ".avi": "video",
    ".mov": "video",
    ".webm": "video",
    ".flv": "video",
    ".wmv": "video",
    ".m4v": "video",
    ".3gp": "video",
    ".mpeg": "video",
    ".mpg": "video",
    ".ts": "video",
}

SKIP_DIRS = {
    "$Recycle.Bin",
    "System Volume Information",
    "Windows",
    "ProgramData",
    "AppData",
    "Program Files",
    "Program Files (x86)",
    "Duplicate_Books_Quarantine",
    "Deleted_Files_Bin",
    "node_modules",
    "__pycache__",
    ".git",
    ".venv",
    "venv",
    ".Trash",
    ".Trashes",
    ".Spotlight-V100",
    ".fseventsd",
    ".cache",
    "Library",
    "System",
    "Applications",
    "proc",
    "sys",
    "dev",
}
SKIP_DIRS_LOWER = {d.lower() for d in SKIP_DIRS}


def safe_js_json(obj) -> str:
    """Serialize data for safe embedding inside inline <script> blocks without </script> breakout."""
    return (
        json.dumps(obj, ensure_ascii=False, separators=(",", ":"))
        .replace("</", "<\\/")
        .replace("\u2028", "\\u2028")
        .replace("\u2029", "\\u2029")
    )


_SAFE_THUMB_RE = re.compile(r"^(?:direct_image|direct_video|svg:[A-Za-z0-9+/=\s]+|[A-Za-z0-9+/=\s]+)$")
_SAFE_B64_PAYLOAD_RE = re.compile(r"^[A-Za-z0-9+/=]+$")


def sanitize_thumb_value(val, ftype: str, ext: str = "") -> str:
    """Ensure thumbnail strings are strictly safe data tokens or base64 payloads."""
    if ftype == "image" and (not val or (isinstance(val, str) and val.startswith("svg:"))):
        return "direct_image"
    if ftype == "video":
        return "direct_video"
    if not val or not isinstance(val, str):
        return ""
    stripped = val.strip()
    if stripped in {"direct_image", "direct_video"}:
        return stripped
    if _SAFE_THUMB_RE.match(stripped):
        if stripped.startswith("svg:"):
            payload = "".join(stripped[4:].split())
            if payload and _SAFE_B64_PAYLOAD_RE.match(payload):
                return "svg:" + payload
        else:
            payload = "".join(stripped.split())
            if payload and _SAFE_B64_PAYLOAD_RE.match(payload):
                return payload
    label = (ext or ftype or "FILE").lstrip(".").upper()[:10] or "FILE"
    return make_badge_svg_b64(label, "#263238", "DOC")


def _canonical_path(path_str: str) -> str:
    return os.path.normcase(os.path.realpath(str(path_str)))


def find_authorized_db_key(target_path: str, db: dict) -> str | None:
    """Verify target_path exists in the active library database and return its exact key."""
    if not target_path or not isinstance(db, dict) or not db:
        return None
    if target_path in db:
        return target_path
    try:
        want = _canonical_path(target_path)
    except Exception:
        return None
    for key in db.keys():
        try:
            if _canonical_path(key) == want:
                return key
        except Exception:
            continue
    return None


def format_timestamp_parts(mtime):
    try:
        if not mtime:
            return "", "", ""
        dt = datetime.datetime.fromtimestamp(float(mtime))
        return dt.strftime("%Y"), dt.strftime("%m"), dt.strftime("%Y-%m-%d")
    except Exception:
        return "", "", ""


def get_file_hash(filepath):
    hasher = hashlib.sha256()
    try:
        size = os.path.getsize(filepath)
        hasher.update(f"SIZE::{size}::".encode("utf-8"))
        with open(filepath, "rb") as f:
            if size <= 1048576:
                hasher.update(f.read())
            else:
                chunk = 131072
                for pos in [0, size // 4, size // 2, (3 * size) // 4, max(0, size - chunk)]:
                    f.seek(pos)
                    hasher.update(f.read(chunk))
        return hasher.hexdigest()
    except Exception:
        return None


@functools.lru_cache(maxsize=64)
def make_badge_svg_b64(label, bg_color, icon_text):
    def _xml_esc(val):
        return (
            str(val or "")
            .replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
            .replace('"', "&quot;")
        )

    safe_bg = bg_color if re.match(r"^#[0-9a-fA-F]{3,8}$", str(bg_color or "")) else "#263238"
    svg = f"""<svg xmlns="http://www.w3.org/2000/svg" width="200" height="260" viewBox="0 0 200 260">
    <rect width="200" height="260" fill="{safe_bg}" rx="8"/>
    <circle cx="100" cy="105" r="42" fill="rgba(255,255,255,0.12)"/>
    <text x="100" y="118" font-family="Segoe UI, Arial" font-size="30" fill="#ffffff" text-anchor="middle">{_xml_esc(icon_text)}</text>
    <text x="100" y="185" font-family="Segoe UI, Arial" font-size="14" font-weight="bold" fill="#e0e0e0" text-anchor="middle">{_xml_esc(label)}</text>
    </svg>"""
    return "svg:" + base64.b64encode(svg.encode("utf-8")).decode("utf-8")


def extract_zip_contents(filepath):
    try:
        with zipfile.ZipFile(filepath, "r") as zf:
            names = [os.path.basename(n) for n in zf.namelist() if not n.endswith("/")]
            count = len(names)
            preview = " | ".join(names[:25])[:600]
            return count, f"Archive Contents ({count} files): {preview}"
    except Exception:
        return 0, "Compressed Archive File"


def extract_media_metadata(filepath, ftype, size_mb):
    ext = os.path.splitext(filepath)[1].lower()

    if ftype == "pdf":
        if size_mb > MAX_RENDER_MB:
            return make_badge_svg_b64("LARGE PDF", "#263238", "PDF"), 0, ""
        try:
            with MUPDF_LOCK, pymupdf.open(filepath) as doc:
                total_pages = len(doc)
                if total_pages == 0:
                    return None, 0, ""
                page = doc[0]
                pix = page.get_pixmap(matrix=pymupdf.Matrix(0.28, 0.28), alpha=False, annots=False)
                img_bytes = pix.tobytes("jpeg", jpg_quality=65)
                sample_parts = []
                for p_i in range(min(3, total_pages)):
                    t = doc[p_i].get_text("text", flags=0).strip()
                    if t:
                        sample_parts.append(f"--- Page {p_i + 1} ---\n" + t[:1200])
                snippet = "\n\n".join(sample_parts)[:3200]
            return base64.b64encode(img_bytes).decode("utf-8"), total_pages, snippet
        except Exception:
            return None, 0, ""

    elif ftype == "ebook":
        return make_badge_svg_b64(ext.upper(), "#4e342e", "BOOK"), 0, f"Digital E-Book ({ext.upper()})"

    elif ftype == "word":
        snippet = ""
        para_count = 0
        if HAS_DOCX and ext == ".docx":
            try:
                d = docx.Document(filepath)
                paras = [p.text.strip() for p in d.paragraphs if p.text.strip()]
                para_count = len(paras)
                snippet = "\n\n".join(paras[:35])[:4500]
            except Exception:
                snippet = "Word Document"
        elif ext in {".tex", ".bib"}:
            try:
                with open(filepath, "r", encoding="utf-8", errors="ignore") as tf:
                    snippet = tf.read(4500).strip()
            except Exception:
                pass
        return make_badge_svg_b64("WORD / DOC", "#1565c0", "DOC"), para_count, snippet

    elif ftype == "presentation":
        snippet = f"Presentation Slides ({ext.upper()})"
        slide_count = 0
        if HAS_PPTX and ext in {".pptx", ".ppsx"}:
            try:
                prs = pptx.Presentation(filepath)
                slide_count = len(prs.slides)
                texts = []
                for idx, slide in enumerate(prs.slides[:15], 1):
                    s_txt = [sh.text.strip() for sh in slide.shapes if hasattr(sh, "text") and sh.text.strip()]
                    if s_txt:
                        texts.append(f"[Slide {idx}] " + " | ".join(s_txt))
                if texts:
                    snippet = "\n".join(texts)[:4000]
            except Exception:
                pass
        return make_badge_svg_b64("POWERPOINT", "#d84315", "PPT"), slide_count, snippet

    elif ftype == "spreadsheet":
        snippet = f"Spreadsheet / Data ({ext.upper()})"
        if ext in {".csv", ".tsv"}:
            try:
                with open(filepath, "r", encoding="utf-8", errors="ignore") as cf:
                    snippet = cf.read(3000).strip()
            except Exception:
                pass
        return make_badge_svg_b64("EXCEL / DATA", "#2e7d32", "XLS"), 0, snippet

    elif ftype in {"text", "code"}:
        snippet = ""
        line_count = 0
        try:
            with open(filepath, "r", encoding="utf-8", errors="ignore") as tf:
                content = tf.read(6000)
                line_count = content.count("\n") + 1
                snippet = content.strip()
        except Exception:
            pass
        color = "#00695c" if ftype == "text" else "#37474f"
        return make_badge_svg_b64(ext.upper(), color, "TXT"), line_count, snippet

    elif ftype == "archive":
        if ext == ".zip":
            cnt, info_txt = extract_zip_contents(filepath)
            return make_badge_svg_b64("ZIP ARCHIVE", "#6d4c41", "ZIP"), cnt, info_txt
        return make_badge_svg_b64(ext.upper(), "#5d4037", "ARC"), 0, f"Compressed Archive ({ext.upper()})"

    elif ftype == "software":
        return make_badge_svg_b64("SOFTWARE", "#283593", "APP"), 0, f"Application / Installer ({ext.upper()})"

    elif ftype == "image":
        return "direct_image", 1, f"Image File ({ext.upper()})"

    elif ftype == "audio":
        return make_badge_svg_b64(ext.upper(), "#6a1b9a", "♪"), 0, f"Audio Recording ({ext.upper()})"

    elif ftype == "video":
        return "direct_video", 0, f"Video File ({ext.upper()})"

    return None, 0, ""


def load_database(filepath=None):
    target = Path(filepath) if filepath is not None else Path(DB_FILE)
    is_ocr = target == Path(OCR_CACHE_FILE)
    lock = OCR_LOCK if is_ocr else DB_LOCK
    with lock:
        if target.is_file():
            try:
                with target.open("r", encoding="utf-8") as f:
                    data = json.load(f)
            except Exception:
                data = {}
        else:
            data = {}
    if not is_ocr and (filepath is None or target == Path(DB_FILE)):
        DB_INDEX.update_from_dict(data, target)
    return data


def save_database(db, filepath=None):
    target = Path(filepath) if filepath is not None else Path(DB_FILE)
    is_ocr = target == Path(OCR_CACHE_FILE)
    lock = OCR_LOCK if is_ocr else DB_LOCK
    tmp_path = Path(f"{target}.tmp.{os.getpid()}.{threading.get_ident()}")
    with lock:
        try:
            target.parent.mkdir(parents=True, exist_ok=True)
            with tmp_path.open("w", encoding="utf-8") as f:
                json.dump(db, f, ensure_ascii=False, separators=(",", ":"))
            os.replace(tmp_path, target)
        except Exception:
            if tmp_path.exists():
                try:
                    tmp_path.unlink()
                except Exception:
                    pass
            raise
    if not is_ocr and (filepath is None or target == Path(DB_FILE)):
        DB_INDEX.update_from_dict(db, target)



def fast_scan_files(search_paths, allowed_exts, cancel_event=None, progress_cb=None):
    """High-speed os.scandir directory walker that reuses OS stat metadata with zero extra stat calls."""
    results = []
    allowed_keys = {k.lower(): v for k, v in (allowed_exts or {}).items()}
    last_report = time.monotonic()

    for base_path in search_paths:
        if cancel_event is not None and cancel_event.is_set():
            break
        if not base_path or not os.path.exists(base_path):
            continue
        drv_label = get_drive_label(base_path)
        stack = [str(base_path)]
        while stack:
            if cancel_event is not None and cancel_event.is_set():
                break
            cur_dir = stack.pop()
            try:
                with os.scandir(cur_dir) as it:
                    for entry in it:
                        try:
                            if entry.is_symlink():
                                continue
                            if entry.is_dir(follow_symlinks=False):
                                if entry.name.lower() not in SKIP_DIRS_LOWER:
                                    stack.append(entry.path)
                            elif entry.is_file(follow_symlinks=False):
                                ext = os.path.splitext(entry.name)[1].lower()
                                ftype = allowed_keys.get(ext)
                                if ftype is not None:
                                    st = entry.stat(follow_symlinks=False)
                                    results.append((entry.path, entry.name, ftype, drv_label, st.st_mtime, st.st_size))
                        except OSError:
                            continue
            except OSError:
                continue

            if progress_cb is not None:
                now = time.monotonic()
                if now - last_report >= 0.25:
                    last_report = now
                    progress_cb(len(results), cur_dir)

    return results


def _index_single_file(item):
    """Compute SHA-256 fingerprint and extract thumbnail/snippet for one discovered file."""
    full_path, file_name, ftype, drv_label, mtime, size_bytes = item
    try:
        size_mb = round(size_bytes / (1024 * 1024), 2)
        file_hash = get_file_hash(full_path)
        thumb, pages, snippet = extract_media_metadata(full_path, ftype, size_mb)
        if not thumb:
            return full_path, None
        return full_path, {
            "title": os.path.splitext(file_name)[0],
            "path": full_path,
            "folder": os.path.basename(os.path.dirname(full_path)) or "Root",
            "drive_label": drv_label,
            "type": ftype,
            "pages": pages,
            "size_mb": size_mb,
            "hash": file_hash,
            "mtime": mtime,
            "thumb": thumb,
            "snippet": snippet,
        }
    except Exception:
        return full_path, None


BIB_VIEWER_SCRIPT = r"""
(function () {
    const data = window.BIB_DATA || { generatedAt: "", sourceLabel: "", items: [] };
    const allItems = Array.isArray(data.items) ? data.items : [];
    const COLLATOR_UR = new Intl.Collator(["ur", "en"], { numeric: true, sensitivity: "base" });
    const COLLATOR_EN = new Intl.Collator(["en", "ur"], { numeric: true, sensitivity: "base" });

    function escapeHtml(text) {
        if (text === null || text === undefined) return "";
        return String(text)
            .replace(/&/g, "&amp;")
            .replace(/</g, "&lt;")
            .replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;")
            .replace(/'/g, "&#39;");
    }

    function escapeRegex(str) {
        return String(str || "").replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    }

    function copyTextSafe(text) {
        if (navigator.clipboard && navigator.clipboard.writeText) {
            return navigator.clipboard.writeText(text).catch(() => fallbackCopy(text));
        }
        return fallbackCopy(text);
    }

    function fallbackCopy(text) {
        return new Promise((resolve, reject) => {
            try {
                const ta = document.createElement("textarea");
                ta.value = text;
                ta.style.position = "fixed";
                ta.style.opacity = "0";
                document.body.appendChild(ta);
                ta.focus();
                ta.select();
                const ok = document.execCommand("copy");
                document.body.removeChild(ta);
                if (ok) resolve();
                else reject(new Error("Copy failed"));
            } catch (err) {
                reject(err);
            }
        });
    }

    function buildSearchText(item) {
        return [
            item.t || "",
            item.f || "",
            item.p || "",
            item.yr || "",
            item.dt || "",
            item.dl || "",
            item.tp || "",
            item.tg || "",
            item.nt || ""
        ].join(" ").toLowerCase();
    }

    const preparedItems = allItems.map((it) => Object.assign({}, it, { _q: buildSearchText(it) }));

    function highlightHtml(rawText, rx) {
        const safe = escapeHtml(rawText || "");
        if (!rx) return safe;
        return safe.replace(rx, "<mark>$1</mark>");
    }

    function compareItems(a, b, sortMode, isUrduGroup) {
        const collator = isUrduGroup ? COLLATOR_UR : COLLATOR_EN;
        if (sortMode === "alpha_desc") {
            return collator.compare(b.t || "", a.t || "");
        }
        if (sortMode === "year_desc") {
            const ya = parseInt(a.yr || "0", 10) || 0;
            const yb = parseInt(b.yr || "0", 10) || 0;
            if (yb !== ya) return yb - ya;
            return collator.compare(a.t || "", b.t || "");
        }
        if (sortMode === "year_asc") {
            const ya = parseInt(a.yr || "9999", 10) || 9999;
            const yb = parseInt(b.yr || "9999", 10) || 9999;
            if (ya !== yb) return ya - yb;
            return collator.compare(a.t || "", b.t || "");
        }
        if (sortMode === "folder_asc") {
            const fc = collator.compare(a.f || "", b.f || "");
            return fc !== 0 ? fc : collator.compare(a.t || "", b.t || "");
        }
        return collator.compare(a.t || "", b.t || "");
    }

    function getUiState() {
        const searchEl = document.getElementById("bibSearchBox");
        const langEl = document.getElementById("bibLangFilter");
        const sortEl = document.getElementById("bibSortSelect");
        const headingEl = document.getElementById("bibHeadingInput");
        const showPathEl = document.getElementById("optShowPath");
        const showMetaEl = document.getElementById("optShowMeta");
        const showNotesEl = document.getElementById("optShowNotes");
        const printMarksEl = document.getElementById("optPrintMarks");

        const queryRaw = (searchEl ? searchEl.value : "").trim();
        const tokens = queryRaw ? queryRaw.toLowerCase().split(/\s+/).filter(Boolean) : [];
        return {
            queryRaw,
            tokens,
            lang: langEl ? langEl.value : "all",
            sort: sortEl ? sortEl.value : "alpha_asc",
            heading: (headingEl ? headingEl.value : "").trim() || "جامع کتابیات (Alphabetical Research Bibliography)",
            showPath: showPathEl ? showPathEl.checked : true,
            showMeta: showMetaEl ? showMetaEl.checked : true,
            showNotes: showNotesEl ? showNotesEl.checked : true,
            printMarks: printMarksEl ? printMarksEl.checked : false
        };
    }

    let currentUrduList = [];
    let currentEngList = [];

    function renderBibliography() {
        const st = getUiState();
        document.body.classList.toggle("print-marks", st.printMarks);

        const headingTarget = document.getElementById("bibDocHeading");
        if (headingTarget) headingTarget.innerText = "📚 " + st.heading;

        let rx = null;
        if (st.tokens.length > 0) {
            const escapedTokens = st.tokens.map(escapeRegex).filter(Boolean);
            if (escapedTokens.length > 0) {
                rx = new RegExp("(" + escapedTokens.join("|") + ")", "gi");
            }
        }

        const matched = preparedItems.filter((item) => {
            if (st.lang === "urdu" && !item.isUrdu) return false;
            if (st.lang === "english" && item.isUrdu) return false;
            if (st.tokens.length === 0) return true;
            for (let i = 0; i < st.tokens.length; i++) {
                if (!item._q.includes(st.tokens[i])) return false;
            }
            return true;
        });

        currentUrduList = matched.filter((b) => b.isUrdu).sort((a, b) => compareItems(a, b, st.sort, true));
        currentEngList = matched.filter((b) => !b.isUrdu).sort((a, b) => compareItems(a, b, st.sort, false));

        const urduSec = document.getElementById("urduSecWrap");
        const engSec = document.getElementById("engSecWrap");
        const urduListEl = document.getElementById("urduBibList");
        const engListEl = document.getElementById("engBibList");
        const emptyStateEl = document.getElementById("bibEmptyState");

        if (urduSec && urduListEl) {
            urduSec.style.display = currentUrduList.length > 0 ? "" : "none";
            urduListEl.innerHTML = currentUrduList.map((b) => {
                const titleHtml = highlightHtml(b.t, rx);
                const metaHtml = st.showMeta
                    ? ` <span class="bib-meta">— [فولڈر: <em>${highlightHtml(b.f, rx)}</em> | صفحات: ${escapeHtml(b.pg || "N/A")} | سال: ${escapeHtml(b.yr || "N/A")}]</span>`
                    : "";
                const notesParts = [];
                if (b.tg) notesParts.push("ٹیگ: " + highlightHtml(b.tg, rx));
                if (b.nt) notesParts.push("نوٹ: " + highlightHtml(b.nt, rx));
                const notesHtml = (st.showNotes && notesParts.length > 0)
                    ? `<div class="bib-note">📝 ${notesParts.join(" — ")}</div>`
                    : "";
                const pathHtml = st.showPath
                    ? `<div class="bib-path" dir="ltr">📂 ${highlightHtml(b.p, rx)}</div>`
                    : "";
                return `<li class="bib-item"><strong>${titleHtml}</strong>${metaHtml}${notesHtml}${pathHtml}</li>`;
            }).join("");
        }

        if (engSec && engListEl) {
            engSec.style.display = currentEngList.length > 0 ? "" : "none";
            engListEl.innerHTML = currentEngList.map((b) => {
                const titleHtml = highlightHtml(b.t, rx);
                const metaHtml = st.showMeta
                    ? ` <span class="bib-meta">— [Folder: <em>${highlightHtml(b.f, rx)}</em> | Pages: ${escapeHtml(b.pg || "N/A")} | Year: ${escapeHtml(b.yr || "N/A")}]</span>`
                    : "";
                const notesParts = [];
                if (b.tg) notesParts.push("Tag: " + highlightHtml(b.tg, rx));
                if (b.nt) notesParts.push("Note: " + highlightHtml(b.nt, rx));
                const notesHtml = (st.showNotes && notesParts.length > 0)
                    ? `<div class="bib-note">📝 ${notesParts.join(" — ")}</div>`
                    : "";
                const pathHtml = st.showPath
                    ? `<div class="bib-path">📂 ${highlightHtml(b.p, rx)}</div>`
                    : "";
                return `<li class="bib-item"><strong>${titleHtml}</strong>${metaHtml}${notesHtml}${pathHtml}</li>`;
            }).join("");
        }

        const totalShown = currentUrduList.length + currentEngList.length;
        if (emptyStateEl) {
            emptyStateEl.style.display = totalShown === 0 ? "block" : "none";
        }

        const matchBadge = document.getElementById("bibMatchCount");
        if (matchBadge) {
            matchBadge.innerText = `Showing: ${totalShown} / ${allItems.length}`;
        }

        const clearBtn = document.getElementById("bibClearSearchBtn");
        if (clearBtn) {
            clearBtn.style.display = st.queryRaw ? "inline-flex" : "none";
        }

        const bannerSummary = document.getElementById("bibBannerSummary");
        if (bannerSummary) {
            const filterPart = st.queryRaw ? ` | Filter: "${st.queryRaw}"` : "";
            const srcPart = data.sourceLabel ? ` | ${data.sourceLabel}` : "";
            const genPart = data.generatedAt ? ` | Prepared: ${data.generatedAt}` : "";
            bannerSummary.innerText =
                `Visible Entries: ${totalShown} of ${allItems.length} (Urdu: ${currentUrduList.length} | English/Other: ${currentEngList.length})${filterPart}${srcPart}${genPart}`;
        }
    }

    function formatPlainEntry(b, idx, st, isUrdu) {
        const parts = [`${idx + 1}. ${b.t || ""}`];
        if (st.showMeta) {
            parts.push(
                isUrdu
                    ? `   [فولڈر: ${b.f || ""} | صفحات: ${b.pg || "N/A"} | سال: ${b.yr || "N/A"}]`
                    : `   [Folder: ${b.f || ""} | Pages: ${b.pg || "N/A"} | Year: ${b.yr || "N/A"}]`
            );
        }
        if (st.showNotes && (b.tg || b.nt)) {
            const notes = [];
            if (b.tg) notes.push((isUrdu ? "ٹیگ: " : "Tag: ") + b.tg);
            if (b.nt) notes.push((isUrdu ? "نوٹ: " : "Note: ") + b.nt);
            parts.push("   " + notes.join(" | "));
        }
        if (st.showPath) {
            parts.push("   " + (b.p || ""));
        }
        return parts.join("\n");
    }

    function copyVisibleBibliography() {
        const st = getUiState();
        const sections = [];
        if (currentUrduList.length > 0) {
            sections.push("اردو کتب و مصادر:\n" + currentUrduList.map((b, i) => formatPlainEntry(b, i, st, true)).join("\n\n"));
        }
        if (currentEngList.length > 0) {
            sections.push("English & International Sources:\n" + currentEngList.map((b, i) => formatPlainEntry(b, i, st, false)).join("\n\n"));
        }
        const total = currentUrduList.length + currentEngList.length;
        if (total === 0) {
            alert("No visible entries to copy.");
            return;
        }
        const header = `${st.heading}\nVisible Entries: ${total}\n${"=".repeat(50)}\n\n`;
        copyTextSafe(header + sections.join("\n\n----------------------------------------\n\n")).then(() => {
            const btn = document.getElementById("copyBibBtn");
            if (btn) {
                btn.innerText = `✅ Copied (${total})!`;
                setTimeout(() => { btn.innerText = "📋 Copy Visible"; }, 2500);
            }
            alert(`Copied ${total} bibliography entries to clipboard!`);
        }).catch(() => {
            alert("Could not copy automatically. Please select text manually or use Download Word (.doc).");
        });
    }

    function downloadWordBibliography() {
        const total = currentUrduList.length + currentEngList.length;
        if (total === 0) {
            alert("No visible entries to export.");
            return;
        }
        const area = document.getElementById("bibContentArea").cloneNode(true);
        area.querySelectorAll("mark").forEach((m) => {
            m.replaceWith(document.createTextNode(m.textContent || ""));
        });
        const docHtml =
            '<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">' +
            '<head><meta charset="utf-8"><style>body{font-family:Georgia,"Jameel Noori Nastaleeq",serif;line-height:1.75;} .bib-path{font-size:11px;color:#555;} .bib-note{font-size:12px;color:#444;}</style></head>' +
            "<body>" + area.innerHTML + "</body></html>";
        const blob = new Blob(["\ufeff", docHtml], { type: "application/msword;charset=utf-8" });
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = "Academic_Bibliography_Dr_Farooq.doc";
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        setTimeout(() => URL.revokeObjectURL(url), 1500);
    }

    function printBibliography() {
        renderBibliography();
        window.print();
    }

    function clearBibSearch() {
        const searchEl = document.getElementById("bibSearchBox");
        if (searchEl) {
            searchEl.value = "";
            searchEl.focus();
        }
        renderBibliography();
    }

    window.renderBibliography = renderBibliography;
    window.clearBibSearch = clearBibSearch;
    window.copyVisibleBibliography = copyVisibleBibliography;
    window.downloadWordBibliography = downloadWordBibliography;
    window.printBibliography = printBibliography;
    window.__BIB_TEST_API__ = { escapeRegex, highlightHtml, compareItems, renderBibliography };

    function bindEvents() {
        const searchEl = document.getElementById("bibSearchBox");
        if (searchEl) {
            searchEl.addEventListener("input", renderBibliography);
            searchEl.addEventListener("keydown", (e) => {
                if (e.key === "Escape") clearBibSearch();
            });
        }
        ["bibLangFilter", "bibSortSelect", "optShowPath", "optShowMeta", "optShowNotes", "optPrintMarks"].forEach((id) => {
            const el = document.getElementById(id);
            if (el) el.addEventListener("change", renderBibliography);
        });
        const headingEl = document.getElementById("bibHeadingInput");
        if (headingEl) headingEl.addEventListener("input", renderBibliography);

        const clearBtn = document.getElementById("bibClearSearchBtn");
        if (clearBtn) clearBtn.addEventListener("click", clearBibSearch);
        const printBtn = document.getElementById("bibPrintBtn");
        if (printBtn) printBtn.addEventListener("click", printBibliography);
        const copyBtn = document.getElementById("copyBibBtn");
        if (copyBtn) copyBtn.addEventListener("click", copyVisibleBibliography);
        const wordBtn = document.getElementById("bibWordBtn");
        if (wordBtn) wordBtn.addEventListener("click", downloadWordBibliography);

        renderBibliography();
    }

    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", bindEvents);
    } else {
        bindEvents();
    }
})();
"""

DOSSIER_VIEWER_STYLE = r"""
    * { box-sizing: border-box; }
    body { font-family: 'Segoe UI', Tahoma, 'Jameel Noori Nastaleeq', sans-serif; background: #0d1015; color: #e4e6eb; margin: 0; padding: 20px; }
    .header { background: linear-gradient(145deg, #161b22, #121720); border: 1px solid #30363d; border-radius: 14px; padding: 20px; text-align: center; margin-bottom: 18px; box-shadow: 0 8px 28px rgba(0,0,0,0.45); }
    h1 { margin: 0 0 6px 0; color: #58a6ff; font-size: 24px; }
    .gift { color: #ffd54f; font-size: 14.5px; margin-bottom: 10px; }
    .kpi-bar { display: flex; justify-content: center; gap: 10px; flex-wrap: wrap; margin: 10px 0 12px 0; }
    .kpi-pill { background: #0d1117; border: 1px solid #2b3340; color: #cfd8dc; padding: 5px 12px; border-radius: 999px; font-size: 12.5px; }
    .kpi-pill strong { color: #80cbc4; }
    .header-actions { display: flex; justify-content: center; gap: 10px; flex-wrap: wrap; margin-top: 10px; }
    .action-btn { border: none; color: #fff; padding: 8px 16px; border-radius: 20px; font-weight: bold; cursor: pointer; font-size: 13px; transition: transform 0.14s ease, filter 0.14s ease; font-family: inherit; }
    .action-btn:hover { transform: translateY(-1px); filter: brightness(1.1); }
    .layout { display: grid; grid-template-columns: minmax(340px, 1.05fr) minmax(380px, 1.35fr); gap: 18px; align-items: start; }
    @media (max-width: 980px) { .layout { grid-template-columns: 1fr; } }
    .panel { background: #161b22; border: 1px solid #30363d; border-radius: 14px; padding: 18px; position: relative; }
    .panel-top { display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; border-bottom: 1px solid #21262d; padding-bottom: 10px; margin-bottom: 12px; }
    h2 { margin: 0; color: #4db6ac; font-size: 18px; }
    .mini-btn { background: #21262d; color: #cfd8dc; border: 1px solid #30363d; border-radius: 14px; padding: 4px 10px; font-size: 12px; cursor: pointer; font-family: inherit; }
    .mini-btn:hover { background: #2d3440; color: #fff; border-color: #4db6ac; }
    .graph-stage { position: relative; width: 100%; }
    canvas#graphCanvas { width: 100%; height: 420px; display: block; background: radial-gradient(circle at 50% 45%, #111824 0%, #090c10 100%); border-radius: 12px; border: 1px solid #262e3a; cursor: default; touch-action: none; }
    .graph-hint { font-size: 12px; color: #90a4ae; margin-top: 8px; line-height: 1.5; }
    .graph-tooltip { position: absolute; pointer-events: none; background: rgba(13, 17, 23, 0.96); color: #e4e6eb; border: 1px solid #58a6ff; border-radius: 10px; padding: 8px 12px; font-size: 12.5px; line-height: 1.5; max-width: 270px; z-index: 30; box-shadow: 0 8px 24px rgba(0,0,0,0.65); display: none; direction: auto; }
    .concept-chips { display: flex; flex-wrap: wrap; gap: 7px; margin-top: 12px; }
    .concept-chip { display: inline-flex; align-items: center; gap: 6px; background: #0d1117; color: #e0f2f1; border: 1px solid #2d3746; padding: 5px 12px; border-radius: 999px; font-size: 12.5px; cursor: pointer; transition: all 0.15s ease; }
    .concept-chip:hover { border-color: #80cbc4; transform: translateY(-1px); }
    .concept-chip.active { background: #00695c; border-color: #80cbc4; color: #fff; font-weight: bold; }
    .chip-dot { width: 9px; height: 9px; border-radius: 50%; display: inline-block; }
    .filter-bar { display: flex; gap: 10px; margin-bottom: 10px; flex-wrap: wrap; align-items: center; }
    input, select { background: #0d1117; border: 1px solid #30363d; color: #fff; padding: 8px 14px; border-radius: 20px; font-family: inherit; font-size: 13.5px; outline: none; }
    input:focus, select:focus { border-color: #4db6ac; }
    .active-filter-bar { display: none; align-items: center; justify-content: space-between; gap: 8px; flex-wrap: wrap; background: rgba(255, 213, 79, 0.1); border: 1px solid rgba(255, 213, 79, 0.45); color: #ffe082; padding: 7px 12px; border-radius: 10px; margin-bottom: 12px; font-size: 13px; }
    .active-filter-bar.open { display: flex; }
    .card { background: #0d1117; border: 1px solid #21262d; border-left: 4px solid #58a6ff; border-radius: 10px; padding: 14px; margin-bottom: 12px; }
    .card-meta { font-size: 12.5px; color: #8b949e; margin-bottom: 8px; display: flex; justify-content: space-between; align-items: center; gap: 8px; flex-wrap: wrap; }
    .term-tag { display: inline-block; background: #1f6feb; color: #fff; padding: 2px 9px; border-radius: 999px; font-size: 11.5px; font-weight: bold; margin-right: 6px; }
    .mode-tag { display: inline-block; background: #21262d; color: #90a4ae; padding: 2px 8px; border-radius: 999px; font-size: 11px; border: 1px solid #30363d; }
    .snippet { font-size: 15.5px; line-height: 1.85; color: #d5dce4; direction: auto; }
    mark.term-hit { background: #ffd54f; color: #111; padding: 0 4px; border-radius: 3px; font-weight: bold; }
    a.open-link { color: #58a6ff; text-decoration: none; font-weight: bold; white-space: nowrap; }
    a.open-link:hover { text-decoration: underline; }
    @media print {
        body { background: #fff !important; color: #111 !important; padding: 0 !important; }
        .header, .panel { background: #fff !important; color: #111 !important; border: 1px solid #ccc !important; box-shadow: none !important; }
        .layout { grid-template-columns: 1fr !important; }
        .header-actions, .filter-bar, .mini-btn, .graph-hint, .graph-tooltip { display: none !important; }
        h1, h2 { color: #000 !important; }
        .gift, .kpi-pill, .card-meta { color: #333 !important; border-color: #bbb !important; }
        .card { background: #fff !important; border: 1px solid #ccc !important; border-left: 4px solid #333 !important; break-inside: avoid; }
        .snippet { color: #000 !important; }
        canvas#graphCanvas { background: #fff !important; border: 1px solid #999 !important; height: 340px !important; }
        a.open-link { color: #000 !important; }
    }
"""

DOSSIER_VIEWER_SCRIPT = r"""
(function () {
    const DATA = window.DOSSIER_DATA || {};
    const GRAPH_DATA = DATA.graph || { nodes: [], edges: [] };
    const CITATIONS = Array.isArray(DATA.citations) ? DATA.citations : [];
    const META = DATA.meta || {};
    const PALETTE = ["#4db6ac", "#58a6ff", "#ffb74d", "#ce93d8", "#f06292", "#81c784", "#64b5f6", "#ffd54f"];

    let nodePositions = [];
    let edgeSegments = [];
    let activeNode = null;
    let activeEdge = null;
    let hoveredNodeId = null;
    let hoveredEdgeKey = null;
    let dragState = null;

    function esc(s) {
        return String(s || "")
            .replace(/&/g, "&amp;")
            .replace(/</g, "&lt;")
            .replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;")
            .replace(/'/g, "&#39;");
    }

    function escapeRegex(s) {
        return String(s || "").replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    }

    function safeFileHref(u) {
        const s = String(u || "").trim();
        const low = s.toLowerCase();
        if (low.startsWith("file://") || low.startsWith("https://") || low.startsWith("http://")) {
            return esc(s);
        }
        return "#";
    }

    function edgeKey(a, b) {
        return a <= b ? (a + "\u0000" + b) : (b + "\u0000" + a);
    }

    function copyTextSafe(text) {
        if (navigator.clipboard && navigator.clipboard.writeText) {
            return navigator.clipboard.writeText(text).catch(() => fallbackCopy(text));
        }
        return fallbackCopy(text);
    }

    function fallbackCopy(text) {
        return new Promise((resolve, reject) => {
            try {
                const ta = document.createElement("textarea");
                ta.value = text;
                ta.style.position = "fixed";
                ta.style.opacity = "0";
                document.body.appendChild(ta);
                ta.focus();
                ta.select();
                const ok = document.execCommand("copy");
                document.body.removeChild(ta);
                if (ok) resolve(); else reject(new Error("Copy failed"));
            } catch (e) {
                reject(e);
            }
        });
    }

    function computeSharedPathsForEdge(edge) {
        const sharedPaths = new Set();
        if (edge && Array.isArray(edge.books) && edge.books.length > 0) {
            edge.books.forEach(b => {
                if (b && b.path) sharedPaths.add(String(b.path));
            });
            return sharedPaths;
        }
        const pathsA = new Set();
        const pathsB = new Set();
        CITATIONS.forEach(c => {
            const key = c.path || c.title || "";
            if (!key) return;
            if (c.term === edge.source) pathsA.add(key);
            if (c.term === edge.target) pathsB.add(key);
        });
        pathsA.forEach(k => {
            if (pathsB.has(k)) sharedPaths.add(k);
        });
        return sharedPaths;
    }

    function getVisibleDossierCitations() {
        const selEl = document.getElementById("termSelect");
        const filterEl = document.getElementById("localFilter");
        const termVal = selEl ? selEl.value : "all";
        const q = filterEl ? String(filterEl.value || "").toLowerCase().trim() : "";

        let sharedPaths = null;
        if (activeEdge) {
            sharedPaths = computeSharedPathsForEdge(activeEdge);
        }

        return CITATIONS.filter(c => {
            if (activeEdge) {
                const matchTerm = (c.term === activeEdge.source || c.term === activeEdge.target);
                const docKey = c.path || c.title || "";
                if (!matchTerm || !sharedPaths.has(docKey)) return false;
            } else if (activeNode) {
                if (c.term !== activeNode) return false;
            } else if (termVal && termVal !== "all") {
                if (c.term !== termVal) return false;
            }
            if (q) {
                const hay = `${c.term || ""} ${c.title || ""} ${c.folder || ""} ${c.page || ""} ${c.snippet || ""}`.toLowerCase();
                if (!hay.includes(q)) return false;
            }
            return true;
        });
    }

    function highlightSnippet(rawSnippet, primaryTerm) {
        const terms = (GRAPH_DATA.nodes || []).map(n => n.id).filter(Boolean);
        if (primaryTerm && !terms.includes(primaryTerm)) terms.push(primaryTerm);
        const escapedTerms = [...new Set(terms.map(t => esc(t)).filter(Boolean))].sort((a, b) => b.length - a.length);
        const safeText = esc(rawSnippet);
        if (escapedTerms.length === 0) return safeText;
        const rx = new RegExp("(" + escapedTerms.map(escapeRegex).join("|") + ")", "gi");
        return safeText.replace(rx, '<mark class="term-hit">$1</mark>');
    }

    function updateFilterBanner() {
        const bar = document.getElementById("activeFilterBar");
        const txt = document.getElementById("activeFilterText");
        if (!bar || !txt) return;
        if (activeEdge) {
            const bookList = (activeEdge.books || []).map(b => b.title).filter(Boolean).slice(0, 3);
            const preview = bookList.length ? ` — Sample: ${bookList.join(" · ")}` : "";
            txt.innerText = `🔗 Co-occurrence filter: ${activeEdge.source} ↔ ${activeEdge.target} (${activeEdge.weight} shared books${preview})`;
            bar.classList.add("open");
        } else if (activeNode) {
            txt.innerText = `🎯 Concept filter: ${activeNode}`;
            bar.classList.add("open");
        } else {
            bar.classList.remove("open");
        }
        document.querySelectorAll(".concept-chip").forEach(ch => {
            const id = ch.getAttribute("data-term");
            ch.classList.toggle("active", activeNode === id && !activeEdge);
        });
    }

    function renderCitations() {
        updateFilterBanner();
        const visible = getVisibleDossierCitations();
        const countEl = document.getElementById("citationsCountLabel");
        if (countEl) {
            countEl.innerText = `Showing ${Math.min(visible.length, 250)} of ${visible.length} matching citations`;
        }
        const listEl = document.getElementById("citationsList");
        if (!listEl) return;
        if (visible.length === 0) {
            listEl.innerHTML = `<div class="card" style="border-left-color:#ffd54f;"><div class="snippet">No citations match the active concept/edge filter. Click <strong>Clear Filter</strong> or adjust your search text.</div></div>`;
            return;
        }
        listEl.innerHTML = visible.slice(0, 250).map(c => {
            const safeSnippet = highlightSnippet(c.snippet, c.term);
            const openHref = safeFileHref(c.url);
            const linkHtml = openHref !== "#"
                ? `<a class="open-link" href="${openHref}" target="_blank">📖 Open Source ↗</a>`
                : `<span style="color:#78909c; font-size:12px;">Metadata citation</span>`;
            return `<div class="card">
                <div class="card-meta">
                    <span>
                        <span class="term-tag">${esc(c.term)}</span>
                        <span class="mode-tag">${esc(c.mode || "text")}</span>
                        📕 <strong>${esc(c.title)}</strong> · ${esc(c.folder || "Root")} · Page: <strong>${esc(c.page)}</strong>
                    </span>
                    ${linkHtml}
                </div>
                <div class="snippet">${safeSnippet}</div>
            </div>`;
        }).join("");
    }

    function layoutGraphNodes(W, H) {
        const nodes = GRAPH_DATA.nodes || [];
        const edges = GRAPH_DATA.edges || [];
        const cx = W / 2;
        const cy = H / 2;
        const rx = Math.max(85, Math.min(W, H) * 0.34);
        const ry = Math.max(75, H * 0.32);

        nodePositions = nodes.map((n, i) => {
            const angle = (2 * Math.PI * i) / Math.max(1, nodes.length) - Math.PI / 2;
            const r = Math.min(44, Math.max(20, 18 + Math.sqrt(Math.max(0, n.count || 0)) * 2.4));
            return {
                id: n.id,
                count: n.count || 0,
                x: nodes.length === 1 ? cx : cx + rx * Math.cos(angle),
                y: nodes.length === 1 ? cy : cy + ry * Math.sin(angle),
                r: r,
                color: PALETTE[i % PALETTE.length],
            };
        });

        if (nodePositions.length > 2) {
            const byId = new Map(nodePositions.map(n => [n.id, n]));
            const pad = 54;
            for (let step = 0; step < 55; step++) {
                for (let i = 0; i < nodePositions.length; i++) {
                    for (let j = i + 1; j < nodePositions.length; j++) {
                        const a = nodePositions[i];
                        const b = nodePositions[j];
                        let dx = b.x - a.x;
                        let dy = b.y - a.y;
                        let dist = Math.hypot(dx, dy) || 1;
                        const minSep = a.r + b.r + 58;
                        if (dist < minSep) {
                            const push = ((minSep - dist) / dist) * 0.14;
                            a.x -= dx * push;
                            a.y -= dy * push;
                            b.x += dx * push;
                            b.y += dy * push;
                        }
                    }
                }
                edges.forEach(e => {
                    const a = byId.get(e.source);
                    const b = byId.get(e.target);
                    if (!a || !b) return;
                    const dx = b.x - a.x;
                    const dy = b.y - a.y;
                    const dist = Math.hypot(dx, dy) || 1;
                    const ideal = Math.max(115, Math.min(W, H) * 0.38);
                    const pull = ((dist - ideal) / dist) * 0.04;
                    a.x += dx * pull;
                    a.y += dy * pull;
                    b.x -= dx * pull;
                    b.y -= dy * pull;
                });
                nodePositions.forEach(n => {
                    n.x = Math.max(pad, Math.min(W - pad, n.x + (cx - n.x) * 0.015));
                    n.y = Math.max(pad, Math.min(H - pad, n.y + (cy - n.y) * 0.015));
                });
            }
        }
    }

    function drawConceptGraph(relayout = false) {
        const canvas = document.getElementById("graphCanvas");
        if (!canvas || !canvas.getContext) return;
        const rect = canvas.getBoundingClientRect ? canvas.getBoundingClientRect() : { width: 560, height: 420 };
        const W = Math.max(360, Math.round(rect.width || 560));
        const H = Math.max(320, Math.round(rect.height || 420));
        const dpr = Math.min(2.5, (typeof window !== "undefined" && window.devicePixelRatio) ? window.devicePixelRatio : 1);

        if (canvas.width !== Math.round(W * dpr) || canvas.height !== Math.round(H * dpr)) {
            canvas.width = Math.round(W * dpr);
            canvas.height = Math.round(H * dpr);
            relayout = true;
        }
        if (relayout || nodePositions.length !== (GRAPH_DATA.nodes || []).length) {
            layoutGraphNodes(W, H);
        }

        const ctx = canvas.getContext("2d");
        ctx.save();
        ctx.scale(dpr, dpr);
        ctx.clearRect(0, 0, W, H);

        const posById = new Map(nodePositions.map(n => [n.id, n]));
        const edges = GRAPH_DATA.edges || [];
        edgeSegments = [];

        if (nodePositions.length === 0) {
            ctx.fillStyle = "#90a4ae";
            ctx.font = "14px Segoe UI";
            ctx.textAlign = "center";
            ctx.fillText("No concepts available to plot.", W / 2, H / 2);
            ctx.restore();
            return;
        }

        const activeEdgeKey = activeEdge ? edgeKey(activeEdge.source, activeEdge.target) : null;

        edges.forEach(e => {
            const a = posById.get(e.source);
            const b = posById.get(e.target);
            if (!a || !b) return;
            const k = edgeKey(e.source, e.target);
            edgeSegments.push({ edge: e, key: k, n1: a, n2: b });
            const isSelectedEdge = activeEdgeKey === k;
            const isHoveredEdge = hoveredEdgeKey === k;
            const isRelatedNode = activeNode && (e.source === activeNode || e.target === activeNode);

            ctx.beginPath();
            ctx.moveTo(a.x, a.y);
            ctx.lineTo(b.x, b.y);
            if (isSelectedEdge) {
                ctx.strokeStyle = "#ffd54f";
                ctx.lineWidth = Math.min(11, 3 + e.weight * 0.9);
            } else if (isHoveredEdge || isRelatedNode) {
                ctx.strokeStyle = "#80cbc4";
                ctx.lineWidth = Math.min(9, 2.5 + e.weight * 0.8);
            } else if (activeEdgeKey || activeNode) {
                ctx.strokeStyle = "rgba(88, 166, 255, 0.18)";
                ctx.lineWidth = Math.min(6, 1.5 + e.weight * 0.6);
            } else {
                ctx.strokeStyle = "rgba(88, 166, 255, 0.55)";
                ctx.lineWidth = Math.min(8, 1.8 + e.weight * 0.7);
            }
            ctx.stroke();

            const mx = (a.x + b.x) / 2;
            const my = (a.y + b.y) / 2;
            const pillText = `${e.weight} ${e.weight === 1 ? "book" : "books"}`;
            ctx.font = "bold 11px Segoe UI";
            const tw = ctx.measureText(pillText).width + 12;
            ctx.fillStyle = isSelectedEdge ? "#ffd54f" : "#111824";
            ctx.strokeStyle = isSelectedEdge ? "#ffd54f" : "#37474f";
            ctx.lineWidth = 1;
            ctx.beginPath();
            ctx.roundRect(mx - tw / 2, my - 10, tw, 20, 10);
            ctx.fill();
            ctx.stroke();
            ctx.fillStyle = isSelectedEdge ? "#111" : "#f0883e";
            ctx.textAlign = "center";
            ctx.textBaseline = "middle";
            ctx.fillText(pillText, mx, my);
        });

        nodePositions.forEach(n => {
            const isSelected = activeNode === n.id || (activeEdge && (activeEdge.source === n.id || activeEdge.target === n.id));
            const isHovered = hoveredNodeId === n.id;
            const dimmed = (activeNode && activeNode !== n.id) || (activeEdge && activeEdge.source !== n.id && activeEdge.target !== n.id);

            ctx.save();
            if (dimmed) ctx.globalAlpha = 0.42;
            if (isSelected || isHovered) {
                ctx.shadowColor = isSelected ? "#ffd54f" : "#80cbc4";
                ctx.shadowBlur = 16;
            }
            ctx.beginPath();
            ctx.arc(n.x, n.y, n.r, 0, 2 * Math.PI);
            ctx.fillStyle = n.color;
            ctx.fill();
            ctx.lineWidth = isSelected ? 3.5 : 2;
            ctx.strokeStyle = isSelected ? "#ffd54f" : "#e0f2f1";
            ctx.stroke();
            ctx.restore();

            ctx.fillStyle = "#0b0f14";
            ctx.font = "bold 13px Tahoma, Segoe UI";
            ctx.textAlign = "center";
            ctx.textBaseline = "middle";
            const label = n.id.length > 14 ? (n.id.slice(0, 13) + "…") : n.id;
            ctx.fillText(label, n.x, n.y - 6);
            ctx.font = "bold 11.5px Segoe UI";
            ctx.fillStyle = "#111";
            ctx.fillText(`(${n.count})`, n.x, n.y + 10);
        });

        if (edges.length === 0) {
            ctx.fillStyle = "#90a4ae";
            ctx.font = "12px Segoe UI";
            ctx.textAlign = "center";
            const hintMsg = nodePositions.length < 2
                ? "Add 2+ comma-separated concepts to reveal shared book links"
                : "No shared books matched multiple concepts yet";
            ctx.fillText(hintMsg, W / 2, H - 18);
        }

        ctx.restore();
    }

    function distPointToSegment(px, py, x1, y1, x2, y2) {
        const dx = x2 - x1;
        const dy = y2 - y1;
        const lenSq = dx * dx + dy * dy;
        if (lenSq === 0) return Math.hypot(px - x1, py - y1);
        let t = ((px - x1) * dx + (py - y1) * dy) / lenSq;
        t = Math.max(0, Math.min(1, t));
        return Math.hypot(px - (x1 + t * dx), py - (y1 + t * dy));
    }

    function hitTestCanvas(x, y) {
        for (let i = nodePositions.length - 1; i >= 0; i--) {
            const n = nodePositions[i];
            if (Math.hypot(x - n.x, y - n.y) <= n.r + 4) {
                return { kind: "node", node: n };
            }
        }
        let bestEdge = null;
        let bestDist = 11;
        edgeSegments.forEach(seg => {
            const d = distPointToSegment(x, y, seg.n1.x, seg.n1.y, seg.n2.x, seg.n2.y);
            if (d < bestDist) {
                bestDist = d;
                bestEdge = seg;
            }
        });
        if (bestEdge) {
            return { kind: "edge", seg: bestEdge };
        }
        return null;
    }

    function getCanvasCoords(ev) {
        const canvas = document.getElementById("graphCanvas");
        const rect = canvas.getBoundingClientRect();
        return { x: ev.clientX - rect.left, y: ev.clientY - rect.top };
    }

    function showTooltip(hit, x, y) {
        const tip = document.getElementById("graphTooltip");
        if (!tip) return;
        if (!hit) {
            tip.style.display = "none";
            return;
        }
        if (hit.kind === "node") {
            const n = hit.node;
            tip.innerHTML = `<strong>${esc(n.id)}</strong><br>Citations found: <strong>${n.count}</strong><br><span style="color:#80cbc4;">Click to filter citations · Drag to move</span>`;
        } else {
            const e = hit.seg.edge;
            const titles = (e.books || []).map(b => b.title).filter(Boolean).slice(0, 3);
            const sampleHtml = titles.length ? `<br><span style="color:#b0bec5;">${titles.map(esc).join("<br>")}</span>` : "";
            tip.innerHTML = `<strong>${esc(e.source)} ↔ ${esc(e.target)}</strong><br>Shared books: <strong>${e.weight}</strong>${sampleHtml}<br><span style="color:#ffd54f;">Click link to view co-occurrences</span>`;
        }
        tip.style.left = Math.max(8, Math.min(x + 14, 340)) + "px";
        tip.style.top = Math.max(8, y - 12) + "px";
        tip.style.display = "block";
    }

    function selectNode(termId) {
        activeEdge = null;
        activeNode = (activeNode === termId) ? null : (termId || null);
        const sel = document.getElementById("termSelect");
        if (sel) sel.value = activeNode || "all";
        drawConceptGraph(false);
        renderCitations();
    }

    function selectEdge(sourceTerm, targetTerm) {
        const targetKey = edgeKey(sourceTerm, targetTerm);
        const match = (GRAPH_DATA.edges || []).find(e => edgeKey(e.source, e.target) === targetKey);
        if (!match) return;
        if (activeEdge && edgeKey(activeEdge.source, activeEdge.target) === targetKey) {
            activeEdge = null;
        } else {
            activeEdge = match;
            activeNode = null;
            const sel = document.getElementById("termSelect");
            if (sel) sel.value = "all";
        }
        drawConceptGraph(false);
        renderCitations();
    }

    function clearGraphFilter() {
        activeNode = null;
        activeEdge = null;
        const sel = document.getElementById("termSelect");
        if (sel) sel.value = "all";
        drawConceptGraph(false);
        renderCitations();
    }

    function renderKpisAndChips() {
        const kpiEl = document.getElementById("dossierKpiBar");
        if (kpiEl) {
            const modeLabel = String(META.mode || "balanced").toUpperCase();
            const booksCnt = META.matched_books != null ? META.matched_books : new Set(CITATIONS.map(c => c.path || c.title)).size;
            const edgeCnt = (GRAPH_DATA.edges || []).length;
            const timePill = META.elapsed_sec != null ? `<span class="kpi-pill">⏱️ <strong>${esc(META.elapsed_sec)}s</strong> (${esc(modeLabel)})</span>` : "";
            const stopPill = META.cancelled ? `<span class="kpi-pill" style="border-color:#ffb74d; color:#ffd54f;">⏹ Stopped early (partial results)</span>` : "";
            kpiEl.innerHTML = `
                <span class="kpi-pill">📖 Citations: <strong>${CITATIONS.length.toLocaleString()}</strong></span>
                <span class="kpi-pill">📚 Matched Books: <strong>${Number(booksCnt).toLocaleString()}</strong></span>
                <span class="kpi-pill">🔗 Co-occurrence Links: <strong>${edgeCnt}</strong></span>
                ${timePill}
                ${stopPill}
            `;
        }
        const summaryEl = document.getElementById("statsSummary");
        if (summaryEl) {
            summaryEl.innerHTML = (GRAPH_DATA.nodes || []).map((n, idx) => {
                const col = PALETTE[idx % PALETTE.length];
                return `<button type="button" class="concept-chip" data-term="${esc(n.id)}"><span class="chip-dot" style="background:${col};"></span><span>${esc(n.id)}</span><strong>(${n.count})</strong></button>`;
            }).join("");
            summaryEl.querySelectorAll(".concept-chip").forEach(btn => {
                btn.addEventListener("click", () => selectNode(btn.getAttribute("data-term")));
            });
        }
    }

    function copyDossierText() {
        const list = getVisibleDossierCitations();
        const lines = list.map((c, idx) => `${idx + 1}. [${c.term}] ${c.title} (Page: ${c.page})\n"${c.snippet}"\n`);
        copyTextSafe(lines.join("\n")).then(() => {
            if (typeof alert === "function") alert(`Copied ${list.length} citations to clipboard!`);
        });
    }

    function downloadDossierWord() {
        const list = getVisibleDossierCitations();
        const itemsHtml = list.map((c, idx) => `<p dir="auto"><strong>${idx + 1}. [${esc(c.term)}] ${esc(c.title)}</strong> (Page: ${esc(c.page)})<br>${esc(c.snippet)}</p><hr>`).join("");
        const docHtml = '<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40"><head><meta charset="utf-8"></head><body><h2>Conceptual Concordance & Research Citations</h2>' + itemsHtml + '</body></html>';
        const blob = new Blob(["\ufeff", docHtml], { type: "application/msword;charset=utf-8" });
        const a = document.createElement("a");
        a.href = URL.createObjectURL(blob);
        a.download = "Concordance_Citations_Dr_Farooq.doc";
        a.click();
    }

    function saveGraphPng() {
        const canvas = document.getElementById("graphCanvas");
        if (!canvas || !canvas.toDataURL) return;
        const a = document.createElement("a");
        a.href = canvas.toDataURL("image/png");
        a.download = "Knowledge_Graph_Dr_Farooq.png";
        a.click();
    }

    function renderAll() {
        renderKpisAndChips();
        drawConceptGraph(true);
        renderCitations();
    }

    function bindEvents() {
        const sel = document.getElementById("termSelect");
        if (sel) {
            sel.innerHTML = `<option value="all">All Concepts (${CITATIONS.length})</option>`;
            (GRAPH_DATA.nodes || []).forEach(n => {
                const opt = document.createElement("option");
                opt.value = n.id;
                opt.textContent = `${n.id} (${n.count})`;
                sel.appendChild(opt);
            });
            sel.addEventListener("change", () => {
                activeEdge = null;
                activeNode = sel.value === "all" ? null : sel.value;
                drawConceptGraph(false);
                renderCitations();
            });
        }

        const localFilter = document.getElementById("localFilter");
        if (localFilter) localFilter.addEventListener("input", renderCitations);

        const clearBtn = document.getElementById("clearGraphFilterBtn");
        if (clearBtn) clearBtn.addEventListener("click", clearGraphFilter);

        const resetBtn = document.getElementById("btnResetLayout");
        if (resetBtn) resetBtn.addEventListener("click", () => {
            activeNode = null;
            activeEdge = null;
            if (sel) sel.value = "all";
            drawConceptGraph(true);
            renderCitations();
        });

        const pngBtn = document.getElementById("btnSaveGraphPng");
        if (pngBtn) pngBtn.addEventListener("click", saveGraphPng);

        const printBtn = document.getElementById("btnPrintDossier");
        if (printBtn) printBtn.addEventListener("click", () => window.print());

        const copyBtn = document.getElementById("btnCopyDossier");
        if (copyBtn) copyBtn.addEventListener("click", copyDossierText);

        const wordBtn = document.getElementById("btnDownloadWord");
        if (wordBtn) wordBtn.addEventListener("click", downloadDossierWord);

        const canvas = document.getElementById("graphCanvas");
        if (canvas && canvas.addEventListener) {
            canvas.addEventListener("pointerdown", (ev) => {
                const pt = getCanvasCoords(ev);
                const hit = hitTestCanvas(pt.x, pt.y);
                if (hit && hit.kind === "node") {
                    dragState = { node: hit.node, startX: pt.x, startY: pt.y, moved: false };
                    canvas.style.cursor = "grabbing";
                }
            });
            canvas.addEventListener("pointermove", (ev) => {
                const pt = getCanvasCoords(ev);
                if (dragState) {
                    const distMoved = Math.hypot(pt.x - dragState.startX, pt.y - dragState.startY);
                    if (distMoved > 4) dragState.moved = true;
                    dragState.node.x = pt.x;
                    dragState.node.y = pt.y;
                    drawConceptGraph(false);
                    showTooltip(null, 0, 0);
                    return;
                }
                const hit = hitTestCanvas(pt.x, pt.y);
                hoveredNodeId = hit && hit.kind === "node" ? hit.node.id : null;
                hoveredEdgeKey = hit && hit.kind === "edge" ? hit.seg.key : null;
                canvas.style.cursor = hit ? (hit.kind === "node" ? "grab" : "pointer") : "default";
                drawConceptGraph(false);
                showTooltip(hit, pt.x, pt.y);
            });
            canvas.addEventListener("pointerup", (ev) => {
                const pt = getCanvasCoords(ev);
                if (dragState) {
                    const wasDragged = dragState.moved;
                    const clickedNode = dragState.node;
                    dragState = null;
                    canvas.style.cursor = "grab";
                    if (!wasDragged) {
                        selectNode(clickedNode.id);
                    }
                    return;
                }
                const hit = hitTestCanvas(pt.x, pt.y);
                if (hit && hit.kind === "node") {
                    selectNode(hit.node.id);
                } else if (hit && hit.kind === "edge") {
                    selectEdge(hit.seg.edge.source, hit.seg.edge.target);
                }
            });
            canvas.addEventListener("pointerleave", () => {
                dragState = null;
                hoveredNodeId = null;
                hoveredEdgeKey = null;
                canvas.style.cursor = "default";
                showTooltip(null, 0, 0);
                drawConceptGraph(false);
            });
        }

        if (typeof window !== "undefined" && window.addEventListener) {
            window.addEventListener("resize", () => drawConceptGraph(false));
        }
        renderAll();
    }

    if (typeof window !== "undefined") {
        window.renderCitations = renderCitations;
        window.copyDossierText = copyDossierText;
        window.downloadDossierWord = downloadDossierWord;
        window.__DOSSIER_TEST_API__ = {
            getVisibleCitations: getVisibleDossierCitations,
            selectNode: selectNode,
            selectEdge: selectEdge,
            clearGraphFilter: clearGraphFilter,
            renderAll: renderAll,
            getState: () => ({ activeNode, activeEdge, nodes: GRAPH_DATA.nodes || [], edges: GRAPH_DATA.edges || [] }),
        };
    }

    if (typeof document !== "undefined") {
        if (document.readyState === "loading") {
            document.addEventListener("DOMContentLoaded", bindEvents);
        } else {
            bindEvents();
        }
    }
})();
"""

CONCORDANCE_MODAL_SCRIPT = r"""
(function () {
    let concTerms = [];
    let concMode = "balanced";
    let concPollTimer = null;

    function parseTermList(raw) {
        const out = [];
        const seen = new Set();
        String(raw || "").split(/[,،]+/).forEach(part => {
            const clean = part.trim();
            if (clean && !seen.has(clean.toLowerCase())) {
                seen.add(clean.toLowerCase());
                out.push(clean);
            }
        });
        return out;
    }

    function qsa(sel, root) {
        const scope = root || (typeof document !== "undefined" ? document : null);
        if (scope && typeof scope.querySelectorAll === "function") {
            return Array.from(scope.querySelectorAll(sel));
        }
        return [];
    }

    function escHtml(s) {
        return String(s || "")
            .replace(/&/g, "&amp;")
            .replace(/</g, "&lt;")
            .replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;")
            .replace(/'/g, "&#39;");
    }

    function escapeRx(s) {
        return String(s || "").replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    }

    function renderConcChips() {
        const box = document.getElementById("concTermChips");
        const hint = document.getElementById("concHintText");
        if (!box) return;
        if (concTerms.length === 0) {
            box.innerHTML = '<span style="font-size:12px; color:#78909c;">No concept chips added yet — type above &amp; press Enter, or pick a starter set below.</span>';
        } else {
            box.innerHTML = concTerms.map((t, idx) =>
                `<span class="conc-chip"><span>${escHtml(t)}</span><button type="button" class="conc-chip-rm" data-idx="${idx}" title="Remove">×</button></span>`
            ).join("");
            qsa(".conc-chip-rm", box).forEach(btn => {
                btn.addEventListener("click", () => {
                    const i = parseInt(btn.getAttribute("data-idx"), 10);
                    if (!isNaN(i)) concTerms.splice(i, 1);
                    renderConcChips();
                });
            });
        }
        if (hint) {
            if (concTerms.length >= 2) {
                hint.innerText = `✨ Ready to map ${concTerms.length} concepts and discover books connecting them.`;
                hint.style.color = "#80cbc4";
            } else {
                hint.innerText = "💡 Tip: Add 2+ comma-separated concepts to draw links between ideas across your books.";
                hint.style.color = "#ffd54f";
            }
        }
    }

    function commitConcInput() {
        const inp = document.getElementById("concTermsInput");
        if (!inp) return;
        const added = parseTermList(inp.value);
        if (added.length > 0) {
            const seen = new Set(concTerms.map(t => t.toLowerCase()));
            added.forEach(t => {
                if (!seen.has(t.toLowerCase())) {
                    seen.add(t.toLowerCase());
                    concTerms.push(t);
                }
            });
            inp.value = "";
            renderConcChips();
        }
    }

    function updateScopeUi() {
        const scopeSel = document.getElementById("concScopeSelect");
        const filterRow = document.getElementById("concFilterRow");
        const infoEl = document.getElementById("concScopeSummary");
        const totalAll = (window.LIBRARY_BOOKS || []).length;
        const visList = (typeof filteredBooks !== "undefined" && Array.isArray(filteredBooks)) ? filteredBooks : (window.LIBRARY_BOOKS || []);
        const scope = scopeSel ? scopeSel.value : "all";
        if (filterRow) {
            filterRow.style.display = (scope === "folder") ? "block" : "none";
        }
        if (infoEl) {
            if (scope === "filtered") {
                const capNote = visList.length > 400 ? " (bridge scans first 400 matching files)" : "";
                infoEl.innerText = `Scope: ${visList.length.toLocaleString()} currently filtered book(s)${capNote}`;
            } else if (scope === "folder") {
                const kw = (document.getElementById("concFilterInput")?.value || "").trim();
                infoEl.innerText = kw ? `Scope: Books matching "${kw}"` : "Scope: Enter folder or title keyword above";
            } else {
                infoEl.innerText = `Scope: Entire archive (${totalAll.toLocaleString()} indexed files)`;
            }
        }
    }

    function setConcMode(mode) {
        concMode = (mode === "fast" || mode === "balanced" || mode === "deep") ? mode : "balanced";
        qsa(".conc-mode-card").forEach(card => {
            card.classList.toggle("active", card.getAttribute("data-mode") === concMode);
        });
        const ocrWrap = document.getElementById("concOcrWrap");
        if (ocrWrap) {
            ocrWrap.style.display = (concMode === "fast") ? "none" : "flex";
        }
    }

    function getScopedBookCount() {
        const scope = document.getElementById("concScopeSelect")?.value || "all";
        const all = window.LIBRARY_BOOKS || [];
        const visList = (typeof filteredBooks !== "undefined" && Array.isArray(filteredBooks)) ? filteredBooks : all;
        if (scope === "filtered") return visList.length;
        return all.length;
    }

    function setConcBusy(isBusy) {
        const runBtn = document.getElementById("concRunBtn");
        const stopBtn = document.getElementById("concStopBtn");
        const progWrap = document.getElementById("concProgressWrap");
        if (runBtn) runBtn.disabled = isBusy;
        if (stopBtn) stopBtn.style.display = isBusy ? "inline-flex" : "none";
        if (progWrap) progWrap.style.display = isBusy ? "block" : "none";
    }

    function stopConcPolling() {
        if (concPollTimer) {
            clearInterval(concPollTimer);
            concPollTimer = null;
        }
    }

    function buildOfflineInstantDossier(terms, booksSubset) {
        const tStart = performance.now();
        const combinedRx = new RegExp(terms.map(escapeRx).join("|"), "i");
        const termPatterns = terms.map(t => ({ term: t, rx: new RegExp(escapeRx(t), "gi") }));
        const termCounts = {};
        terms.forEach(t => { termCounts[t] = 0; });
        const coOcc = {};
        const edgeBooks = {};
        const records = [];
        const matchedBookSet = new Set();

        for (let i = 0; i < booksSubset.length; i++) {
            const b = booksSubset[i];
            const hay = [b.t || "", b.f || "", b.tg || "", b.nt || "", b.sn || ""].filter(Boolean).join(" — ");
            if (!hay || !combinedRx.test(hay)) continue;
            const foundInBook = new Set();
            termPatterns.forEach(({ term, rx }) => {
                rx.lastIndex = 0;
                let match;
                let hitsForTerm = 0;
                while ((match = rx.exec(hay)) !== null) {
                    hitsForTerm++;
                    if (hitsForTerm <= 2 && records.length < 1800) {
                        const s = Math.max(0, match.index - 140);
                        const e = Math.min(hay.length, match.index + match[0].length + 140);
                        const snip = (s > 0 ? "..." : "") + hay.slice(s, e) + (e < hay.length ? "..." : "");
                        records.push({
                            term: term,
                            title: b.t || "Untitled",
                            folder: b.f || "Root",
                            date: b.dt || "",
                            path: b.p || "",
                            url: b.u || "",
                            page: "Metadata",
                            mode: "metadata",
                            snippet: snip,
                        });
                    }
                    if (match[0].length === 0) break;
                }
                if (hitsForTerm > 0) {
                    termCounts[term] += hitsForTerm;
                    foundInBook.add(term);
                }
            });
            if (foundInBook.size > 0) {
                matchedBookSet.add(b.p || b.t || String(i));
                const sorted = [...foundInBook].sort();
                for (let x = 0; x < sorted.length; x++) {
                    for (let y = x + 1; y < sorted.length; y++) {
                        const k = sorted[x] + "\u0000" + sorted[y];
                        coOcc[k] = (coOcc[k] || 0) + 1;
                        if (!edgeBooks[k]) edgeBooks[k] = [];
                        if (edgeBooks[k].length < 25) edgeBooks[k].push({ title: b.t || "Untitled", path: b.p || "" });
                    }
                }
            }
        }

        const nodes = terms.map(t => ({ id: t, count: termCounts[t] || 0 }));
        const edges = Object.keys(coOcc).map(k => {
            const parts = k.split("\u0000");
            return { source: parts[0], target: parts[1], weight: coOcc[k], books: edgeBooks[k] || [] };
        });

        const payload = {
            graph: { nodes, edges },
            citations: records,
            meta: {
                mode: "fast (offline)",
                matched_books: matchedBookSet.size,
                docs_scanned: booksSubset.length,
                docs_total: booksSubset.length,
                elapsed_sec: Number(((performance.now() - tStart) / 1000).toFixed(2)),
                cancelled: false,
            },
        };

        const safeDataJson = JSON.stringify(payload).replace(/<\/script/gi, "<\\/script");
        const cssText = (typeof DOSSIER_RUNTIME_CSS !== "undefined") ? DOSSIER_RUNTIME_CSS : "";
        const jsText = (typeof DOSSIER_RUNTIME_JS !== "undefined") ? DOSSIER_RUNTIME_JS : "";
        const docHtml = [
            '<!DOCTYPE html>',
            '<html lang="en"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1.0">',
            '<title>Conceptual Concordance &amp; Knowledge Graph — Instant Dossier</title>',
            '<style>' + cssText + '</style></head><body>',
            '<div class="header">',
            '<h1>🧠 Conceptual Concordance &amp; Interactive Knowledge Graph</h1>',
            '<div class="gift">✨ A Loving Gift from <strong>Dr. Farooq Hussain Shah</strong> &amp; <strong>Gemini</strong> to All Students &amp; Scholars ✨</div>',
            '<div id="dossierKpiBar" class="kpi-bar"></div>',
            '<div class="header-actions">',
            '<button id="btnPrintDossier" type="button" class="action-btn" style="background:#00897b;">🖨️ Print / Save PDF</button>',
            '<button id="btnCopyDossier" type="button" class="action-btn" style="background:#1565c0;">📋 Copy Visible Citations</button>',
            '<button id="btnDownloadWord" type="button" class="action-btn" style="background:#4527a0;">📘 Download MS Word (.doc)</button>',
            '</div></div>',
            '<div class="layout">',
            '<div class="panel"><div class="panel-top"><h2>🕸️ Interactive Concept Web</h2><div style="display:flex; gap:6px;">',
            '<button id="btnResetLayout" type="button" class="mini-btn">🔄 Reset Layout</button>',
            '<button id="btnSaveGraphPng" type="button" class="mini-btn">🖼️ Save PNG</button></div></div>',
            '<div class="graph-stage"><canvas id="graphCanvas" width="560" height="420"></canvas><div id="graphTooltip" class="graph-tooltip"></div></div>',
            '<div class="graph-hint">💡 <strong>Tip:</strong> Click nodes or connecting lines to filter citations.</div>',
            '<div id="statsSummary" class="concept-chips"></div></div>',
            '<div class="panel"><div class="panel-top"><h2>📖 Contextual Citations</h2><span id="citationsCountLabel" style="font-size:12.5px; color:#8b949e;"></span></div>',
            '<div class="filter-bar"><select id="termSelect"><option value="all">All Concepts</option></select>',
            '<input type="text" id="localFilter" placeholder="Filter inside citations or book titles..." style="flex:1; min-width:200px;"></div>',
            '<div id="activeFilterBar" class="active-filter-bar"><span id="activeFilterText"></span><button id="clearGraphFilterBtn" type="button" class="mini-btn">✕ Clear Filter</button></div>',
            '<div id="citationsList"></div></div></div>',
            '<script>window.DOSSIER_DATA = ' + safeDataJson + ';<' + '/script>',
            '<script>' + jsText + '<' + '/script>',
            '</body></html>',
        ].join("\n");

        const blob = new Blob([docHtml], { type: "text/html;charset=utf-8" });
        const url = URL.createObjectURL(blob);
        const win = window.open(url, "_blank");
        if (!win) {
            const a = document.createElement("a");
            a.href = url;
            a.download = "Conceptual_Research_Dossier.html";
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
        }
        return records.length;
    }

    function closeConcordanceModal() {
        stopConcPolling();
        setConcBusy(false);
        const m = document.getElementById("concordanceModal");
        if (m) m.classList.remove("open");
    }

    function openConcordanceModal() {
        const m = document.getElementById("concordanceModal");
        if (!m) return;
        const statusEl = document.getElementById("concStatusMsg");
        if (statusEl) statusEl.innerText = "";
        setConcBusy(false);

        const scopeSel = document.getElementById("concScopeSelect");
        const all = window.LIBRARY_BOOKS || [];
        const visList = (typeof filteredBooks !== "undefined" && Array.isArray(filteredBooks)) ? filteredBooks : all;
        if (scopeSel) {
            const filtOpt = scopeSel.querySelector('option[value="filtered"]');
            const allOpt = scopeSel.querySelector('option[value="all"]');
            if (filtOpt) filtOpt.textContent = `🎯 Current Filtered View (${visList.length.toLocaleString()} books)`;
            if (allOpt) allOpt.textContent = `🌐 Entire Active Library (${all.length.toLocaleString()} files)`;
            if (visList.length > 0 && visList.length < all.length) {
                scopeSel.value = "filtered";
            } else {
                scopeSel.value = "all";
            }
        }
        updateScopeUi();

        const scopedCount = getScopedBookCount();
        setConcMode(scopedCount > 150 ? "fast" : "balanced");
        renderConcChips();

        m.classList.add("open");
        setTimeout(() => {
            const inp = document.getElementById("concTermsInput");
            if (inp) inp.focus();
        }, 60);
    }

    function submitWebConcordance() {
        commitConcInput();
        const statusEl = document.getElementById("concStatusMsg");
        if (concTerms.length === 0) {
            if (statusEl) statusEl.innerText = "⚠️ Step 1: Please enter or pick at least one concept or thinker.";
            return;
        }
        const termsCsv = concTerms.join(", ");
        const scope = document.getElementById("concScopeSelect")?.value || "all";
        const filterKw = (scope === "folder") ? (document.getElementById("concFilterInput")?.value || "").trim() : "";
        const all = window.LIBRARY_BOOKS || [];
        const visList = (typeof filteredBooks !== "undefined" && Array.isArray(filteredBooks)) ? filteredBooks : all;
        let scopedPaths = null;
        let offlineSubset = all;
        if (scope === "filtered") {
            offlineSubset = visList;
            scopedPaths = visList.slice(0, 400).map(b => b.p).filter(Boolean);
        } else if (scope === "folder" && filterKw) {
            const kwLow = filterKw.toLowerCase();
            offlineSubset = all.filter(b => `${b.p || ""} ${b.t || ""} ${b.f || ""}`.toLowerCase().includes(kwLow));
        }

        const liveOcr = document.getElementById("concLiveOcrCb")?.checked ? "1" : "0";
        const progFill = document.getElementById("concProgressFill");
        const progText = document.getElementById("concProgressText");

        stopConcPolling();
        setConcBusy(true);
        if (progFill) progFill.style.width = "12%";
        if (progText) progText.innerText = concMode === "fast" ? "⚡ Running instant concordance..." : "Starting concordance scan...";
        if (statusEl) statusEl.innerText = concMode === "fast" ? "⚡ Mapping concepts instantly..." : "⏳ Scanning texts & compiling Knowledge Graph...";

        if (concMode === "fast") {
            callLocalBridge("run_concordance", {
                terms: termsCsv,
                filter: filterKw,
                mode: "fast",
                live_ocr: "0",
                paths: scopedPaths || [],
                async: "0",
            }, "POST", { timeoutMs: 8000 }).then(res => {
                setConcBusy(false);
                if (res && res.status === "ok") {
                    if (statusEl) statusEl.innerText = `✅ Found ${res.count} citations in <1s! Opening Dossier...`;
                    setTimeout(closeConcordanceModal, 800);
                } else {
                    const offlineCount = buildOfflineInstantDossier(concTerms, offlineSubset);
                    if (statusEl) statusEl.innerText = `✅ Instant Offline Dossier opened (${offlineCount} citations)!`;
                    setTimeout(closeConcordanceModal, 800);
                }
            }).catch(() => {
                setConcBusy(false);
                const offlineCount = buildOfflineInstantDossier(concTerms, offlineSubset);
                if (statusEl) statusEl.innerText = `⚡ Offline Instant Dossier ready (${offlineCount} citations)!`;
                setTimeout(closeConcordanceModal, 800);
            });
            return;
        }

        const payload = {
            terms: termsCsv,
            filter: filterKw,
            live_ocr: liveOcr,
            mode: concMode,
            max_pages: concMode === "balanced" ? 40 : 0,
            paths: scopedPaths || [],
            async: "1",
        };

        callLocalBridge("run_concordance", payload, "POST", { timeoutMs: 12000 }).then(startRes => {
            if (!startRes || startRes.error) {
                setConcBusy(false);
                if (statusEl) statusEl.innerText = "❌ " + (startRes?.message || startRes?.error || "Could not start scan.");
                return;
            }
            const jobId = startRes.job_id;
            concPollTimer = setInterval(() => {
                callLocalBridge("concordance_status", {}, "GET", { timeoutMs: 2500 }).then(st => {
                    if (!st || (jobId && st.job_id && st.job_id !== jobId)) return;
                    const tot = Math.max(1, st.total || 0);
                    const proc = Math.max(0, st.processed || 0);
                    const pct = st.total > 0 ? Math.min(100, Math.round((proc / tot) * 100)) : 25;
                    if (progFill) progFill.style.width = pct + "%";
                    if (progText) {
                        progText.innerText = st.total > 0
                            ? `${proc} / ${st.total} books · ${st.current_title || ""}`
                            : (st.current_title || "Working...");
                    }
                    if (!st.running) {
                        stopConcPolling();
                        setConcBusy(false);
                        if (st.status === "done") {
                            if (statusEl) statusEl.innerText = `✅ Found ${st.count} citations! Opening Knowledge Graph Dossier...`;
                            setTimeout(closeConcordanceModal, 900);
                        } else if (st.status === "cancelled") {
                            if (statusEl) statusEl.innerText = `⏹ Stopped early — compiled ${st.count} partial citations.`;
                        } else {
                            if (statusEl) statusEl.innerText = "❌ " + (st.error || "Concordance finished with an error.");
                        }
                    }
                }).catch(() => {});
            }, 300);
        }).catch(() => {
            setConcBusy(false);
            if (statusEl) {
                statusEl.innerHTML = '⚠️ Full-PDF scan needs the desktop Studio Bridge running. Switch to <strong>⚡ Instant</strong> above to map metadata &amp; notes offline!';
            }
        });
    }

    function bindConcordanceModal() {
        const inp = document.getElementById("concTermsInput");
        if (inp) {
            inp.addEventListener("keydown", (e) => {
                if (e.key === "Enter") {
                    e.preventDefault();
                    if (inp.value.trim()) {
                        commitConcInput();
                    } else {
                        submitWebConcordance();
                    }
                } else if (e.key === "," || e.key === "،") {
                    e.preventDefault();
                    commitConcInput();
                }
            });
        }
        const addBtn = document.getElementById("concAddBtn");
        if (addBtn) addBtn.addEventListener("click", commitConcInput);

        const clearBtn = document.getElementById("concClearTermsBtn");
        if (clearBtn) clearBtn.addEventListener("click", () => {
            concTerms = [];
            if (inp) inp.value = "";
            renderConcChips();
        });

        qsa(".conc-preset-btn").forEach(btn => {
            btn.addEventListener("click", () => {
                const raw = btn.getAttribute("data-preset") || "";
                concTerms = parseTermList(raw);
                if (inp) inp.value = "";
                renderConcChips();
            });
        });

        qsa(".conc-mode-card").forEach(card => {
            card.addEventListener("click", () => setConcMode(card.getAttribute("data-mode")));
        });

        const scopeSel = document.getElementById("concScopeSelect");
        if (scopeSel) scopeSel.addEventListener("change", updateScopeUi);

        const filterInp = document.getElementById("concFilterInput");
        if (filterInp) filterInp.addEventListener("input", updateScopeUi);

        const stopBtn = document.getElementById("concStopBtn");
        if (stopBtn) stopBtn.addEventListener("click", () => {
            const progText = document.getElementById("concProgressText");
            if (progText) progText.innerText = "Stopping scan cleanly...";
            callLocalBridge("cancel_concordance", {}, "POST", { timeoutMs: 2500 }).catch(() => {});
        });

        const runBtn = document.getElementById("concRunBtn");
        if (runBtn) runBtn.addEventListener("click", submitWebConcordance);

        qsa("[data-close-conc]").forEach(el => {
            el.addEventListener("click", closeConcordanceModal);
        });
    }

    window.openConcordanceModal = openConcordanceModal;
    window.closeConcordanceModal = closeConcordanceModal;
    window.submitWebConcordance = submitWebConcordance;

    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", bindConcordanceModal);
    } else {
        bindConcordanceModal();
    }
})();
"""


def generate_html_interface(db):
    seen_hashes = {}
    items_list = []
    online_roots = get_all_drives()
    online_drives_win = {os.path.splitdrive(d)[0].upper() for d in online_roots} if sys.platform == "win32" else None
    drive_label_cache = {}

    for full_path, info in db.items():
        if not isinstance(info, dict):
            continue
        f_hash = info.get("hash")
        is_dup = False
        if f_hash:
            if f_hash in seen_hashes:
                is_dup = True
            else:
                seen_hashes[f_hash] = full_path

        ext = Path(full_path).suffix.lower()
        ftype = SUPPORTED_EXTS.get(ext, info.get("type", "pdf"))
        raw_path = str(info.get("path", full_path))
        if online_drives_win is not None:
            drv = os.path.splitdrive(raw_path)[0].upper()
            is_online = 1 if (drv and drv in online_drives_win) else 0
        else:
            is_online = 1 if is_path_online(raw_path, online_roots) else 0

        drv_label = info.get("drive_label")
        if not drv_label:
            cache_key = os.path.splitdrive(raw_path)[0].upper() if sys.platform == "win32" else str(Path(raw_path).parts[:3])
            drv_label = drive_label_cache.get(cache_key)
            if not drv_label:
                drv_label = get_drive_label(raw_path) or "Local"
                drive_label_cache[cache_key] = drv_label

        try:
            mtime = float(info.get("mtime") or 0)
        except (TypeError, ValueError):
            mtime = 0.0
        yr, mo, full_date = format_timestamp_parts(mtime)

        try:
            pages_val = int(info.get("pages") or 0)
        except (TypeError, ValueError):
            pages_val = 0
        try:
            size_val = round(float(info.get("size_mb") or 0), 2)
        except (TypeError, ValueError):
            size_val = 0.0

        thumb_val = sanitize_thumb_value(info.get("thumb", ""), ftype, ext)

        items_list.append(
            {
                "id": len(items_list),
                "t": str(info.get("title", "Untitled")),
                "p": raw_path,
                "e": ext,
                "u": path_to_file_uri(raw_path),
                "f": str(info.get("folder", "Root")),
                "dl": str(drv_label),
                "on": is_online,
                "mt": mtime,
                "yr": yr,
                "mo": mo,
                "dt": full_date,
                "tp": str(ftype),
                "pg": pages_val,
                "s": size_val,
                "d": 1 if is_dup else 0,
                "sn": str(info.get("snippet", "")),
                "nt": str(info.get("note", "")),
                "tg": str(info.get("tag", "")),
                "img": thumb_val,
            }
        )

    with HTML_BUILD_LOCK:
        out_dir = get_active_output_dir()
        out_dir.mkdir(parents=True, exist_ok=True)
        for old_f in out_dir.glob("library_data_*.js"):
            try:
                old_f.unlink()
            except Exception:
                pass

        build_ts = int(time.time())
        db_sig = f"{Path(DB_FILE).name}::{len(items_list)}"
        script_tags = []
        for chunk_idx in range(0, max(1, len(items_list)), CHUNK_SIZE):
            part_num = (chunk_idx // CHUNK_SIZE) + 1
            chunk_name = f"library_data_{part_num}.js"
            chunk_path = out_dir / chunk_name
            chunk_slice = items_list[chunk_idx : chunk_idx + CHUNK_SIZE]
            with chunk_path.open("w", encoding="utf-8") as js_f:
                js_f.write("window.LIBRARY_BOOKS = (window.LIBRARY_BOOKS || []).concat(")
                json.dump(chunk_slice, js_f, ensure_ascii=False, separators=(",", ":"))
                js_f.write(");")
            script_tags.append(f'<script src="{chunk_name}?v={build_ts}"></script>')

        scripts_block = "\n".join(script_tags)

    author_photo = get_embedded_author_photo()
    avatar_html = (
        f'<img src="{author_photo}" alt="Dr. Farooq Hussain Shah" '
        f'style="width:48px; height:48px; border-radius:50%; object-fit:cover; '
        f'border:2px solid #ffd54f; background:#fff; margin-right:10px;">'
        if author_photo else ""
    )

    html_content = f"""<!DOCTYPE html>
<html lang="en" dir="ltr">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
{get_studio_html_marker()}
<meta name="studio-db-sig" content="{html.escape(db_sig, quote=True)}">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'unsafe-inline' file: blob:; style-src 'unsafe-inline'; img-src file: data: blob:; media-src file: blob:; frame-src file: blob:; connect-src http://127.0.0.1:{LOCAL_PORT}; base-uri 'none'; form-action 'none';">
<title>Dr. Farooq Hussain Shah — Digital Research Archive & Book Reader Studio</title>
<style>
    * {{ box-sizing: border-box; }}
    body {{ font-family: 'Segoe UI', Tahoma, 'Jameel Noori Nastaleeq', sans-serif; background: #0c0e12; color: #e4e6eb; margin: 0; padding: 0; overflow-x: hidden; }}
    
    .header {{ padding: 14px 20px; background: #15181e; border-bottom: 1px solid #2a2f3a; position: sticky; top: 0; z-index: 100; box-shadow: 0 4px 20px rgba(0,0,0,0.6); }}
    .top-bar {{ display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; margin-bottom: 10px; }}
    h2 {{ margin: 0; color: #4db6ac; font-size: 20px; }}
    .gift-banner {{ display: flex; align-items: center; font-size: 13.5px; color: #ffd54f; background: rgba(255, 213, 79, 0.08); border: 1px solid rgba(255, 213, 79, 0.28); padding: 4px 14px; border-radius: 30px; }}
    
    .guide-bar {{ background: #1c222b; border: 1px solid #2e3846; border-radius: 8px; padding: 6px 14px; font-size: 13px; color: #b0bec5; margin-bottom: 10px; display: flex; justify-content: space-between; flex-wrap: wrap; gap: 10px; }}
    .guide-bar span strong {{ color: #80cbc4; }}

    .controls {{ display: flex; gap: 8px; flex-wrap: wrap; align-items: center; }}
    input#search, select {{ padding: 7px 12px; font-size: 13.5px; border-radius: 18px; border: 1px solid #373e4c; outline: none; background: #20242d; color: #fff; font-family: inherit; }}
    input#search {{ flex: 1; min-width: 220px; }}
    select {{ max-width: 185px; }}
    button {{ padding: 7px 12px; border-radius: 18px; border: none; cursor: pointer; font-family: inherit; font-size: 13px; background: #262b36; color: #e0e0e0; transition: background 0.18s ease, transform 0.14s ease, box-shadow 0.18s ease; display: inline-flex; align-items: center; justify-content: center; gap: 5px; }}
    button:hover {{ background: #343b4a; transform: translateY(-1px); box-shadow: 0 3px 10px rgba(0,0,0,0.35); }}
    button:active {{ transform: translateY(0); }}
    button.active {{ background: #00897b; color: #fff; font-weight: bold; }}
    button.multi-active {{ background: #d84315; color: #fff; font-weight: bold; }}
    button.bib-btn {{ background: #1565c0; color: #fff; font-weight: bold; }}
    button.bib-btn:hover {{ background: #0d47a1; }}
    button:disabled {{ opacity: 0.35; cursor: not-allowed; }}

    .workspace {{ display: flex; align-items: flex-start; padding: 18px; gap: 18px; }}
    .main-area {{ flex: 1; min-width: 0; }}

    .inspector {{ width: 340px; background: #15181e; border: 1px solid #2a2f3a; border-radius: 12px; padding: 16px; position: sticky; top: 165px; max-height: calc(100vh - 185px); overflow-y: auto; display: none; box-shadow: 0 8px 25px rgba(0,0,0,0.5); }}
    .inspector.open {{ display: block; }}
    .inspector-header {{ display: flex; justify-content: space-between; align-items: center; border-bottom: 1px solid #2a2f3a; padding-bottom: 8px; margin-bottom: 12px; }}
    .inspector-preview {{ width: 100%; max-height: 250px; object-fit: contain; background: #0c0e12; border-radius: 8px; margin-bottom: 12px; border: 1px solid #252a34; }}
    .insp-title {{ font-size: 16px; font-weight: bold; color: #fff; margin-bottom: 8px; line-height: 1.45; direction: auto; }}
    .insp-row {{ font-size: 13px; color: #b0bec5; margin-bottom: 6px; word-break: break-all; }}
    .insp-row strong {{ color: #4db6ac; }}
    .insp-snippet {{ background: #1d222b; padding: 10px; border-radius: 8px; font-size: 13px; color: #cfd8dc; margin: 10px 0; line-height: 1.6; max-height: 130px; overflow-y: auto; border-left: 3px solid #00897b; white-space: pre-wrap; direction: auto; }}
    .insp-actions {{ display: flex; flex-direction: column; gap: 7px; margin-top: 12px; }}
    .btn-primary {{ background: #00897b; color: white; text-align: center; text-decoration: none; padding: 8px; border-radius: 8px; font-weight: bold; display: block; }}
    .btn-primary:hover {{ background: #00796b; }}
    .btn-reader {{ background: #6a1b9a; color: white; padding: 8px; border-radius: 8px; font-weight: bold; text-align: center; }}
    .btn-reader:hover {{ background: #4a148c; }}
    .btn-explorer {{ background: #1565c0; color: white; padding: 8px; border-radius: 8px; font-weight: bold; text-align: center; }}
    .btn-explorer:hover {{ background: #0d47a1; }}
    .btn-secondary {{ background: #28303d; color: #fff; padding: 7px; border-radius: 8px; text-align: center; }}
    .btn-danger {{ background: #b71c1c; color: #fff; padding: 7px; border-radius: 8px; text-align: center; }}

    .grid {{ display: grid; grid-template-columns: repeat(auto-fill, minmax(175px, 1fr)); gap: 16px; }}
    .card {{ background: #15181e; border-radius: 10px; overflow: hidden; transition: transform 0.18s ease, border-color 0.18s ease, box-shadow 0.18s ease; border: 2px solid #232732; position: relative; cursor: pointer; user-select: none; }}
    .card:hover {{ transform: translateY(-4px); border-color: #4db6ac; box-shadow: 0 8px 22px rgba(77, 182, 172, 0.2); }}
    .card.active-card {{ border-color: #26a69a; box-shadow: 0 0 15px rgba(38, 166, 154, 0.35); }}
    .card.selected-card {{ border-color: #ff7043; background: #231917; }}
    .card img, .card video {{ width: 100%; height: 220px; object-fit: cover; background: #1d2129; display: block; }}
    
    .video-thumb-wrap {{ position: relative; width: 100%; height: 220px; background: #0d1117; }}
    .video-play-icon {{ position: absolute; top: 50%; left: 50%; transform: translate(-50%, -50%); background: rgba(0,0,0,0.65); color: #fff; width: 44px; height: 44px; border-radius: 50%; display: flex; align-items: center; justify-content: center; font-size: 18px; border: 2px solid #4db6ac; pointer-events: none; }}

    .doc-preview-box {{ width: 100%; height: 220px; background: linear-gradient(145deg, #162436, #0f1722); padding: 34px 12px 12px 12px; display: flex; flex-direction: column; justify-content: space-between; border-bottom: 1px solid #263238; }}
    .doc-preview-box.ppt-box {{ background: linear-gradient(145deg, #331911, #1e0e09); }}
    .doc-preview-box.xls-box {{ background: linear-gradient(145deg, #122b1a, #0a180f); }}
    .doc-preview-box.txt-box {{ background: linear-gradient(145deg, #132a1c, #0d1912); }}
    .doc-preview-box.zip-box {{ background: linear-gradient(145deg, #2b1f18, #1a120e); }}
    .doc-preview-box.exe-box {{ background: linear-gradient(145deg, #171e38, #0e1324); }}
    .doc-preview-text {{ font-size: 12.5px; color: #cfd8dc; line-height: 1.55; overflow: hidden; display: -webkit-box; -webkit-line-clamp: 6; -webkit-box-orient: vertical; direction: auto; }}
    .doc-preview-footer {{ font-size: 11px; color: #80cbc4; font-weight: bold; text-align: right; }}

    .type-badge {{ position: absolute; top: 8px; left: 8px; background: rgba(0,0,0,0.82); color: #80cbc4; padding: 2px 7px; border-radius: 5px; font-size: 10.5px; text-transform: uppercase; border: 1px solid #37474f; z-index: 5; }}
    .dup-badge {{ position: absolute; top: 8px; right: 8px; background: #e53935; color: white; padding: 2px 7px; border-radius: 5px; font-size: 10.5px; z-index: 5; }}
    .offline-badge {{ position: absolute; top: 32px; right: 8px; background: #ff8f00; color: #000; font-weight: bold; padding: 1px 6px; border-radius: 4px; font-size: 10px; z-index: 5; }}
    .select-cb {{ position: absolute; bottom: 84px; right: 8px; width: 19px; height: 19px; accent-color: #ff5722; cursor: pointer; z-index: 10; }}

    .info {{ padding: 10px; }}
    .title {{ font-size: 13.5px; font-weight: bold; height: 38px; overflow: hidden; line-height: 1.38; color: #fff; direction: auto; }}
    .meta {{ font-size: 11.5px; color: #90a4ae; margin-top: 4px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}

    .pagination {{ display: flex; justify-content: center; align-items: center; gap: 10px; margin: 16px 0; font-size: 14px; flex-wrap: wrap; }}
    .page-jump-input {{ width: 70px; padding: 5px 8px; border-radius: 12px; border: 1px solid #373e4c; background: #20242d; color: #fff; text-align: center; }}

    .context-menu {{ position: fixed; background: #1c222b; border: 1px solid #4db6ac; border-radius: 10px; padding: 6px 0; min-width: 220px; z-index: 500; box-shadow: 0 10px 30px rgba(0,0,0,0.85); display: none; }}
    .context-menu.open {{ display: block; }}
    .ctx-item {{ padding: 9px 16px; font-size: 13.5px; color: #e4e6eb; cursor: pointer; display: flex; align-items: center; gap: 8px; }}
    .ctx-item:hover {{ background: #00897b; color: #fff; }}
    .ctx-item.danger:hover {{ background: #c62828; color: #fff; }}
    .ctx-divider {{ height: 1px; background: #2e3846; margin: 4px 0; }}

    .batch-bar {{ position: fixed; bottom: 18px; left: 50%; transform: translateX(-50%); background: #1e242d; border: 1px solid #ff7043; padding: 10px 20px; border-radius: 30px; display: none; align-items: center; gap: 10px; z-index: 200; box-shadow: 0 8px 30px rgba(0,0,0,0.85); flex-wrap: wrap; }}
    .batch-bar.visible {{ display: flex; }}

    .modal-overlay {{ position: fixed; inset: 0; background: rgba(0,0,0,0.85); display: none; justify-content: center; align-items: center; z-index: 300; padding: 16px; }}
    .modal-overlay.open {{ display: flex; }}
    .modal-box {{ background: #181c24; border: 1px solid #374151; border-radius: 14px; width: 92%; max-width: 920px; max-height: 92vh; display: flex; flex-direction: column; overflow: hidden; box-shadow: 0 15px 50px rgba(0,0,0,0.9); }}
    .modal-header {{ padding: 12px 18px; background: #12151b; border-bottom: 1px solid #2a2f3a; display: flex; justify-content: space-between; align-items: center; gap: 10px; }}
    .modal-body {{ padding: 18px; overflow-y: auto; display: flex; gap: 18px; flex-wrap: wrap; }}
    .modal-media {{ flex: 1.3; min-width: 300px; background: #0c0e12; border-radius: 10px; padding: 10px; display: flex; justify-content: center; align-items: center; min-height: 340px; }}
    .modal-details {{ flex: 1; min-width: 260px; }}

/* CLASSIC 3D REALISTIC FLIP-BOOK READER OVERLAY */
    .reader-overlay {{
        position: fixed; inset: 0;
        background: radial-gradient(circle at 50% 45%, #2b2119 0%, #14100d 68%, #090706 100%);
        z-index: 400; display: none; flex-direction: column;
    }}
    .reader-overlay.open {{ display: flex; }}
    .reader-toolbar {{
        background: linear-gradient(180deg, #1f1a15, #16120f);
        border-bottom: 1px solid #3c3328; padding: 8px 14px;
        display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; color: #f5ebd6;
        box-shadow: 0 4px 18px rgba(0,0,0,0.65); z-index: 30;
    }}
    .reader-controls {{ display: flex; gap: 6px; align-items: center; flex-wrap: wrap; }}
    .reader-stage {{
        flex: 1; display: flex; justify-content: center; align-items: center;
        padding: 16px 68px 22px 68px; overflow: hidden; position: relative;
        perspective: 2600px; user-select: none;
    }}

    /* Hardcover Book Shell & Page-Stack Edges */
    .book-viewport {{
        position: relative;
        width: min(94vw, 1280px);
        height: calc(100vh - 102px);
        max-height: 860px;
        display: flex; align-items: stretch; justify-content: center;
        background: linear-gradient(145deg, #4b2e1b 0%, #2d1a0e 50%, #3d2414 100%);
        padding: 10px 14px 14px 14px;
        border-radius: 12px;
        box-shadow:
            0 28px 70px rgba(0,0,0,0.88),
            0 6px 20px rgba(0,0,0,0.65),
            inset 0 0 0 1px rgba(255, 213, 79, 0.22),
            inset 0 0 18px rgba(0,0,0,0.6);
        transform-style: preserve-3d;
        transition: width 0.25s ease;
    }}
    .book-viewport.single-mode {{
        width: min(92vw, 820px);
    }}
    .book-viewport.theme-night-cover {{
        background: linear-gradient(145deg, #1b2029 0%, #0e1116 50%, #161b24 100%);
        box-shadow: 0 28px 70px rgba(0,0,0,0.95), inset 0 0 0 1px rgba(128, 203, 196, 0.2);
    }}

    .book-pages-frame {{
        position: relative; flex: 1; display: flex;
        transform-style: preserve-3d;
        background: #e8dcc4;
        border-radius: 5px;
        box-shadow:
            -5px 3px 0 #d5c7ad, -9px 5px 0 #c2b296,
            5px 3px 0 #d5c7ad, 9px 5px 0 #c2b296,
            0 12px 26px rgba(0,0,0,0.55);
    }}
    .book-viewport.theme-night-cover .book-pages-frame {{
        background: #14171d;
        box-shadow:
            -4px 2px 0 #232833, -7px 4px 0 #181c24,
            4px 2px 0 #232833, 7px 4px 0 #181c24,
            0 12px 26px rgba(0,0,0,0.8);
    }}

    /* Individual Page Half (Left / Right or Single) */
    .book-half {{
        position: relative; flex: 1; height: 100%; overflow-y: auto; overflow-x: auto;
        background: #fbf5e6; color: #2b2118;
        padding: 24px 32px 32px 32px;
        line-height: 1.9; font-size: 19px;
        transform-style: preserve-3d;
        background-image: radial-gradient(rgba(120, 90, 50, 0.04) 1px, transparent 0);
        background-size: 18px 18px;
    }}
    .book-half.pdf-mode.zoomed-mode {{
        display: block; text-align: center; cursor: grab;
    }}
    .book-half.pdf-mode.zoomed-mode:active {{
        cursor: grabbing;
    }}
    .book-half.left-half {{
        border-radius: 4px 0 0 4px;
        box-shadow: inset -28px 0 36px -14px rgba(55, 36, 16, 0.28), inset 10px 0 18px rgba(120, 90, 50, 0.08);
        border-right: 1px solid rgba(90, 65, 38, 0.22);
    }}
    .book-half.right-half {{
        border-radius: 0 4px 4px 0;
        box-shadow: inset 28px 0 36px -14px rgba(55, 36, 16, 0.28), inset -10px 0 18px rgba(120, 90, 50, 0.08);
    }}
    .book-viewport.single-mode .book-half.right-half {{ display: none; }}
    .book-viewport.single-mode .book-half.left-half {{
        border-radius: 5px; border-right: none;
        box-shadow: inset 26px 0 36px -14px rgba(55, 36, 16, 0.26), inset -8px 0 14px rgba(120, 90, 50, 0.08);
    }}
    .book-viewport.single-mode.rtl-book-wrap .book-half.left-half {{
        box-shadow: inset -26px 0 36px -14px rgba(55, 36, 16, 0.26), inset 8px 0 14px rgba(120, 90, 50, 0.08);
    }}

    .book-half.rtl-book {{
        direction: rtl; text-align: right;
        font-family: 'Jameel Noori Nastaleeq', 'Noto Nastaliq Urdu', Tahoma, serif;
    }}
    .book-half.ltr-book {{
        direction: ltr; text-align: left;
        font-family: 'Georgia', 'Times New Roman', serif;
    }}
    .book-half.pdf-mode {{
        padding: 12px 14px 28px 14px;
        display: flex; flex-direction: column; align-items: center; justify-content: center;
    }}
    .book-half.theme-sepia {{ background-color: #f2e5c9; color: #3b2e1e; }}
    .book-half.theme-night {{
        background-color: #171a21; color: #d8dee9;
        background-image: none;
    }}
    .book-half.theme-night.left-half {{
        box-shadow: inset -24px 0 32px -12px rgba(0, 0, 0, 0.65);
        border-right: 1px solid rgba(255,255,255,0.06);
    }}
    .book-half.theme-night.right-half {{
        box-shadow: inset 24px 0 32px -12px rgba(0, 0, 0, 0.65);
    }}

    .page-folio-num {{
        position: sticky; bottom: 0; width: 100%;
        text-align: center; font-size: 12px; opacity: 0.68;
        padding-top: 6px; letter-spacing: 0.5px; pointer-events: none;
    }}

    /* Center Spine Crease (Visible in 2-Page Spread) */
    .book-center-spine {{
        position: absolute; top: 0; bottom: 0; left: 50%; width: 34px;
        transform: translateX(-50%); pointer-events: none; z-index: 12;
        background: linear-gradient(90deg,
            rgba(30,18,8,0) 0%,
            rgba(30,18,8,0.16) 35%,
            rgba(18,10,4,0.42) 50%,
            rgba(30,18,8,0.16) 65%,
            rgba(30,18,8,0) 100%);
    }}
    .book-viewport.single-mode .book-center-spine {{ display: none; }}

    /* Interactive Corner Peel Hints */
    .page-corner-zone {{
        position: absolute; bottom: 0; width: 64px; height: 64px; z-index: 16; cursor: pointer;
    }}
    .page-corner-zone.corner-left {{ left: 0; }}
    .page-corner-zone.corner-right {{ right: 0; }}
    .page-corner-zone::after {{
        content: ""; position: absolute; bottom: 0; width: 0; height: 0;
        transition: width 0.22s ease, height 0.22s ease, opacity 0.22s ease;
        opacity: 0; pointer-events: none;
    }}
    .page-corner-zone.corner-right::after {{
        right: 0;
        background: linear-gradient(315deg, rgba(0,0,0,0.22) 0%, rgba(255,250,238,0.95) 48%, rgba(190,170,135,0.9) 52%, transparent 55%);
        box-shadow: -4px -4px 12px rgba(0,0,0,0.25);
        border-radius: 6px 0 4px 0;
    }}
    .page-corner-zone.corner-left::after {{
        left: 0;
        background: linear-gradient(45deg, rgba(0,0,0,0.22) 0%, rgba(255,250,238,0.95) 48%, rgba(190,170,135,0.9) 52%, transparent 55%);
        box-shadow: 4px -4px 12px rgba(0,0,0,0.25);
        border-radius: 0 6px 0 4px;
    }}
    .page-corner-zone:hover::after {{
        width: 44px; height: 44px; opacity: 1;
    }}

    /* True 3D Two-Sided Turning Leaf (Front + Back Faces) */
    .flip-leaf-3d {{
        position: absolute; top: 0; bottom: 0;
        z-index: 25; pointer-events: none;
        transform-style: preserve-3d;
        will-change: transform;
    }}
    .flip-leaf-3d.origin-left {{
        left: 50%; width: 50%; transform-origin: left center;
    }}
    .flip-leaf-3d.origin-right {{
        left: 0; width: 50%; transform-origin: right center;
    }}
    .book-viewport.single-mode .flip-leaf-3d.origin-left {{
        left: 0; width: 100%; transform-origin: left center;
    }}
    .book-viewport.single-mode .flip-leaf-3d.origin-right {{
        left: 0; width: 100%; transform-origin: right center;
    }}
    .flip-face {{
        position: absolute; inset: 0;
        backface-visibility: hidden; -webkit-backface-visibility: hidden;
        overflow: hidden; background: #fbf5e6; color: #2b2118;
        padding: 24px 32px; line-height: 1.9; font-size: 19px;
    }}
    .flip-face.pdf-mode {{
        padding: 12px 14px; display: flex; flex-direction: column; align-items: center; justify-content: center;
    }}
    .flip-face.theme-sepia {{ background: #f2e5c9; color: #3b2e1e; }}
    .flip-face.theme-night {{ background: #171a21; color: #d8dee9; }}
    .flip-face-back {{
        transform: rotateY(180deg);
    }}
    .flip-face-shade {{
        position: absolute; inset: 0; pointer-events: none; z-index: 5;
        transition: opacity 0.1s linear;
    }}
    @keyframes realFlipRightToLeft {{
        0%   {{ transform: rotateY(0deg); box-shadow: -8px 0 24px rgba(0,0,0,0.22); }}
        45%  {{ transform: rotateY(-88deg); box-shadow: -28px 0 48px rgba(0,0,0,0.48); }}
        100% {{ transform: rotateY(-180deg); box-shadow: 8px 0 24px rgba(0,0,0,0.18); }}
    }}
    @keyframes realFlipLeftToRight {{
        0%   {{ transform: rotateY(0deg); box-shadow: 8px 0 24px rgba(0,0,0,0.22); }}
        45%  {{ transform: rotateY(88deg); box-shadow: 28px 0 48px rgba(0,0,0,0.48); }}
        100% {{ transform: rotateY(180deg); box-shadow: -8px 0 24px rgba(0,0,0,0.18); }}
    }}
    .flip-anim-rtl {{
        animation: realFlipRightToLeft 0.56s cubic-bezier(0.32, 0.72, 0.25, 1) forwards;
    }}
    .flip-anim-ltr {{
        animation: realFlipLeftToRight 0.56s cubic-bezier(0.32, 0.72, 0.25, 1) forwards;
    }}

    .reader-nav-btn {{
        position: absolute; top: 50%; transform: translateY(-50%);
        background: rgba(28, 22, 17, 0.88); color: #ffd54f; border: 1px solid #6b5a45;
        width: 48px; height: 82px; border-radius: 14px; font-size: 24px; z-index: 20;
        box-shadow: 0 6px 18px rgba(0,0,0,0.55);
    }}
    .reader-nav-btn:hover {{ background: #00897b; color: #fff; border-color: #80cbc4; }}
    .reader-nav-left {{ left: 12px; }}
    .reader-nav-right {{ right: 12px; }}

    .selection-stage {{ position: relative; display: inline-block; user-select: none; max-width: 100%; }}
    .selection-stage.select-active {{ cursor: crosshair; }}
    .marquee-rect {{
        position: absolute; border: 2px dashed #ff9800; background: rgba(255, 193, 7, 0.18);
        box-shadow: 0 0 0 9999px rgba(0, 0, 0, 0.35); pointer-events: none; display: none; z-index: 15;
    }}

    /* Reader Citation / Quote Drawer */
    .reader-quote-box {{
        position: fixed; bottom: 16px; left: 50%; transform: translateX(-50%);
        background: #1d222b; border: 1px solid #ffd54f; border-radius: 12px;
        padding: 12px 16px; width: 92%; max-width: 760px; z-index: 450;
        box-shadow: 0 12px 35px rgba(0,0,0,0.9); display: none;
    }}
    .reader-quote-box.open {{ display: block; }}

    .footer {{ text-align: center; margin-top: 35px; padding: 20px; border-top: 1px solid #232732; color: #b0bec5; font-size: 14px; line-height: 1.8; background: #12151b; }}
    .footer strong {{ color: #ffd54f; }}
    .live-sync-bar {{ display: none; justify-content: space-between; align-items: center; gap: 10px; flex-wrap: wrap; background: #102a2e; border: 1px solid #00897b; border-radius: 8px; padding: 7px 14px; margin-bottom: 10px; font-size: 13px; color: #b2dfdb; }}
    .conc-step {{ background: #10141c; border: 1px solid #262e3a; border-radius: 10px; padding: 12px 14px; }}
    .conc-step-title {{ font-size: 13px; font-weight: bold; color: #80cbc4; margin-bottom: 8px; display: flex; justify-content: space-between; align-items: center; gap: 8px; flex-wrap: wrap; }}
    .conc-chips-box {{ display: flex; flex-wrap: wrap; gap: 6px; margin-top: 8px; min-height: 26px; align-items: center; }}
    .conc-chip {{ display: inline-flex; align-items: center; gap: 6px; background: #263238; border: 1px solid #4db6ac; color: #e0f2f1; padding: 3px 10px; border-radius: 999px; font-size: 12.5px; direction: auto; }}
    .conc-chip-rm {{ background: transparent !important; color: #ffd54f !important; padding: 0 3px !important; font-size: 14px !important; line-height: 1; border-radius: 50%; }}
    .conc-presets {{ display: flex; flex-wrap: wrap; gap: 6px; margin-top: 8px; }}
    .conc-preset-btn {{ background: #1c2430; border: 1px solid #303a4a; color: #cfd8dc; font-size: 12px; padding: 4px 10px; border-radius: 999px; }}
    .conc-preset-btn:hover {{ border-color: #b39ddb; color: #fff; }}
    .conc-modes {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 8px; }}
    @media (max-width: 640px) {{ .conc-modes {{ grid-template-columns: 1fr; }} }}
    .conc-mode-card {{ background: #141922; border: 2px solid #2a3240; border-radius: 10px; padding: 9px 10px; text-align: left; cursor: pointer; display: flex; flex-direction: column; gap: 3px; color: #cfd8dc; }}
    .conc-mode-card:hover {{ border-color: #5e35b1; }}
    .conc-mode-card.active {{ border-color: #4db6ac; background: #0f2526; color: #fff; }}
    .conc-mode-card strong {{ font-size: 13px; color: #fff; }}
    .conc-mode-card span {{ font-size: 11.5px; color: #90a4ae; line-height: 1.35; }}
    .conc-progress-wrap {{ display: none; background: #0c1016; border: 1px solid #2b3442; border-radius: 10px; padding: 10px 12px; }}
    .conc-progress-track {{ width: 100%; height: 9px; background: #1c2330; border-radius: 999px; overflow: hidden; margin-bottom: 6px; }}
    .conc-progress-fill {{ width: 0%; height: 100%; background: linear-gradient(90deg, #00897b, #7e57c2); transition: width 0.25s ease; }}
</style>
</head>
<body>

<div class="header">
    <div class="top-bar">
        <h2 id="statsTitle">📚 Digital Research Archive — Loading...</h2>
        <div class="gift-banner">
            {avatar_html}
            <span>✨ A Loving Gift from <strong>Dr. Farooq Hussain Shah</strong> & <strong>Gemini</strong> to All Students & Scholars ✨</span>
        </div>
    </div>
    
    <div class="guide-bar">
        <span>🖱️ <strong>Single Click:</strong> Inspector | <strong>Double Click:</strong> Modal Preview | <strong>Right-Click:</strong> Book Reader, Cut, Delete</span>
        <span>📖 <strong>Classic Book Reader:</strong> 3D Page-Flip, Fit-to-Screen & Zoom, Cite/Save Quotes</span>
    </div>

    <div id="liveSyncBar" class="live-sync-bar">
        <span id="liveSyncText">🔄 Checking active database sync...</span>
        <div style="display:flex; gap:8px; align-items:center;">
            <button id="liveSyncBtn" onclick="syncAndReloadLibrary(false)" style="background:#00897b; color:#fff; font-weight:bold; padding:5px 12px;">🔄 Sync Now &amp; Reload</button>
            <button onclick="document.getElementById('liveSyncBar').style.display='none'" style="background:#2e3846; color:#cfd8dc; padding:4px 10px;">✕</button>
        </div>
    </div>

    <div class="controls">
        <input type="text" id="search" oninput="debouncedFilter()" placeholder="Search title, folder, slides, extension, or ZIP contents...">
        
        <select id="typeFilter" onchange="onTypeChange()">
            <option value="all">All Categories</option>
            <option value="pdf">📕 PDF Books</option>
            <option value="ebook">📚 E-Books (EPUB/DJVU)</option>
            <option value="word">📘 Word & LaTeX Docs</option>
            <option value="presentation">📽️ Presentations (PPTX/PPT)</option>
            <option value="spreadsheet">📊 Spreadsheets (XLSX/CSV)</option>
            <option value="text">📝 Text & Notes</option>
            <option value="archive">📦 Archives (ZIP/RAR)</option>
            <option value="software">⚙️ Software (EXE/APK)</option>
            <option value="code">💻 Code & Web</option>
            <option value="image">🖼️ Images</option>
            <option value="audio">🎧 Audio & Podcasts</option>
            <option value="video">🎬 Videos & Cinema</option>
        </select>

        <select id="extFilter" onchange="resetAndFilter(1)">
            <option value="all">All Extensions</option>
        </select>

        <select id="sortFilter" onchange="resetAndFilter(1)">
            <option value="title_asc">Sort: Title (A → Z / ا → ی)</option>
            <option value="title_desc">Sort: Title (Z → A / ی → ا)</option>
            <option value="folder_asc">Sort: Folder → Title (A → Z)</option>
            <option value="type_asc">Sort: Category → Title</option>
            <option value="date_desc">Sort: Date (Newest First)</option>
            <option value="date_asc">Sort: Date (Oldest First)</option>
            <option value="size_desc">Sort: Size (Largest First)</option>
            <option value="size_asc">Sort: Size (Smallest First)</option>
            <option value="pages_desc">Sort: Pages/Slides (Most)</option>
            <option value="pages_asc">Sort: Pages/Slides (Least)</option>
        </select>

        <select id="driveFilter" onchange="resetAndFilter(1)">
            <option value="all">All Drives</option>
        </select>

        <select id="yearFilter" onchange="resetAndFilter(1)">
            <option value="all">All Years</option>
        </select>

        <select id="folderFilter" onchange="resetAndFilter(1)">
            <option value="all">All Folders</option>
        </select>

        <button class="active" id="btnAll" onclick="setFilter('all', this)">All</button>
        <button id="btnUnique" onclick="setFilter('unique', this)">Unique</button>
        <button id="btnDup" onclick="setFilter('dup', this)">Duplicates</button>
        <button id="btnMultiToggle" onclick="toggleMultiSelectMode()">☑️ Multi-Select</button>
        <button class="bib-btn" onclick="generateBibliography(false)">📚 Bibliography</button>
        <button onclick="openConcordanceModal()" style="background:#5e35b1; color:#fff; font-weight:bold;" title="Search concepts & thinkers across all books and build an interactive Knowledge Graph">🧠 Concordance</button>
        <button id="resumeBookBtn" onclick="resumeLastBook()" style="background:#6a1b9a; color:#fff; font-weight:bold; display:none;" title="Continue reading your last opened book">📖 Resume Book</button>
        <button id="btnResetFilters" type="button" onclick="resetAllFilters()" style="background:#455a64; color:#fff; font-weight:bold;" title="Clear search, all dropdown filters, and selection, then return to Page 1">🔄 Reset Filters</button>
    </div>
</div>

<div class="workspace">
    <div class="main-area">
        <div class="pagination">
            <button id="prevBtn" onclick="changePage(-1)">⬅ Previous</button>
            <span id="pageInfo">Page 1</span>
            <button id="nextBtn" onclick="changePage(1)">Next ➡</button>
            <span>| Go to Page:</span>
            <input type="number" id="pageJumpTop" class="page-jump-input" min="1" placeholder="#" onkeydown="if(event.key==='Enter') jumpToPage('pageJumpTop')">
            <button onclick="jumpToPage('pageJumpTop')">Go</button>
        </div>

        <div class="grid" id="bookGrid"></div>

        <div class="pagination">
            <button id="prevBtn2" onclick="changePage(-1)">⬅ Previous</button>
            <span id="pageInfo2">Page 1</span>
            <button id="nextBtn2" onclick="changePage(1)">Next ➡</button>
            <span>| Go to Page:</span>
            <input type="number" id="pageJumpBottom" class="page-jump-input" min="1" placeholder="#" onkeydown="if(event.key==='Enter') jumpToPage('pageJumpBottom')">
            <button onclick="jumpToPage('pageJumpBottom')">Go</button>
        </div>
    </div>

    <aside class="inspector" id="inspectorPanel">
        <div class="inspector-header">
            <strong style="color:#4db6ac;">📋 File Inspector</strong>
            <button onclick="closeInspector()" style="padding:3px 9px; font-size:12px;">✖ Close</button>
        </div>
        <div id="inspectorContent"></div>
    </aside>
</div>

<div class="context-menu" id="contextMenu">
   <div class="ctx-item" id="ctxReaderItem" onclick="ctxAction('reader')">📖 Read in Classic Book Reader</div>
    <div class="ctx-item" onclick="ctxAction('open')">🚀 Open File</div>
    <div class="ctx-item" onclick="ctxAction('explorer')">📂 Reveal in File Manager</div>
    <div class="ctx-item" onclick="ctxAction('copy')">📋 Copy File Path</div>
    <div class="ctx-divider"></div>
    <div class="ctx-item" onclick="ctxAction('cut')">✂️ Cut (Move to Another Folder)</div>
    <div class="ctx-item danger" onclick="ctxAction('delete')">🗑️ Delete File</div>
</div>

<div class="batch-bar" id="batchBar">
    <span id="selectedCountText" style="font-weight:bold; color:#ffab91;">0 Selected</span>
    <button class="bib-btn" onclick="generateBibliography(true)">📚 Generate Bibliography (Selected)</button>
    <button onclick="exportSelectedList()" style="background:#00897b;">📥 Export List (.txt)</button>
    <button onclick="copySelectedPaths()" style="background:#37474f;">📋 Copy Paths</button>
    <button onclick="clearSelection()" style="background:#c62828;">✖ Clear</button>
</div>

<div class="modal-overlay" id="modalOverlay" onclick="closeModal(event)">
    <div class="modal-box" onclick="event.stopPropagation()">
        <div class="modal-header">
            <strong id="modalTitle" style="color:#4db6ac; font-size:17px;">Title</strong>
            <button onclick="forceCloseModal()" style="background:#c62828;">✖ Close</button>
        </div>
        <div class="modal-body" id="modalBody"></div>
    </div>
</div>

<!-- CONCEPTUAL CONCORDANCE & KNOWLEDGE GRAPH MODAL -->
<div class="modal-overlay" id="concordanceModal" onclick="if(event.target.id==='concordanceModal') closeConcordanceModal()">
    <div class="modal-box" style="max-width:720px;" onclick="event.stopPropagation()">
        <div class="modal-header">
            <strong style="color:#b39ddb; font-size:17px;">🧠 Conceptual Concordance &amp; Knowledge Graph Builder</strong>
            <button type="button" data-close-conc="1" style="background:#c62828;">✖ Close</button>
        </div>
        <div style="padding:16px 18px; display:flex; flex-direction:column; gap:12px;">
            <div class="conc-step">
                <div class="conc-step-title">
                    <span>Step 1 · Pick or Add Concepts (Urdu or English)</span>
                    <button type="button" id="concClearTermsBtn" style="background:#263238; font-size:11.5px; padding:3px 9px;">Clear All</button>
                </div>
                <div style="display:flex; gap:8px;">
                    <input type="text" id="concTermsInput" placeholder="Type concept(s) separated by commas &amp; press Enter (e.g. ردِ تشکیل, معنی)" style="flex:1; padding:9px 14px; border-radius:10px; border:1px solid #4db6ac; background:#0c0e12; color:#fff; font-size:14px; direction:auto;">
                    <button type="button" id="concAddBtn" style="background:#00897b; color:#fff; font-weight:bold; padding:8px 14px;">➕ Add</button>
                </div>
                <div id="concTermChips" class="conc-chips-box"></div>
                <div id="concHintText" style="font-size:12px; color:#ffd54f; margin-top:6px;"></div>
                <div class="conc-presets">
                    <span style="font-size:11.5px; color:#8b949e; align-self:center;">Starter Presets:</span>
                    <button type="button" class="conc-preset-btn" data-preset="تنقید, معنی, علامت">🕌 Urdu Criticism</button>
                    <button type="button" class="conc-preset-btn" data-preset="قرآن, حدیث, فقہ, تصوف">📜 Islamic Scholarship</button>
                    <button type="button" class="conc-preset-btn" data-preset="Marx, Hegel, History, Ideology">⚖️ Critical Theory</button>
                </div>
            </div>

            <div class="conc-step">
                <div class="conc-step-title">
                    <span>Step 2 · Choose Library Scope</span>
                    <span id="concScopeSummary" style="font-size:11.5px; color:#90a4ae; font-weight:normal;"></span>
                </div>
                <select id="concScopeSelect" style="width:100%; max-width:none; border-radius:10px; padding:8px 12px; background:#0c0e12;">
                    <option value="filtered">🎯 Current Filtered View</option>
                    <option value="folder">📁 Specific Folder or Title Keyword...</option>
                    <option value="all">🌐 Entire Active Library</option>
                </select>
                <div id="concFilterRow" style="display:none; margin-top:8px;">
                    <input type="text" id="concFilterInput" placeholder="Enter folder name or book title keyword..." style="width:100%; padding:8px 12px; border-radius:10px; border:1px solid #374151; background:#0c0e12; color:#fff; font-size:13px; direction:auto;">
                </div>
            </div>

            <div class="conc-step">
                <div class="conc-step-title">
                    <span>Step 3 · Choose Search Speed &amp; Depth</span>
                </div>
                <div class="conc-modes">
                    <button type="button" class="conc-mode-card" data-mode="fast">
                        <strong>⚡ Instant (&lt;1 sec)</strong>
                        <span>Titles, folders, notes, tags &amp; OCR cache. Works offline too!</span>
                    </button>
                    <button type="button" class="conc-mode-card active" data-mode="balanced">
                        <strong>⚖️ Balanced (Recommended)</strong>
                        <span>Full text of first 40 PDF pages + Word, Slides &amp; Notes.</span>
                    </button>
                    <button type="button" class="conc-mode-card" data-mode="deep">
                        <strong>🔍 Deep Scan (All Pages)</strong>
                        <span>Reads every single page across all matching PDFs &amp; docs.</span>
                    </button>
                </div>
                <label id="concOcrWrap" style="font-size:12.5px; color:#cfd8dc; display:flex; align-items:center; gap:8px; cursor:pointer; margin-top:9px;">
                    <input type="checkbox" id="concLiveOcrCb">
                    <span>Run live Urdu/English OCR on unindexed scanned PDFs (first 15 pages/book)</span>
                </label>
            </div>

            <div id="concProgressWrap" class="conc-progress-wrap">
                <div class="conc-progress-track"><div id="concProgressFill" class="conc-progress-fill"></div></div>
                <div id="concProgressText" style="font-size:12px; color:#b0bec5; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;">Preparing...</div>
            </div>

            <div id="concStatusMsg" style="font-size:13px; color:#ffd54f; min-height:20px;"></div>

            <div style="display:flex; gap:10px; justify-content:flex-end; flex-wrap:wrap;">
                <button type="button" id="concStopBtn" style="display:none; background:#c62828; color:#fff; font-weight:bold;">⏹ Stop</button>
                <button type="button" data-close-conc="1" style="background:#37474f;">Cancel</button>
                <button type="button" id="concRunBtn" style="background:#5e35b1; color:#fff; font-weight:bold; padding:9px 20px;">🚀 Build Knowledge Graph</button>
            </div>
        </div>
    </div>
</div>

<!-- REALISTIC 3D CLASSIC INTERACTIVE BOOK READER -->
<div class="reader-overlay" id="bookReaderOverlay">
    <div class="reader-toolbar">
        <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
            <strong id="readerBookTitle" style="color:#ffd54f; font-size:15px;">Book Title</strong>
            <span id="readerPageBadge" style="background:#2e2922; padding:3px 10px; border-radius:12px; font-size:12.5px;">Page 1 / 1</span>
            <input type="number" id="readerJumpInput" class="page-jump-input" style="width:62px; padding:3px 6px;" min="1" placeholder="Page#" onkeydown="if(event.key==='Enter') jumpReaderPage()">
            <button onclick="jumpReaderPage()" style="padding:4px 9px;">Go</button>
        </div>
        <div class="reader-controls">
            <button onclick="toggleSpreadMode()" id="spreadToggleBtn" title="Switch between 2-Page Open Book Spread and Single Page">📖 2-Page Spread</button>
            <button onclick="toggleFlipSound()" id="soundToggleBtn" title="Toggle realistic paper flip sound">🔊 Sound: ON</button>
            <button onclick="toggleReaderDirection()" id="dirToggleBtn">Direction: Auto</button>
            <button onclick="zoomReader(-15)" title="Zoom Out / Smaller">➖ Zoom</button>
            <button onclick="resetReaderZoom()" id="zoomLabelBtn" title="Fit to Screen">100% Fit</button>
            <button onclick="zoomReader(15)" title="Zoom In / Larger">➕ Zoom</button>
            <button onclick="copyCurrentCitation()" style="background:#1565c0;" title="Copy Formatted Citation">📑 Cite Page</button>
            <button id="selectAreaBtn" onclick="toggleAreaSelectMode()" style="background:#d84315;" title="Drag on scanned page like Photoshop to select any paragraph or image">✂️ Select Area</button>
            <button onclick="extractCurrentPageText()" style="background:#00695c;" title="Extract / Select Text from Page">📝 Extract Text</button>
            <button onclick="saveReaderBookmark()" style="background:#ef6c00; color:#fff;" title="Save Bookmark">🔖 Bookmark</button>
            <button onclick="setReaderTheme('paper')">📜 Paper</button>
            <button onclick="setReaderTheme('sepia')">📙 Sepia</button>
            <button onclick="setReaderTheme('night')">🌙 Night</button>
            <a id="readerExternalLink" href="#" target="_blank" class="btn-primary" style="padding:5px 10px; font-size:12.5px;">↗ External</a>
            <button onclick="closeBookReader()" style="background:#c62828;">✖ Close</button>
        </div>
    </div>
    <div class="reader-stage" id="readerStage">
        <button class="reader-nav-btn reader-nav-left" onclick="readerStepLeft()" title="Turn Page Left">❮</button>
        <div class="book-viewport" id="bookViewport">
            <div class="book-pages-frame" id="bookPagesFrame">
                <div class="book-half left-half ltr-book" id="bookLeftPage"></div>
                <div class="book-center-spine" id="bookCenterSpine"></div>
                <div class="book-half right-half ltr-book" id="bookRightPage"></div>
                <div class="page-corner-zone corner-left" onclick="readerStepLeft()" title="Click corner to turn page left"></div>
                <div class="page-corner-zone corner-right" onclick="readerStepRight()" title="Click corner to turn page right"></div>
            </div>
        </div>
        <button class="reader-nav-btn reader-nav-right" onclick="readerStepRight()" title="Turn Page Right">❯</button>
    </div>

    <!-- Quote / Text Extraction & Citation Drawer -->
    <div class="reader-quote-box" id="readerQuoteBox">
        <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:8px;">
            <strong style="color:#ffd54f;" id="quoteBoxTitle">📝 Extracted Page Text & Reference</strong>
            <button onclick="document.getElementById('readerQuoteBox').classList.remove('open')" style="background:#c62828; padding:3px 9px;">✖ Close</button>
        </div>
        <div id="croppedImgPreview" style="margin-bottom:8px; text-align:center; display:none;"></div>
        <textarea id="readerQuoteTextarea" rows="5" style="width:100%; background:#0c0e12; color:#e4e6eb; border:1px solid #374151; border-radius:8px; padding:10px; font-family:inherit; font-size:14px; direction:auto;"></textarea>
        <div style="display:flex; gap:8px; margin-top:8px; flex-wrap:wrap;">
            <button onclick="copyQuoteWithCitation()" style="background:#00897b;">📋 Copy Selected / All with Citation</button>
            <button onclick="saveQuoteToFile()" style="background:#1565c0;">💾 Save Note (.txt)</button>
        </div>
    </div>
</div>

<div class="footer">
    <div dir="rtl" style="font-family: 'Jameel Noori Nastaleeq', Tahoma, serif; font-size: 20px; color: #ffd54f; margin-bottom: 4px;">
        ✨ ڈاکٹر فاروق حسین شاہ اور اے آئی (AI) کے اشتراک سے محبتوں بھرا تحفہ تمام طلبہ و اساتذہ کے نام ✨
    </div>
    A Loving Academic Gift from Dr. Farooq Hussain Shah &amp; Gemini — Dedicated to All Students, Teachers &amp; Research Scholars
</div>

{scripts_block}

<script>
const BRIDGE_TOKEN = {safe_js_json(BRIDGE_TOKEN)};
const STUDIO_HTML_VERSION = {safe_js_json(STUDIO_HTML_VERSION)};
const DB_SIGNATURE = {safe_js_json(db_sig)};
const DB_DISPLAY_NAME = {safe_js_json(Path(DB_FILE).name)};
const BIB_RUNTIME_JS = {safe_js_json(BIB_VIEWER_SCRIPT)};
const DOSSIER_RUNTIME_CSS = {safe_js_json(DOSSIER_VIEWER_STYLE)};
const DOSSIER_RUNTIME_JS = {safe_js_json(DOSSIER_VIEWER_SCRIPT)};
let currentMode = 'all';
let currentPage = 1;
const PAGE_SIZE = 120;
let filteredBooks = [];
let BOOKS_BY_ID = new Map();
let selectedIds = new Set();
let multiSelectMode = false;
let activeBookId = null;
let ctxTargetId = null;
let searchDebounceTimer = null;

// Book Reader State
let readerCurrentBook = null;
let readerTotalPdfPages = 0;
let readerPages = [];
let readerPageIndex = 0;
let readerIsRTL = false;
let readerZoomPercent = 100;
let readerSpreadMode = window.innerWidth >= 980;
let readerTheme = 'paper';
let readerSoundEnabled = true;
let readerIsFlipping = false;
let readerSessionId = 0;
let readerRenderSeq = 0;
let readerAbortController = null;
let prefetchAbortController = null;
let prefetchTimer = null;
let pdfPageCache = new Map();
let pdfInflight = new Map();
let touchStartX = 0;
let dragStartX = 0;
let dragActive = false;
let audioCtx = null;
const FAST_COLLATOR = new Intl.Collator(['ur', 'en'], {{ numeric: true, sensitivity: 'base' }});
function cleanSortKey(str) {{
    return String(str || '')
        .replace(/^[\\s\\-_\\.\\(\\)\\[\\]\\{{\\}}\"'«»؛،:0-9]+/, '')
        .trim();
}}
function compareLogicalTitles(aTitle, bTitle) {{
    const ca = cleanSortKey(aTitle) || String(aTitle || '');
    const cb = cleanSortKey(bTitle) || String(bTitle || '');
    const cmp = FAST_COLLATOR.compare(ca, cb);
    return cmp !== 0 ? cmp : FAST_COLLATOR.compare(String(aTitle || ''), String(bTitle || ''));
}}

function escapeHtml(text) {{
    if (!text) return "";
    return String(text)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#39;");
}}

function safeFileUrlRaw(u) {{
    if (!u) return "#";
    const s = String(u).trim();
    return s.toLowerCase().startsWith("file://") ? s : "#";
}}

function safeUrl(u) {{
    const raw = safeFileUrlRaw(u);
    if (raw === "#") return "#";
    return escapeHtml(raw.replace(/#/g, "%23"));
}}

function copyTextSafe(text) {{
    if (navigator.clipboard && navigator.clipboard.writeText) {{
        return navigator.clipboard.writeText(text).catch(() => fallbackCopyText(text));
    }}
    return fallbackCopyText(text);
}}

function fallbackCopyText(text) {{
    return new Promise((resolve, reject) => {{
        try {{
            const ta = document.createElement('textarea');
            ta.value = text;
            ta.style.position = 'fixed';
            ta.style.opacity = '0';
            document.body.appendChild(ta);
            ta.focus();
            ta.select();
            const ok = document.execCommand('copy');
            document.body.removeChild(ta);
            if (ok) resolve();
            else reject(new Error('Clipboard unavailable'));
        }} catch (err) {{
            reject(err);
        }}
    }});
}}

function getBookById(id) {{
    return BOOKS_BY_ID.get(id) || (window.LIBRARY_BOOKS || []).find(item => item.id === id);
}}

function debouncedFilter() {{
    clearTimeout(searchDebounceTimer);
    searchDebounceTimer = setTimeout(() => resetAndFilter(1), 180);
}}

function isUrduText(str) {{
    return /[\\u0600-\\u06FF]/.test(str || "");
}}

function getThumbSrc(b) {{
    if (b.tp === 'image' || b.img === 'direct_image') return safeUrl(b.u);
    if (b.img && b.img.startsWith("svg:")) {{
        const payload = b.img.slice(4).trim();
        if (/^[A-Za-z0-9+/=]+$/.test(payload)) return "data:image/svg+xml;base64," + payload;
    }}
    if (b.img && /^[A-Za-z0-9+/=]+$/.test(b.img.trim())) {{
        return "data:image/jpeg;base64," + b.img.trim();
    }}
    return "";
}}

function getCardMediaHtml(b) {{
    if (b.tp === 'image' || b.img === 'direct_image') {{
        return `<img src="${{safeUrl(b.u)}}" loading="lazy" alt="Image">`;
    }}
    if (b.tp === 'video' || b.img === 'direct_video') {{
        return `<div class="video-thumb-wrap">
            <video src="${{safeUrl(b.u)}}#t=1.5" preload="metadata" muted playsinline></video>
            <div class="video-play-icon">▶</div>
        </div>`;
    }}
    if (['word', 'presentation', 'spreadsheet', 'text', 'code'].includes(b.tp)) {{
        const previewTxt = b.sn ? escapeHtml(b.sn) : escapeHtml(b.t);
        let cls = '';
        if (b.tp === 'presentation') cls = 'ppt-box';
        else if (b.tp === 'spreadsheet') cls = 'xls-box';
        else if (b.tp === 'text' || b.tp === 'code') cls = 'txt-box';
        return `<div class="doc-preview-box ${{cls}}">
            <div class="doc-preview-text">${{previewTxt}}</div>
            <div class="doc-preview-footer">${{escapeHtml((b.e || b.tp).toUpperCase())}}</div>
        </div>`;
    }}
    if (b.tp === 'archive') {{
        const previewTxt = b.sn ? escapeHtml(b.sn) : "Compressed Archive Package";
        return `<div class="doc-preview-box zip-box">
            <div class="doc-preview-text">${{previewTxt}}</div>
            <div class="doc-preview-footer">📦 ${{escapeHtml((b.e || '.ZIP').toUpperCase())}}</div>
        </div>`;
    }}
    if (b.tp === 'software') {{
        return `<div class="doc-preview-box exe-box">
            <div class="doc-preview-text">⚙️ ${{escapeHtml(b.t)}}${{escapeHtml(b.e || '.exe')}}</div>
            <div class="doc-preview-footer">APPLICATION</div>
        </div>`;
    }}
    return `<img src="${{getThumbSrc(b)}}" loading="lazy" alt="Cover">`;
}}

function callLocalBridge(endpoint, paramsObj, method = "GET", extraOpts = {{}}) {{
    const payload = Object.assign({{}}, paramsObj || {{}});
    const timeoutMs = (extraOpts && extraOpts.timeoutMs) ? extraOpts.timeoutMs : 0;
    const extSignal = (extraOpts && extraOpts.signal) ? extraOpts.signal : null;
    const ctrl = new AbortController();
    let timerId = null;
    let onExtAbort = null;
    if (extSignal) {{
        if (extSignal.aborted) {{
            const err = new Error("Aborted");
            err.name = "AbortError";
            return Promise.reject(err);
        }}
        onExtAbort = () => ctrl.abort();
        extSignal.addEventListener("abort", onExtAbort, {{ once: true }});
    }}
    if (timeoutMs > 0) {{
        timerId = setTimeout(() => ctrl.abort(), timeoutMs);
    }}
    const finishTimer = () => {{
        if (timerId) {{ clearTimeout(timerId); timerId = null; }}
        if (extSignal && onExtAbort) {{
            extSignal.removeEventListener("abort", onExtAbort);
            onExtAbort = null;
        }}
    }};
    let fetchPromise;
    if (method === "POST") {{
        fetchPromise = fetch(`http://127.0.0.1:{LOCAL_PORT}/${{endpoint}}`, {{
            method: "POST",
            headers: {{
                "X-Studio-Token": BRIDGE_TOKEN,
                "Content-Type": "application/json"
            }},
            body: JSON.stringify(payload),
            signal: ctrl.signal
        }});
    }} else {{
        const qs = new URLSearchParams(payload).toString();
        const url = `http://127.0.0.1:{LOCAL_PORT}/${{endpoint}}${{qs ? '?' + qs : ''}}`;
        fetchPromise = fetch(url, {{
            method: "GET",
            headers: {{ "X-Studio-Token": BRIDGE_TOKEN }},
            signal: ctrl.signal
        }});
    }}
    return fetchPromise.then(r => {{
        finishTimer();
        return r.json();
    }}).catch(err => {{
        finishTimer();
        throw err;
    }});
}}

function abortReaderRequests() {{
    if (prefetchTimer) {{
        clearTimeout(prefetchTimer);
        prefetchTimer = null;
    }}
    if (readerAbortController) {{
        try {{ readerAbortController.abort(); }} catch (e) {{}}
        readerAbortController = null;
    }}
    if (prefetchAbortController) {{
        try {{ prefetchAbortController.abort(); }} catch (e) {{}}
        prefetchAbortController = null;
    }}
    pdfInflight.clear();
}}

function openInWindowsExplorer(id) {{
    const b = getBookById(id);
    if (!b) return;
    if (b.on === 0) {{
        alert("This file is on an Offline External Drive (" + b.dl + "). Please connect the drive first.\\n\\nPath: " + b.p);
        return;
    }}
    callLocalBridge("open_folder", {{ path: b.p }}).catch(() => {{
        alert("Keep Studio running to reveal files in your File Manager.\\nPath copied:\\n" + b.p);
        copyTextSafe(b.p).catch(() => {{}});
    }});
}}

function cutAndMoveFile(id) {{
    const b = getBookById(id);
    if (!b) return;
    if (b.on === 0) {{
        alert("Cannot move file: External drive (" + b.dl + ") is offline.");
        return;
    }}
    callLocalBridge("cut_file", {{ path: b.p }}, "POST").then(res => {{
        if (res.status === "moved") {{
            b.p = res.new_path;
            b.u = res.new_uri || ("file:///" + res.new_path.replace(/\\\\/g, "/").replace(/^\\/+/, ""));
            b.f = res.new_folder;
            b._q = `${{b.t}} ${{b.e || ''}} ${{b.f}} ${{b.dl || ''}} ${{b.dt || ''}} ${{b.sn || ''}}`.toLowerCase();
            alert("File moved successfully to:\\n" + res.new_path);
            renderPage();
            if (activeBookId === id) showInspector(id);
        }} else if (res.status === "error") {{
            alert("Move failed: " + res.message);
        }}
    }}).catch(() => {{
        alert("Please keep the Studio App open to use Cut/Move.");
    }});
}}

function deleteRealFile(id) {{
    const b = getBookById(id);
    if (!b) return;
    if (b.on === 0) {{
        alert("Cannot delete file: External drive (" + b.dl + ") is offline.");
        return;
    }}
    if (!confirm(`Are you sure you want to delete this file?\\n\\n${{b.t}}${{b.e || ''}}\\nPath: ${{b.p}}\\n\\n(Moved safely to Deleted_Files_Bin)`)) {{
        return;
    }}
    callLocalBridge("delete_file", {{ path: b.p }}, "POST").then(res => {{
        if (res.status === "deleted") {{
            window.LIBRARY_BOOKS = window.LIBRARY_BOOKS.filter(item => item.id !== id);
            BOOKS_BY_ID.delete(id);
            selectedIds.delete(id);
            closeInspector(false);
            resetAndFilter(currentPage);
            alert("File removed from folder and database.");
        }} else {{
            alert("Delete failed: " + (res.message || "Unknown error"));
        }}
    }}).catch(() => {{
        alert("Please keep the Studio App open to use Delete.");
    }});
}}

function initLibrary() {{
    try {{
        const prevSig = localStorage.getItem("drfarooq_db_sig");
        if (prevSig !== DB_SIGNATURE) {{
            localStorage.removeItem("drfarooq_filter_state");
            localStorage.setItem("drfarooq_db_sig", DB_SIGNATURE);
        }}
    }} catch (e) {{}}

    const books = window.LIBRARY_BOOKS || [];
    if (books.length === 0) {{
        document.getElementById('statsTitle').innerText = "📚 Dr. Farooq Research Studio — Empty Archive (0 Files)";
        document.getElementById('bookGrid').innerHTML = `<div style="grid-column:1/-1; text-align:center; padding:48px 20px; color:#90a4ae; background:#15181e; border:1px dashed #37474f; border-radius:14px;">
            <h3 style="color:#ffd54f; margin-top:0;">No Books in This Database Profile Yet</h3>
            <p>Use the desktop Studio window to scan your folders or switch to an existing <code>.json</code> database profile.</p>
        </div>`;
        return;
    }}
    BOOKS_BY_ID.clear();
    for (let i = 0; i < books.length; i++) {{
        const b = books[i];
        BOOKS_BY_ID.set(b.id, b);
        b._q = `${{b.t || ''}} ${{b.e || ''}} ${{b.f || ''}} ${{b.dl || ''}} ${{b.dt || ''}} ${{b.tg || ''}} ${{b.nt || ''}} ${{b.sn || ''}}`.toLowerCase();
    }}
    updateHeaderStats();
    updateResumeButtonUI();

    const drives = [...new Set(books.map(b => b.dl))].sort();
    const dSel = document.getElementById('driveFilter');
    drives.forEach(d => {{
        const opt = document.createElement('option');
        opt.value = d.toLowerCase();
        opt.textContent = "💾 " + d;
        dSel.appendChild(opt);
    }});

    const years = [...new Set(books.map(b => b.yr).filter(y => y))].sort().reverse();
    const ySel = document.getElementById('yearFilter');
    years.forEach(y => {{
        const opt = document.createElement('option');
        opt.value = y;
        opt.textContent = "📅 " + y;
        ySel.appendChild(opt);
    }});

    const folders = [...new Set(books.map(b => b.f))].sort();
    const fSel = document.getElementById('folderFilter');
    folders.forEach(f => {{
        const opt = document.createElement('option');
        opt.value = f.toLowerCase();
        opt.textContent = "📁 " + f;
        fSel.appendChild(opt);
    }});

    populateExtensionFilter('all');

    const urlParams = new URLSearchParams(window.location.search);
    const initialQ = urlParams.get('q');
    if (initialQ) {{
        document.getElementById('search').value = initialQ;
        resetAndFilter(1);
    }} else if (!restoreLibrarySession()) {{
        resetAndFilter(1);
    }}
}}

function updateHeaderStats() {{
    const books = window.LIBRARY_BOOKS || [];
    const total = books.length;
    const dups = books.filter(b => b.d === 1).length;
    document.getElementById('statsTitle').innerText = `📚 Digital Research Archive — Total: ${{total.toLocaleString()}} Files (Duplicates: ${{dups.toLocaleString()}})`;
    document.getElementById('btnAll').innerText = `All (${{total}})`;
    document.getElementById('btnUnique').innerText = `Unique (${{total - dups}})`;
    document.getElementById('btnDup').innerText = `Duplicates (${{dups}})`;
}}

function populateExtensionFilter(selectedType) {{
    const books = window.LIBRARY_BOOKS || [];
    const extSel = document.getElementById('extFilter');
    extSel.innerHTML = '<option value="all">All Extensions</option>';
    const relevant = selectedType === 'all' ? books : books.filter(b => b.tp === selectedType);
    const exts = [...new Set(relevant.map(b => (b.e || '').toLowerCase()).filter(e => e))].sort();
    exts.forEach(e => {{
        const opt = document.createElement('option');
        opt.value = e;
        opt.textContent = e.toUpperCase();
        extSel.appendChild(opt);
    }});
}}

function onTypeChange() {{
    const ftype = document.getElementById('typeFilter').value;
    populateExtensionFilter(ftype);
    resetAndFilter(1);
}}

function setFilter(mode, btn) {{
    currentMode = mode;
    document.querySelectorAll('#btnAll, #btnUnique, #btnDup').forEach(b => b.classList.remove('active'));
    btn.classList.add('active');
    resetAndFilter(1);
}}

function toggleMultiSelectMode() {{
    multiSelectMode = !multiSelectMode;
    const btn = document.getElementById('btnMultiToggle');
    if (multiSelectMode) {{
        btn.classList.add('multi-active');
        btn.innerText = "✅ Multi-Select ON";
    }} else {{
        btn.classList.remove('multi-active');
        btn.innerText = "☑️ Multi-Select";
    }}
    renderPage();
}}

function resetAndFilter(targetPage = 1) {{
    closeInspector(false);
    const books = window.LIBRARY_BOOKS || [];
    currentPage = (typeof targetPage === 'number' && targetPage >= 1) ? targetPage : 1;
    const query = document.getElementById('search').value.toLowerCase().trim();
    const ftype = document.getElementById('typeFilter').value;
    const extVal = document.getElementById('extFilter').value;
    const sortVal = document.getElementById('sortFilter').value;
    const drive = document.getElementById('driveFilter').value;
    const year = document.getElementById('yearFilter').value;
    const folder = document.getElementById('folderFilter').value;

    filteredBooks = books.filter(b => {{
        const matchText = !query || (b._q ? b._q.includes(query) : b.t.toLowerCase().includes(query));
        const matchType = (ftype === 'all') || (b.tp === ftype);
        const matchExt = (extVal === 'all') || ((b.e || '').toLowerCase() === extVal);
        const matchDrive = (drive === 'all') || (b.dl && b.dl.toLowerCase() === drive);
        const matchYear = (year === 'all') || (b.yr === year);
        const matchFolder = (folder === 'all') || (b.f.toLowerCase() === folder);
        const matchMode = (currentMode === 'all') || (currentMode === 'dup' && b.d === 1) || (currentMode === 'unique' && b.d === 0);
        return matchText && matchType && matchExt && matchDrive && matchYear && matchFolder && matchMode;
    }});

    filteredBooks.sort((a, b) => {{
        if (sortVal === 'title_asc') return compareLogicalTitles(a.t, b.t);
        if (sortVal === 'title_desc') return compareLogicalTitles(b.t, a.t);
        if (sortVal === 'folder_asc') {{
            const fc = compareLogicalTitles(a.f, b.f);
            return fc !== 0 ? fc : compareLogicalTitles(a.t, b.t);
        }}
        if (sortVal === 'type_asc') {{
            const tc = FAST_COLLATOR.compare(a.tp || '', b.tp || '');
            return tc !== 0 ? tc : compareLogicalTitles(a.t, b.t);
        }}
        if (sortVal === 'date_desc') return (b.mt || 0) - (a.mt || 0);
        if (sortVal === 'date_asc') return (a.mt || 0) - (b.mt || 0);
        if (sortVal === 'size_desc') return (b.s || 0) - (a.s || 0);
        if (sortVal === 'size_asc') return (a.s || 0) - (b.s || 0);
        if (sortVal === 'pages_desc') return (b.pg || 0) - (a.pg || 0);
        if (sortVal === 'pages_asc') return (a.pg || 0) - (b.pg || 0);
        return 0;
    }});

    updateHeaderStats();
    renderPage();
    saveFilterState();
}}

function changePage(delta) {{
    closeInspector(false);
    const totalPages = Math.max(1, Math.ceil(filteredBooks.length / PAGE_SIZE));
    currentPage = Math.min(totalPages, Math.max(1, currentPage + delta));
    renderPage();
    saveFilterState();
    window.scrollTo({{ top: 0, behavior: 'smooth' }});
}}

function jumpToPage(inputId) {{
    const val = parseInt(document.getElementById(inputId).value, 10);
    const totalPages = Math.max(1, Math.ceil(filteredBooks.length / PAGE_SIZE));
    if (!isNaN(val) && val >= 1 && val <= totalPages) {{
        currentPage = val;
        renderPage();
        window.scrollTo({{ top: 0, behavior: 'smooth' }});
    }} else {{
        alert(`Please enter a valid page number between 1 and ${{totalPages}}.`);
    }}
}}

function renderPage() {{
    const grid = document.getElementById('bookGrid');
    const totalPages = Math.max(1, Math.ceil(filteredBooks.length / PAGE_SIZE));
    const start = (currentPage - 1) * PAGE_SIZE;
    const slice = filteredBooks.slice(start, start + PAGE_SIZE);

    let html = '';
    for (let i = 0; i < slice.length; i++) {{
        const b = slice[i];
        const safeTitle = escapeHtml(b.t);
        const safeFolder = escapeHtml(b.f);
        const isSelected = selectedIds.has(b.id);
        const isActive = (activeBookId === b.id);
        const badge = b.d === 1 ? '<span class="dup-badge">Duplicate</span>' : '';
        const offBadge = b.on === 0 ? '<span class="offline-badge">Offline</span>' : '';
        const dateTag = b.dt ? ` | 📅 ${{b.dt.slice(0, 7)}}` : '';
        const metaLabel = (b.tp === 'pdf' || b.tp === 'presentation') && b.pg > 0
            ? `📄 ${{b.pg}} p | 💾 ${{b.s}} MB${{dateTag}}`
            : `💾 ${{b.s}} MB${{dateTag}}`;

        html += `
        <div class="card ${{isSelected ? 'selected-card' : ''}} ${{isActive ? 'active-card' : ''}}" 
             data-book-id="${{b.id}}"
             onclick="handleCardClick(event, ${{b.id}})" 
             ondblclick="openModal(${{b.id}})"
             oncontextmenu="openContextMenu(event, ${{b.id}})">
            <span class="type-badge">${{escapeHtml((b.e || b.tp).replace('.', ''))}}</span>
            ${{badge}}
            ${{offBadge}}
            <input type="checkbox" class="select-cb" ${{isSelected ? 'checked' : ''}} onclick="toggleSelect(event, ${{b.id}})">
            ${{getCardMediaHtml(b)}}
            <div class="info">
                <div class="title" title="${{safeTitle}}">${{safeTitle}}</div>
                <div class="meta">📁 ${{safeFolder}}</div>
                <div class="meta">${{metaLabel}}</div>
            </div>
        </div>`;
    }}
    grid.innerHTML = html;

    const infoText = `Page ${{currentPage}} of ${{totalPages}} (Results: ${{filteredBooks.length.toLocaleString()}} items)`;
    document.getElementById('pageInfo').innerText = infoText;
    document.getElementById('pageInfo2').innerText = infoText;
    document.getElementById('prevBtn').disabled = currentPage <= 1;
    document.getElementById('prevBtn2').disabled = currentPage <= 1;
    document.getElementById('nextBtn').disabled = currentPage >= totalPages;
    document.getElementById('nextBtn2').disabled = currentPage >= totalPages;
}}

function openContextMenu(event, id) {{
    event.preventDefault();
    event.stopPropagation();
    ctxTargetId = id;
    const b = getBookById(id);
    const readerOpt = document.getElementById('ctxReaderItem');
    if (readerOpt && b) {{
        const isReadable = ['pdf', 'word', 'presentation', 'text', 'code'].includes(b.tp);
        readerOpt.style.display = isReadable ? 'flex' : 'none';
    }}
    const menu = document.getElementById('contextMenu');
    menu.style.left = Math.min(window.innerWidth - 235, event.clientX) + 'px';
    menu.style.top = Math.min(window.innerHeight - 230, event.clientY) + 'px';
    menu.classList.add('open');
}}

document.addEventListener('click', () => {{
    document.getElementById('contextMenu').classList.remove('open');
}});

function ctxAction(action) {{
    if (ctxTargetId === null) return;
    const b = getBookById(ctxTargetId);
    if (!b) return;
    if (action === 'reader') openClassicBookReader(ctxTargetId);
    else if (action === 'open') {{
        const target = safeFileUrlRaw(b.u);
        if (target !== "#") window.open(target, '_blank');
    }}
    else if (action === 'explorer') openInWindowsExplorer(ctxTargetId);
    else if (action === 'copy') copyBookPath(ctxTargetId);
    else if (action === 'cut') cutAndMoveFile(ctxTargetId);
    else if (action === 'delete') deleteRealFile(ctxTargetId);
}}

function handleCardClick(event, id) {{
    if (multiSelectMode || event.ctrlKey) {{
        toggleSelect(event, id);
        return;
    }}
    const prevActive = document.querySelector('.card.active-card');
    if (prevActive) prevActive.classList.remove('active-card');
    activeBookId = id;
    const nextCard = document.querySelector(`.card[data-book-id="${{id}}"]`);
    if (nextCard) nextCard.classList.add('active-card');
    showInspector(id);
}}

function toggleSelect(event, id) {{
    event.stopPropagation();
    if (selectedIds.has(id)) selectedIds.delete(id);
    else selectedIds.add(id);
    const card = document.querySelector(`.card[data-book-id="${{id}}"]`);
    if (card) {{
        const isSel = selectedIds.has(id);
        card.classList.toggle('selected-card', isSel);
        const cb = card.querySelector('.select-cb');
        if (cb) cb.checked = isSel;
    }}
    updateBatchBar();
}}

function updateBatchBar() {{
    const bar = document.getElementById('batchBar');
    if (selectedIds.size > 0) {{
        bar.classList.add('visible');
        document.getElementById('selectedCountText').innerText = `${{selectedIds.size}} Selected`;
    }} else {{
        bar.classList.remove('visible');
    }}
}}

function clearSelection() {{
    selectedIds.clear();
    document.querySelectorAll('.card.selected-card').forEach(c => {{
        c.classList.remove('selected-card');
        const cb = c.querySelector('.select-cb');
        if (cb) cb.checked = false;
    }});
    updateBatchBar();
}}

function showInspector(id) {{
    const b = getBookById(id);
    if (!b) return;
    const panel = document.getElementById('inspectorPanel');
    const content = document.getElementById('inspectorContent');
    const urlAttr = safeUrl(b.u);

    let mediaWidget = '';
    if (b.tp === 'pdf' || b.tp === 'image') {{
        mediaWidget = `<img src="${{getThumbSrc(b)}}" class="inspector-preview" alt="Preview">`;
    }} else if (b.tp === 'audio' && b.on === 1) {{
        mediaWidget = `<audio controls style="width:100%; margin-bottom:10px;"><source src="${{urlAttr}}"></audio>`;
    }} else if (b.tp === 'video' && b.on === 1) {{
        mediaWidget = `<video controls style="width:100%; max-height:210px; border-radius:8px; margin-bottom:10px;"><source src="${{urlAttr}}"></video>`;
    }}

    const statusBadge = b.on === 1 ? '<span style="color:#4caf50;">🟢 Online</span>' : '<span style="color:#ffb300;">🟠 Offline Drive</span>';
    const snippetHtml = b.sn ? `<div class="insp-snippet"><strong>Preview / Contents:</strong><br>${{escapeHtml(b.sn)}}</div>` : '';
    const readerBtnHtml = ['pdf', 'word', 'presentation', 'text', 'code'].includes(b.tp)
        ? `<button onclick="openClassicBookReader(${{b.id}})" class="btn-reader">📖 Open in Classic Book Reader</button>`
        : '';

    content.innerHTML = `
        ${{mediaWidget}}
        <div class="insp-title">${{escapeHtml(b.t)}}</div>
        <div class="insp-row"><strong>Drive:</strong> ${{escapeHtml(b.dl)}} (${{statusBadge}})</div>
        <div class="insp-row"><strong>Date:</strong> ${{escapeHtml(b.dt || 'Unknown')}}</div>
        <div class="insp-row"><strong>Type:</strong> ${{escapeHtml(b.tp.toUpperCase())}} (${{escapeHtml(b.e || '')}}) ${{b.d === 1 ? '<span style="color:#ef5350;">(Duplicate)</span>' : ''}}</div>
        <div class="insp-row"><strong>Folder:</strong> ${{escapeHtml(b.f)}}</div>
        <div class="insp-row"><strong>Size:</strong> ${{b.s}} MB ${{b.pg > 0 ? '| Pages/Slides: ' + b.pg : ''}}</div>
        <div class="insp-row"><strong>Path:</strong><br><span style="font-size:11.5px; color:#90a4ae;">${{escapeHtml(b.p)}}</span></div>
        <div style="background:#1c222b; border:1px solid #2e3846; border-radius:8px; padding:8px; margin:8px 0;">
            <div style="font-size:12px; color:#ffd54f; font-weight:bold; margin-bottom:4px;">🏷️ Research Tag &amp; Personal Note:</div>
            <input type="text" id="inspTagInput" value="${{escapeHtml(b.tg || '')}}" placeholder="Tag (e.g. Chapter 2, Iqbal, Important)..." style="width:100%; padding:5px 9px; border-radius:6px; border:1px solid #374151; background:#0c0e12; color:#fff; font-size:12.5px; margin-bottom:5px; direction:auto;">
            <textarea id="inspNoteInput" rows="2" placeholder="Write personal research notes..." style="width:100%; padding:5px 9px; border-radius:6px; border:1px solid #374151; background:#0c0e12; color:#e4e6eb; font-size:12.5px; font-family:inherit; direction:auto;">${{escapeHtml(b.nt || '')}}</textarea>
            <button onclick="saveBookNoteAndTag(${{b.id}})" style="background:#00695c; color:#fff; width:100%; margin-top:4px; padding:5px; border-radius:6px; font-size:12px; font-weight:bold;">💾 Save Note &amp; Tag</button>
        </div>
        ${{snippetHtml}}
        <div class="insp-actions">
            ${{readerBtnHtml}}
            <a href="${{urlAttr}}" target="_blank" class="btn-primary">🚀 Open File</a>
            <button onclick="openInWindowsExplorer(${{b.id}})" class="btn-explorer">📂 Reveal in File Manager</button>
            <button onclick="cutAndMoveFile(${{b.id}})" class="btn-secondary">✂️ Cut (Move to Folder)</button>
            <button onclick="copyBookPath(${{b.id}})" class="btn-secondary">📋 Copy Path</button>
            <button onclick="deleteRealFile(${{b.id}})" class="btn-danger">🗑️ Delete File</button>
        </div>
    `;
    panel.classList.add('open');
}}

function saveBookNoteAndTag(id) {{
    const b = getBookById(id);
    if (!b) return;
    const tagVal = (document.getElementById('inspTagInput')?.value || '').trim();
    const noteVal = (document.getElementById('inspNoteInput')?.value || '').trim();
    b.tg = tagVal;
    b.nt = noteVal;
    b._q = `${{b.t || ''}} ${{b.e || ''}} ${{b.f || ''}} ${{b.dl || ''}} ${{b.dt || ''}} ${{b.tg || ''}} ${{b.nt || ''}} ${{b.sn || ''}}`.toLowerCase();
    callLocalBridge("save_note", {{ path: b.p, tag: tagVal, note: noteVal }}, "POST").then(res => {{
        if (res.status === "ok") {{
            alert("✅ Research Tag & Note saved permanently!");
        }} else {{
            alert("Saved locally in session (keep Studio running to save to database).");
        }}
    }}).catch(() => {{
        alert("Keep Studio App running in background to save notes permanently.");
    }});
}}

function closeInspector(shouldRender = true) {{
    document.getElementById('inspectorPanel').classList.remove('open');
    activeBookId = null;
    if (shouldRender) {{
        const prevActive = document.querySelector('.card.active-card');
        if (prevActive) prevActive.classList.remove('active-card');
    }}
}}

function openModal(id) {{
    const b = getBookById(id);
    if (!b) return;
    const urlAttr = safeUrl(b.u);

    document.getElementById('modalTitle').innerText = b.t;
    let previewHtml = `<img src="${{getThumbSrc(b)}}" style="max-width:100%; max-height:420px; border-radius:8px;">`;
    if (b.tp === 'pdf') {{
        previewHtml = `<iframe src="${{urlAttr}}" style="width:100%; height:440px; border:none; border-radius:8px;"></iframe>`;
    }} else if (b.tp === 'image') {{
        previewHtml = `<img src="${{urlAttr}}" style="max-width:100%; max-height:420px; border-radius:8px;">`;
    }} else if (b.tp === 'audio') {{
        previewHtml = `<audio controls autoplay style="width:95%;"><source src="${{urlAttr}}"></audio>`;
    }} else if (b.tp === 'video') {{
        previewHtml = `<video controls autoplay style="width:100%; max-height:420px;"><source src="${{urlAttr}}"></video>`;
    }} else {{
        previewHtml = `<div style="padding:18px; color:#e0e0e0; line-height:1.8; font-size:15px; max-height:430px; width:100%; overflow-y:auto; white-space:pre-wrap; direction:auto;">${{escapeHtml(b.sn || b.t)}}</div>`;
    }}

    const modalReaderBtn = ['pdf', 'word', 'presentation', 'text', 'code'].includes(b.tp)
        ? `<button onclick="forceCloseModal(); openClassicBookReader(${{b.id}})" class="btn-reader">📖 Open in Classic Book Reader</button>`
        : '';

    document.getElementById('modalBody').innerHTML = `
        <div class="modal-media">${{previewHtml}}</div>
        <div class="modal-details">
            <h3 style="margin-top:0; color:#fff; direction:auto;">${{escapeHtml(b.t)}}</h3>
            <p class="insp-row"><strong>Drive:</strong> ${{escapeHtml(b.dl)}}</p>
            <p class="insp-row"><strong>Date:</strong> ${{escapeHtml(b.dt || 'Unknown')}}</p>
            <p class="insp-row"><strong>Folder:</strong> ${{escapeHtml(b.f)}}</p>
            <p class="insp-row"><strong>Size:</strong> ${{b.s}} MB | <strong>Ext:</strong> ${{escapeHtml(b.e || '')}}</p>
            <p class="insp-row"><strong>Path:</strong> ${{escapeHtml(b.p)}}</p>
            <div class="insp-actions">
                ${{modalReaderBtn}}
                <a href="${{urlAttr}}" target="_blank" class="btn-primary">🚀 Open External</a>
                <button onclick="openInWindowsExplorer(${{b.id}})" class="btn-explorer">📂 Reveal in File Manager</button>
                <button onclick="copyBookPath(${{b.id}})" class="btn-secondary">📋 Copy Path</button>
            </div>
        </div>
    `;
    document.getElementById('modalOverlay').classList.add('open');
}}

function closeModal(event) {{
    if (event.target.id === 'modalOverlay') forceCloseModal();
}}

function forceCloseModal() {{
    document.getElementById('modalOverlay').classList.remove('open');
    document.getElementById('modalBody').innerHTML = '';
}}

/* ============================================================================
   REALISTIC 3D FLIP-BOOK READER (2-PAGE SPREAD, TRUE 3D LEAF, PREFETCH & OCR)
   ============================================================================ */
let areaSelectMode = false;
let isDraggingSelection = false;
let selStartX = 0, selStartY = 0;

function getTotalReaderPages() {{
    return readerTotalPdfPages > 0 ? readerTotalPdfPages : readerPages.length;
}}

function isTwoPageActive() {{
    return readerSpreadMode && readerZoomPercent === 100 && window.innerWidth >= 900 && getTotalReaderPages() > 1;
}}

function playPageFlipSound() {{
    if (!readerSoundEnabled) return;
    try {{
        const AC = window.AudioContext || window.webkitAudioContext;
        if (!AC) return;
        if (!audioCtx) audioCtx = new AC();
        if (audioCtx.state === 'suspended') audioCtx.resume();
        const dur = 0.22;
        const sampleRate = audioCtx.sampleRate;
        const buf = audioCtx.createBuffer(1, Math.floor(sampleRate * dur), sampleRate);
        const data = buf.getChannelData(0);
        for (let i = 0; i < data.length; i++) {{
            const t = i / data.length;
            const env = Math.sin(t * Math.PI) * Math.pow(1 - t, 1.3);
            data[i] = (Math.random() * 2 - 1) * env * 0.22;
        }}
        const src = audioCtx.createBufferSource();
        src.buffer = buf;
        const filter = audioCtx.createBiquadFilter();
        filter.type = 'bandpass';
        filter.frequency.setValueAtTime(1400, audioCtx.currentTime);
        filter.frequency.exponentialRampToValueAtTime(650, audioCtx.currentTime + dur);
        filter.Q.value = 0.9;
        const gain = audioCtx.createGain();
        gain.gain.setValueAtTime(0.45, audioCtx.currentTime);
        src.connect(filter);
        filter.connect(gain);
        gain.connect(audioCtx.destination);
        src.start();
    }} catch (e) {{}}
}}

function toggleFlipSound() {{
    readerSoundEnabled = !readerSoundEnabled;
    const btn = document.getElementById('soundToggleBtn');
    if (btn) btn.innerText = readerSoundEnabled ? '🔊 Sound: ON' : '🔇 Sound: OFF';
}}

function toggleSpreadMode() {{
    readerSpreadMode = !readerSpreadMode;
    updateSpreadButtonUI();
    if (readerCurrentBook) {{
        renderCurrentSpread('');
    }}
}}

function updateSpreadButtonUI() {{
    const btn = document.getElementById('spreadToggleBtn');
    if (btn) btn.innerText = readerSpreadMode ? '📖 2-Page Spread' : '📄 Single Page';
    const vp = document.getElementById('bookViewport');
    if (vp) vp.classList.toggle('single-mode', !isTwoPageActive());
}}

function fetchPdfPage(pageNum, signal = null, bookRef = readerCurrentBook) {{
    if (!bookRef || pageNum < 1) return Promise.resolve(null);
    if (bookRef === readerCurrentBook && readerTotalPdfPages > 0 && pageNum > readerTotalPdfPages) return Promise.resolve(null);
    const key = bookRef.p + '::' + pageNum;
    if (pdfPageCache.has(key)) {{
        const cached = pdfPageCache.get(key);
        pdfPageCache.delete(key);
        pdfPageCache.set(key, cached);
        return Promise.resolve(cached);
    }}
    if (pdfInflight.has(key)) {{
        return pdfInflight.get(key);
    }}
    const p = callLocalBridge("read_page", {{ path: bookRef.p, page: pageNum }}, "GET", {{ signal, timeoutMs: 15000 }}).then(res => {{
        pdfInflight.delete(key);
        if (res && res.status === "ok") {{
            if (readerCurrentBook && readerCurrentBook.p === bookRef.p) {{
                readerTotalPdfPages = res.total_pages;
            }}
            pdfPageCache.set(key, res);
            if (pdfPageCache.size > 60) {{
                const oldestKey = pdfPageCache.keys().next().value;
                pdfPageCache.delete(oldestKey);
            }}
            return res;
        }}
        return res;
    }}).catch(err => {{
        pdfInflight.delete(key);
        throw err;
    }});
    pdfInflight.set(key, p);
    return p;
}}

function prefetchAdjacentPdfPages(basePage1, mySession, myBook) {{
    if (!myBook || myBook.tp !== 'pdf' || myBook.on !== 1) return;
    if (prefetchTimer) {{
        clearTimeout(prefetchTimer);
        prefetchTimer = null;
    }}
    if (prefetchAbortController) {{
        try {{ prefetchAbortController.abort(); }} catch (e) {{}}
    }}
    prefetchAbortController = new AbortController();
    const sig = prefetchAbortController.signal;
    const total = readerTotalPdfPages || 1;
    const targets = isTwoPageActive()
        ? [basePage1 + 2, basePage1 + 3, basePage1 - 1]
        : [basePage1 + 1, basePage1 + 2, basePage1 - 1];

    prefetchTimer = setTimeout(async () => {{
        prefetchTimer = null;
        for (const p of targets) {{
            if (mySession !== readerSessionId || sig.aborted) return;
            if (p < 1 || p > total) continue;
            const k = myBook.p + '::' + p;
            if (pdfPageCache.has(k)) continue;
            try {{
                await fetchPdfPage(p, sig, myBook);
            }} catch (e) {{
                if (e && e.name === 'AbortError') return;
            }}
        }}
    }}, 150);
}}

function buildPdfHalfHtml(res) {{
    if (!res) {{
        return `<div style="opacity:0.35; font-size:14px; text-align:center;">— End of Book —</div>`;
    }}
    if (res.status !== "ok") {{
        return `<div style="padding:24px; color:#b71c1c;">Error loading page: ${{escapeHtml(res.message || 'Unknown error')}}</div>`;
    }}
    const isFit = (readerZoomPercent === 100);
    const imgStyle = isFit
        ? 'max-width:100%; max-height:calc(100vh - 175px); width:auto; height:auto; border-radius:3px; box-shadow:0 3px 14px rgba(0,0,0,0.22); display:block; margin:0 auto;'
        : `max-width:none; max-height:none; width:${{readerZoomPercent}}%; height:auto; border-radius:3px; box-shadow:0 3px 14px rgba(0,0,0,0.22); display:inline-block;`;
    return `
        <div class="selection-stage ${{areaSelectMode ? 'select-active' : ''}}" data-page-num="${{res.page}}" style="${{isFit ? '' : 'display:inline-block; min-width:100%; text-align:center;'}}">
            <img class="reader-pdf-img" draggable="false" src="data:image/jpeg;base64,${{res.img}}" style="${{imgStyle}}">
            <div class="marquee-rect"></div>
        </div>
        <div class="page-folio-num">— ${{res.page}} / ${{res.total_pages}} —</div>`;
}}

function buildTextHalfHtml(pageIdx0) {{
    if (pageIdx0 < 0 || pageIdx0 >= readerPages.length) {{
        return `<div style="opacity:0.35; font-size:14px; text-align:center; margin-top:40%;">— End of Book —</div>`;
    }}
    return `
        <div style="white-space:pre-wrap; flex:1;">${{escapeHtml(readerPages[pageIdx0])}}</div>
        <div class="page-folio-num">— ${{pageIdx0 + 1}} / ${{readerPages.length}} —</div>`;
}}

function getThemeFaceClass() {{
    if (readerTheme === 'sepia') return 'theme-sepia';
    if (readerTheme === 'night') return 'theme-night';
    return '';
}}

function run3DFlipAnimation(flipVisualDir, frontHtml, backHtml, isPdfMode, onFinish) {{
    const frame = document.getElementById('bookPagesFrame');
    if (!frame) {{ onFinish(); return; }}
    frame.querySelectorAll('.flip-leaf-3d').forEach(el => el.remove());

    const leaf = document.createElement('div');
    const isFromRight = (flipVisualDir === 'right-to-left');
    const dirCls = readerIsRTL ? 'rtl-book' : 'ltr-book';
    const themeCls = getThemeFaceClass();
    const modeCls = isPdfMode ? 'pdf-mode' : '';

    leaf.className = 'flip-leaf-3d ' + (isFromRight ? 'origin-left flip-anim-rtl' : 'origin-right flip-anim-ltr');
    const frontShade = isFromRight
        ? 'linear-gradient(90deg, rgba(0,0,0,0.22), transparent 28%, rgba(255,255,255,0.12) 85%, rgba(0,0,0,0.08))'
        : 'linear-gradient(270deg, rgba(0,0,0,0.22), transparent 28%, rgba(255,255,255,0.12) 85%, rgba(0,0,0,0.08))';
    const backShade = isFromRight
        ? 'linear-gradient(270deg, rgba(0,0,0,0.24), transparent 32%, rgba(255,255,255,0.1))'
        : 'linear-gradient(90deg, rgba(0,0,0,0.24), transparent 32%, rgba(255,255,255,0.1))';

    leaf.innerHTML = `
        <div class="flip-face flip-face-front ${{dirCls}} ${{themeCls}} ${{modeCls}}">
            ${{frontHtml}}
            <div class="flip-face-shade" style="background:${{frontShade}};"></div>
        </div>
        <div class="flip-face flip-face-back ${{dirCls}} ${{themeCls}} ${{modeCls}}">
            ${{backHtml}}
            <div class="flip-face-shade" style="background:${{backShade}};"></div>
        </div>`;

    frame.appendChild(leaf);
    playPageFlipSound();
    readerIsFlipping = true;

    let done = false;
    const cleanup = () => {{
        if (done) return;
        done = true;
        if (leaf.parentNode) leaf.remove();
        readerIsFlipping = false;
        onFinish();
    }};
    leaf.addEventListener('animationend', cleanup, {{ once: true }});
    setTimeout(cleanup, 620);
}}

function toggleAreaSelectMode() {{
    areaSelectMode = !areaSelectMode;
    const btn = document.getElementById('selectAreaBtn');
    const stages = document.querySelectorAll('.selection-stage');
    if (areaSelectMode) {{
        btn.style.background = '#ff9800';
        btn.style.color = '#000';
        btn.innerText = '✂️ Drag on Page...';
        stages.forEach(s => s.classList.add('select-active'));
    }} else {{
        btn.style.background = '#d84315';
        btn.style.color = '#fff';
        btn.innerText = '✂️ Select Area';
        stages.forEach(s => s.classList.remove('select-active'));
    }}
}}

function openClassicBookReader(id) {{
    const b = getBookById(id);
    if (!b) return;

    readerSessionId += 1;
    readerRenderSeq += 1;
    abortReaderRequests();
    const frame = document.getElementById('bookPagesFrame');
    if (frame) frame.querySelectorAll('.flip-leaf-3d').forEach(el => el.remove());

    readerCurrentBook = b;
    readerZoomPercent = 100;
    areaSelectMode = false;
    readerIsFlipping = false;

    const leftEl = document.getElementById('bookLeftPage');
    const rightEl = document.getElementById('bookRightPage');
    if (leftEl) leftEl.innerHTML = `<div style="text-align:center; padding:48px 20px; color:#6d4c41; font-size:16px;">⏳ Loading <strong>${{escapeHtml(b.t)}}</strong>...</div>`;
    if (rightEl) rightEl.innerHTML = '';

    const selBtn = document.getElementById('selectAreaBtn');
    if (selBtn) {{
        selBtn.style.background = '#d84315';
        selBtn.style.color = '#fff';
        selBtn.innerText = '✂️ Select Area';
    }}
    document.getElementById('zoomLabelBtn').innerText = "100% Fit";
    document.getElementById('readerBookTitle').innerText = b.t;
    document.getElementById('readerExternalLink').href = safeFileUrlRaw(b.u);
    document.getElementById('readerQuoteBox').classList.remove('open');
    const imgDiv = document.getElementById('croppedImgPreview');
    if (imgDiv) {{ imgDiv.style.display = 'none'; imgDiv.innerHTML = ''; }}

    readerIsRTL = isUrduText(b.t + " " + (b.sn || ""));
    applyReaderDirectionUI();
    setReaderTheme(readerTheme);

    const savedPage = Math.max(1, parseInt(localStorage.getItem("bookmark_" + b.p) || "1", 10) || 1);

    if (b.tp === 'pdf' && b.on === 1) {{
        readerTotalPdfPages = Math.max(1, b.pg || 1);
        readerPageIndex = Math.max(0, Math.min(readerTotalPdfPages - 1, savedPage - 1));
        updateSpreadButtonUI();
        document.getElementById('bookReaderOverlay').classList.add('open');
        renderCurrentSpread('');
        return;
    }}

    readerTotalPdfPages = 0;
    const rawText = (b.sn && b.sn.trim().length > 10)
        ? b.sn
        : `Title: ${{b.t}}\\nFolder: ${{b.f}}\\nPages/Slides: ${{b.pg}}\\n\\n(Click "↗ External" on the top right to open this file externally.)`;

    readerPages = [];
    const words = rawText.split(/\\s+/);
    let currentChunk = [];
    let charLen = 0;
    for (const w of words) {{
        currentChunk.push(w);
        charLen += w.length + 1;
        if (charLen >= 900) {{
            readerPages.push(currentChunk.join(" "));
            currentChunk = [];
            charLen = 0;
        }}
    }}
    if (currentChunk.length > 0) readerPages.push(currentChunk.join(" "));
    if (readerPages.length === 0) readerPages.push(rawText);

    readerPageIndex = Math.min(readerPages.length - 1, Math.max(0, savedPage - 1));
    updateSpreadButtonUI();
    document.getElementById('bookReaderOverlay').classList.add('open');
    renderCurrentSpread('');
}}

function renderCurrentSpread(flipVisualDir = '') {{
    const leftEl = document.getElementById('bookLeftPage');
    const rightEl = document.getElementById('bookRightPage');
    const vp = document.getElementById('bookViewport');
    if (!leftEl || !rightEl || !vp || !readerCurrentBook) return;

    const mySession = readerSessionId;
    const mySeq = ++readerRenderSeq;
    const myBook = readerCurrentBook;
    abortReaderRequests();
    readerAbortController = new AbortController();
    const mySignal = readerAbortController.signal;

    const twoPage = isTwoPageActive();
    vp.classList.toggle('single-mode', !twoPage);

    if (twoPage && readerPageIndex % 2 === 1) {{
        readerPageIndex = Math.max(0, readerPageIndex - 1);
    }}

    const oldLeftHtml = leftEl.innerHTML;
    const oldRightHtml = rightEl.innerHTML;
    const isPdf = (readerTotalPdfPages > 0);
    const total = getTotalReaderPages();
    const p1 = readerPageIndex + 1;
    const p2 = twoPage && (p1 + 1 <= total) ? (p1 + 1) : null;

    const isZoomedPdf = isPdf && readerZoomPercent !== 100;
    leftEl.classList.toggle('pdf-mode', isPdf);
    rightEl.classList.toggle('pdf-mode', isPdf);
    leftEl.classList.toggle('zoomed-mode', isZoomedPdf);
    rightEl.classList.toggle('zoomed-mode', isZoomedPdf);

    if (isPdf) {{
        const promises = [
            fetchPdfPage(p1, mySignal, myBook),
            p2 ? fetchPdfPage(p2, mySignal, myBook) : Promise.resolve(null)
        ];
        Promise.all(promises).then(([res1, res2]) => {{
            if (mySession !== readerSessionId || mySeq !== readerRenderSeq) return;
            const html1 = buildPdfHalfHtml(res1);
            const html2 = p2 ? buildPdfHalfHtml(res2) : buildPdfHalfHtml(null);
            const newLeftHtml = twoPage ? (readerIsRTL ? html2 : html1) : html1;
            const newRightHtml = twoPage ? (readerIsRTL ? html1 : html2) : '';

            const applyFinal = () => {{
                if (mySession !== readerSessionId || mySeq !== readerRenderSeq) return;
                leftEl.innerHTML = newLeftHtml;
                rightEl.innerHTML = newRightHtml;
                leftEl.scrollTop = 0;
                rightEl.scrollTop = 0;
                bindMarqueeEvents();
                updateReaderBadgeAndSession(p1, p2, readerTotalPdfPages);
                prefetchAdjacentPdfPages(p1, mySession, myBook);
            }};

            if (flipVisualDir && oldLeftHtml) {{
                if (twoPage) {{
                    if (flipVisualDir === 'right-to-left') {{
                        rightEl.innerHTML = newRightHtml;
                        run3DFlipAnimation('right-to-left', oldRightHtml, newLeftHtml, true, applyFinal);
                    }} else {{
                        leftEl.innerHTML = newLeftHtml;
                        run3DFlipAnimation('left-to-right', oldLeftHtml, newRightHtml, true, applyFinal);
                    }}
                }} else {{
                    leftEl.innerHTML = newLeftHtml;
                    run3DFlipAnimation(flipVisualDir, oldLeftHtml, newLeftHtml, true, applyFinal);
                }}
            }} else {{
                applyFinal();
            }}
        }}).catch(err => {{
            if ((err && err.name === 'AbortError') || mySession !== readerSessionId || mySeq !== readerRenderSeq) return;
            vp.classList.add('single-mode');
            leftEl.classList.remove('zoomed-mode');
            const pdfDirectUrl = safeUrl(myBook.u) + `#page=${{p1}}&zoom=${{readerZoomPercent}}`;
            leftEl.innerHTML = `
                <div style="width:100%; height:100%; display:flex; flex-direction:column;">
                    <div style="background:rgba(0,137,123,0.14); color:#00695c; padding:5px 12px; font-size:12.5px; border-radius:6px; margin-bottom:6px; display:flex; justify-content:space-between; align-items:center; direction:ltr;">
                        <span>📖 <strong>Standalone Browser PDF Mode</strong> (Background Studio Bridge is offline — full book loaded directly)</span>
                        <a href="${{safeUrl(myBook.u)}}" target="_blank" style="color:#1565c0; font-weight:bold;">Open Full Tab ↗</a>
                    </div>
                    <iframe src="${{pdfDirectUrl}}" style="width:100%; flex:1; border:none; border-radius:6px; background:#fff;"></iframe>
                </div>`;
            rightEl.innerHTML = '';
            updateReaderBadgeAndSession(p1, null, readerTotalPdfPages);
        }});
        return;
    }}

    const fontPx = Math.round(19 * (readerZoomPercent / 100)) + 'px';
    leftEl.style.fontSize = fontPx;
    rightEl.style.fontSize = fontPx;

    const html1 = buildTextHalfHtml(readerPageIndex);
    const html2 = p2 ? buildTextHalfHtml(readerPageIndex + 1) : buildTextHalfHtml(-1);
    const newLeftHtml = twoPage ? (readerIsRTL ? html2 : html1) : html1;
    const newRightHtml = twoPage ? (readerIsRTL ? html1 : html2) : '';

    const applyFinal = () => {{
        leftEl.innerHTML = newLeftHtml;
        rightEl.innerHTML = newRightHtml;
        leftEl.scrollTop = 0;
        rightEl.scrollTop = 0;
        updateReaderBadgeAndSession(p1, p2, readerPages.length);
    }};

    if (flipVisualDir && oldLeftHtml) {{
        if (twoPage) {{
            if (flipVisualDir === 'right-to-left') {{
                rightEl.innerHTML = newRightHtml;
                run3DFlipAnimation('right-to-left', oldRightHtml, newLeftHtml, false, applyFinal);
            }} else {{
                leftEl.innerHTML = newLeftHtml;
                run3DFlipAnimation('left-to-right', oldLeftHtml, newRightHtml, false, applyFinal);
            }}
        }} else {{
            leftEl.innerHTML = newLeftHtml;
            run3DFlipAnimation(flipVisualDir, oldLeftHtml, newLeftHtml, false, applyFinal);
        }}
    }} else {{
        applyFinal();
    }}
}}

function updateReaderBadgeAndSession(p1, p2, total) {{
    const badge = document.getElementById('readerPageBadge');
    if (badge) {{
        badge.innerText = p2 ? `Pages ${{p1}}–${{p2}} of ${{total}}` : `Page ${{p1}} of ${{total}}`;
    }}
    if (readerCurrentBook) saveReadingSession(readerCurrentBook, p1);
}}

function bindMarqueeEvents() {{
    const stages = document.querySelectorAll('.selection-stage');
    stages.forEach(stage => {{
        const rectEl = stage.querySelector('.marquee-rect');
        if (!rectEl) return;

        stage.onmousedown = (e) => {{
            if (!areaSelectMode) return;
            e.preventDefault();
            e.stopPropagation();
            const bounds = stage.getBoundingClientRect();
            selStartX = e.clientX - bounds.left;
            selStartY = e.clientY - bounds.top;
            isDraggingSelection = true;
            rectEl.style.left = selStartX + 'px';
            rectEl.style.top = selStartY + 'px';
            rectEl.style.width = '0px';
            rectEl.style.height = '0px';
            rectEl.style.display = 'block';
        }};

        stage.onmousemove = (e) => {{
            if (!isDraggingSelection) return;
            const bounds = stage.getBoundingClientRect();
            const currX = Math.max(0, Math.min(bounds.width, e.clientX - bounds.left));
            const currY = Math.max(0, Math.min(bounds.height, e.clientY - bounds.top));
            rectEl.style.left = Math.min(selStartX, currX) + 'px';
            rectEl.style.top = Math.min(selStartY, currY) + 'px';
            rectEl.style.width = Math.abs(currX - selStartX) + 'px';
            rectEl.style.height = Math.abs(currY - selStartY) + 'px';
        }};

        stage.onmouseup = (e) => {{
            if (!isDraggingSelection) return;
            isDraggingSelection = false;
            const bounds = stage.getBoundingClientRect();
            const endX = Math.max(0, Math.min(bounds.width, e.clientX - bounds.left));
            const endY = Math.max(0, Math.min(bounds.height, e.clientY - bounds.top));
            rectEl.style.display = 'none';

            if (Math.abs(endX - selStartX) < 12 || Math.abs(endY - selStartY) < 12) return;

            const x1 = selStartX / bounds.width;
            const y1 = selStartY / bounds.height;
            const x2 = endX / bounds.width;
            const y2 = endY / bounds.height;
            const pNum = parseInt(stage.getAttribute('data-page-num') || String(readerPageIndex + 1), 10);

            toggleAreaSelectMode();
            const box = document.getElementById('readerQuoteBox');
            const ta = document.getElementById('readerQuoteTextarea');
            const imgDiv = document.getElementById('croppedImgPreview');
            box.classList.add('open');
            ta.value = "⏳ Cropping selected area & extracting text...";

            callLocalBridge("crop_ocr_area", {{ path: readerCurrentBook.p, page: pNum, x1, y1, x2, y2 }}).then(res => {{
                if (res.status === "ok") {{
                    if (imgDiv) {{
                        imgDiv.style.display = 'block';
                        imgDiv.innerHTML = `<img src="data:image/png;base64,${{res.crop_img}}" style="max-height:140px; border:1px solid #ffd54f; border-radius:6px;"><br>
                        <a href="data:image/png;base64,${{res.crop_img}}" download="Excerpt_${{escapeHtml(readerCurrentBook.t.slice(0,20))}}_P${{pNum}}.png" style="color:#80cbc4; font-size:12.5px;">📥 Download Selected Excerpt as Image (.png)</a>`;
                    }}
                    ta.value = res.text || "(Image excerpt cropped! Install Tesseract Urdu OCR to auto-convert scanned image text into editable words.)";
                }}
            }});
        }};
    }});
}}

function closeBookReader() {{
    readerSessionId += 1;
    readerRenderSeq += 1;
    abortReaderRequests();
    readerIsFlipping = false;
    const frame = document.getElementById('bookPagesFrame');
    if (frame) frame.querySelectorAll('.flip-leaf-3d').forEach(el => el.remove());
    const leftEl = document.getElementById('bookLeftPage');
    const rightEl = document.getElementById('bookRightPage');
    if (leftEl) leftEl.innerHTML = '';
    if (rightEl) rightEl.innerHTML = '';
    document.getElementById('bookReaderOverlay').classList.remove('open');
    document.getElementById('readerQuoteBox').classList.remove('open');
}}

function applyReaderDirectionUI() {{
    const leftEl = document.getElementById('bookLeftPage');
    const rightEl = document.getElementById('bookRightPage');
    const vp = document.getElementById('bookViewport');
    const btn = document.getElementById('dirToggleBtn');
    [leftEl, rightEl].forEach(el => {{
        if (!el) return;
        el.classList.toggle('rtl-book', readerIsRTL);
        el.classList.toggle('ltr-book', !readerIsRTL);
    }});
    if (vp) vp.classList.toggle('rtl-book-wrap', readerIsRTL);
    if (btn) btn.innerText = readerIsRTL ? "Direction: Urdu / RTL" : "Direction: English / LTR";
}}

function toggleReaderDirection() {{
    readerIsRTL = !readerIsRTL;
    applyReaderDirectionUI();
    if (readerCurrentBook) renderCurrentSpread('');
}}

function zoomReader(delta) {{
    const next = readerZoomPercent + delta;
    if ((readerZoomPercent < 100 && next > 100) || (readerZoomPercent > 100 && next < 100)) {{
        readerZoomPercent = 100;
    }} else {{
        readerZoomPercent = Math.min(300, Math.max(50, next));
    }}
    applyReaderZoom();
}}

function resetReaderZoom() {{
    readerZoomPercent = 100;
    applyReaderZoom();
}}

function applyReaderZoom() {{
    document.getElementById('zoomLabelBtn').innerText = readerZoomPercent === 100 ? "100% Fit" : (readerZoomPercent + "%");
    updateSpreadButtonUI();
    if (readerCurrentBook) {{
        renderCurrentSpread('');
    }}
}}

function setReaderTheme(theme) {{
    readerTheme = theme;
    const leftEl = document.getElementById('bookLeftPage');
    const rightEl = document.getElementById('bookRightPage');
    const vp = document.getElementById('bookViewport');
    [leftEl, rightEl].forEach(el => {{
        if (!el) return;
        el.classList.remove('theme-sepia', 'theme-night');
        if (theme === 'sepia') el.classList.add('theme-sepia');
        if (theme === 'night') el.classList.add('theme-night');
    }});
    if (vp) vp.classList.toggle('theme-night-cover', theme === 'night');
}}

function jumpReaderPage() {{
    const val = parseInt(document.getElementById('readerJumpInput').value, 10);
    const maxP = getTotalReaderPages();
    if (!isNaN(val) && val >= 1 && val <= maxP) {{
        const targetIdx = val - 1;
        const goingForward = targetIdx >= readerPageIndex;
        const flipDir = readerIsRTL
            ? (goingForward ? 'left-to-right' : 'right-to-left')
            : (goingForward ? 'right-to-left' : 'left-to-right');
        readerPageIndex = isTwoPageActive() ? (targetIdx - (targetIdx % 2)) : targetIdx;
        renderCurrentSpread(flipDir);
    }} else {{
        alert(`Enter a page number between 1 and ${{maxP}}.`);
    }}
}}

function nextReaderPage() {{
    if (readerIsFlipping) return;
    const step = isTwoPageActive() ? 2 : 1;
    const maxP = getTotalReaderPages();
    if (readerPageIndex + step < maxP) {{
        readerPageIndex += step;
        const flipDir = readerIsRTL ? 'left-to-right' : 'right-to-left';
        renderCurrentSpread(flipDir);
    }}
}}

function prevReaderPage() {{
    if (readerIsFlipping) return;
    const step = isTwoPageActive() ? 2 : 1;
    if (readerPageIndex > 0) {{
        readerPageIndex = Math.max(0, readerPageIndex - step);
        const flipDir = readerIsRTL ? 'right-to-left' : 'left-to-right';
        renderCurrentSpread(flipDir);
    }}
}}

function readerStepLeft() {{
    if (readerIsRTL) nextReaderPage();
    else prevReaderPage();
}}

function readerStepRight() {{
    if (readerIsRTL) prevReaderPage();
    else nextReaderPage();
}}

function copyCurrentCitation() {{
    if (!readerCurrentBook) return;
    const pNum = readerPageIndex + 1;
    const citation = isUrduText(readerCurrentBook.t)
        ? `حوالہ: ${{readerCurrentBook.t}}، صفحہ ${{pNum}} (فولڈر: ${{readerCurrentBook.f}})`
        : `Citation: ${{readerCurrentBook.t}}, Page ${{pNum}} (Folder: ${{readerCurrentBook.f}})`;
    copyTextSafe(citation).then(() => alert("Copied to clipboard:\\n\\n" + citation));
}}

function saveReaderBookmark() {{
    if (!readerCurrentBook) return;
    const pNum = readerPageIndex + 1;
    localStorage.setItem("bookmark_" + readerCurrentBook.p, String(pNum));
    alert(`🔖 Bookmark saved at Page ${{pNum}} for "${{readerCurrentBook.t}}"!`);
}}

function extractCurrentPageText() {{
    if (!readerCurrentBook) return;
    const pNum = readerPageIndex + 1;
    const box = document.getElementById('readerQuoteBox');
    const ta = document.getElementById('readerQuoteTextarea');
    box.classList.add('open');

    if (readerTotalPdfPages > 0) {{
        ta.value = "⏳ Extracting text / running Urdu-English OCR on Page " + pNum + "...";
        callLocalBridge("extract_page_text", {{ path: readerCurrentBook.p, page: pNum }}).then(res => {{
            ta.value = res.text || "(No selectable text found on this scanned page. Install Tesseract OCR for Urdu extraction.)";
        }}).catch(() => {{
            ta.value = "Keep Studio App running in background to extract text from PDF pages.";
        }});
    }} else {{
        ta.value = readerPages[readerPageIndex] || "";
    }}
}}

function copyQuoteWithCitation() {{
    const ta = document.getElementById('readerQuoteTextarea');
    const selected = ta.value.substring(ta.selectionStart, ta.selectionEnd).trim() || ta.value.trim();
    const pNum = readerPageIndex + 1;
    const ref = isUrduText(readerCurrentBook.t)
        ? `«${{selected}}»\\n— (${{readerCurrentBook.t}}، صفحہ ${{pNum}})`
        : `"${{selected}}"\\n— (${{readerCurrentBook.t}}, p. ${{pNum}})`;
    copyTextSafe(ref).then(() => alert("Quote & Citation copied to clipboard!"));
}}

function saveQuoteToFile() {{
    const ta = document.getElementById('readerQuoteTextarea');
    const selected = ta.value.substring(ta.selectionStart, ta.selectionEnd).trim() || ta.value.trim();
    const pNum = readerPageIndex + 1;
    const content = `Book: ${{readerCurrentBook.t}}\\nPage: ${{pNum}}\\nPath: ${{readerCurrentBook.p}}\\n----------------------------------------\\n${{selected}}\\n`;
    const blob = new Blob([content], {{ type: 'text/plain;charset=utf-8' }});
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `Quote_${{readerCurrentBook.t.slice(0, 25)}}_P${{pNum}}.txt`;
    a.click();
}}

document.addEventListener('keydown', (e) => {{
    if (!document.getElementById('bookReaderOverlay').classList.contains('open')) return;
    if (document.activeElement.tagName === 'INPUT' || document.activeElement.tagName === 'TEXTAREA') return;
    if (e.key === 'ArrowLeft') readerStepLeft();
    else if (e.key === 'ArrowRight') readerStepRight();
    else if (e.key === 'Escape') closeBookReader();
}});

const readerStageEl = document.getElementById('readerStage');
readerStageEl.addEventListener('touchstart', e => {{
    touchStartX = e.changedTouches[0].screenX;
}}, {{ passive: true }});

readerStageEl.addEventListener('touchend', e => {{
    const diff = e.changedTouches[0].screenX - touchStartX;
    if (Math.abs(diff) > 45) {{
        if (diff < 0) readerStepRight();
        else readerStepLeft();
    }}
}}, {{ passive: true }});

let panTargetEl = null;
let panStartX = 0, panStartY = 0, panScrollLeft = 0, panScrollTop = 0;

readerStageEl.addEventListener('wheel', e => {{
    if (!document.getElementById('bookReaderOverlay').classList.contains('open')) return;
    if (e.ctrlKey || e.metaKey) {{
        e.preventDefault();
        zoomReader(e.deltaY < 0 ? 15 : -15);
    }}
}}, {{ passive: false }});

readerStageEl.addEventListener('dblclick', e => {{
    if (areaSelectMode || e.target.closest('button') || e.target.closest('input')) return;
    readerZoomPercent = (readerZoomPercent === 100) ? 160 : 100;
    applyReaderZoom();
}});

readerStageEl.addEventListener('mousedown', e => {{
    if (areaSelectMode || e.button !== 0 || e.target.closest('button') || e.target.closest('input')) return;
    if (readerZoomPercent !== 100) {{
        const half = e.target.closest('.book-half');
        if (half) {{
            panTargetEl = half;
            panStartX = e.clientX;
            panStartY = e.clientY;
            panScrollLeft = half.scrollLeft;
            panScrollTop = half.scrollTop;
            return;
        }}
    }}
    dragStartX = e.clientX;
    dragActive = true;
}});

readerStageEl.addEventListener('mousemove', e => {{
    if (panTargetEl) {{
        panTargetEl.scrollLeft = panScrollLeft - (e.clientX - panStartX);
        panTargetEl.scrollTop = panScrollTop - (e.clientY - panStartY);
    }}
}});

readerStageEl.addEventListener('mouseup', e => {{
    if (panTargetEl) {{
        panTargetEl = null;
        return;
    }}
    if (!dragActive || areaSelectMode) {{ dragActive = false; return; }}
    dragActive = false;
    const diff = e.clientX - dragStartX;
    if (Math.abs(diff) > 65) {{
        if (diff < 0) readerStepRight();
        else readerStepLeft();
    }}
}});

window.addEventListener('resize', () => {{
    if (document.getElementById('bookReaderOverlay').classList.contains('open') && readerCurrentBook) {{
        updateSpreadButtonUI();
    }}
}});

/* AUTO-BIBLIOGRAPHY GENERATOR */
function generateBibliography(onlySelected) {{
    const books = window.LIBRARY_BOOKS || [];
    const pool = onlySelected && selectedIds.size > 0
        ? books.filter(b => selectedIds.has(b.id))
        : filteredBooks;

    if (pool.length === 0) {{
        alert("No items available to generate a bibliography.");
        return;
    }}

    const bibItems = pool.map(b => ({{
        t: b.t || '',
        f: b.f || '',
        p: b.p || '',
        pg: b.pg || 0,
        yr: b.yr || '',
        dt: b.dt || '',
        tp: b.tp || '',
        dl: b.dl || '',
        tg: b.tg || '',
        nt: b.nt || '',
        isUrdu: isUrduText(b.t)
    }}));

    const bibPayload = {{
        generatedAt: new Date().toLocaleString(),
        sourceLabel: DB_DISPLAY_NAME + (onlySelected && selectedIds.size > 0 ? " (Selected Items)" : " (Filtered Library)"),
        items: bibItems
    }};

    const safePayloadJson = JSON.stringify(bibPayload)
        .replace(/</g, String.fromCharCode(92) + 'u003c')
        .replace(/\\u2028/g, String.fromCharCode(92) + 'u2028')
        .replace(/\\u2029/g, String.fromCharCode(92) + 'u2029');

    const bibHtml = [
        '<!DOCTYPE html>',
        '<html lang="en">',
        '<head>',
        '<meta charset="UTF-8">',
        '<meta name="viewport" content="width=device-width, initial-scale=1.0">',
        '<meta http-equiv="Content-Security-Policy" content="default-src \\'none\\'; script-src \\'unsafe-inline\\'; style-src \\'unsafe-inline\\'; img-src data:; base-uri \\'none\\'; form-action \\'none\\';">',
        '<title>Academic Bibliography — Dr. Farooq Hussain Shah Research Studio</title>',
        '<style>',
        '  * {{ box-sizing: border-box; }}',
        '  body {{ font-family: "Georgia", "Jameel Noori Nastaleeq", Tahoma, serif; background: #f8fafc; color: #111827; margin: 0; padding: 20px; line-height: 1.85; }}',
        '  .bib-shell {{ max-width: 960px; margin: 0 auto; background: #ffffff; border: 1px solid #e2e8f0; border-radius: 14px; padding: 26px 32px; box-shadow: 0 10px 30px rgba(15, 23, 42, 0.08); }}',
        '  .toolbar-bib {{ display: flex; gap: 10px; flex-wrap: wrap; align-items: center; margin-bottom: 10px; background: #f1f5f9; padding: 12px 14px; border-radius: 10px; border: 1px solid #cbd5e1; position: sticky; top: 8px; z-index: 20; }}',
        '  .print-options-bar {{ display: flex; gap: 12px; flex-wrap: wrap; align-items: center; margin-bottom: 20px; background: #f8fafc; padding: 9px 14px; border-radius: 10px; border: 1px dashed #cbd5e1; font-size: 13px; color: #334155; }}',
        '  .print-options-bar label {{ display: inline-flex; align-items: center; gap: 5px; cursor: pointer; font-weight: 600; }}',
        '  .bib-search-wrap {{ position: relative; flex: 1; min-width: 240px; display: flex; align-items: center; gap: 6px; }}',
        '  .bib-search {{ width: 100%; padding: 9px 14px; border-radius: 20px; border: 1.5px solid #0d9488; font-size: 14.5px; outline: none; background: #fff; color: #111; }}',
        '  .bib-search:focus {{ box-shadow: 0 0 0 3px rgba(13, 148, 136, 0.18); }}',
        '  .bib-select, .bib-heading-input {{ padding: 7px 11px; border-radius: 8px; border: 1px solid #cbd5e1; background: #fff; font-size: 13px; color: #0f172a; }}',
        '  .bib-heading-input {{ min-width: 240px; flex: 1; }}',
        '  .bib-btn-act {{ border: none; padding: 8px 14px; border-radius: 8px; font-size: 13.5px; cursor: pointer; font-weight: bold; transition: transform 0.12s ease, filter 0.12s ease; display: inline-flex; align-items: center; gap: 5px; }}',
        '  .bib-btn-act:hover {{ transform: translateY(-1px); filter: brightness(1.08); }}',
        '  .bib-btn-act:active {{ transform: translateY(0); }}',
        '  .clear-btn {{ background: #64748b; color: #fff; display: none; padding: 7px 10px; }}',
        '  .print-btn {{ background: #00897b; color: #fff; }}',
        '  .copy-btn {{ background: #1565c0; color: #fff; }}',
        '  .word-btn {{ background: #4527a0; color: #fff; }}',
        '  .match-badge {{ font-size: 13px; font-weight: bold; color: #0f766e; background: #ccfbf1; padding: 5px 11px; border-radius: 999px; white-space: nowrap; }}',
        '  .banner {{ text-align: center; border-bottom: 2px solid #1e293b; padding-bottom: 14px; margin-bottom: 22px; }}',
        '  .banner h1 {{ margin: 0 0 6px 0; font-size: 24px; color: #0f172a; }}',
        '  .banner p {{ margin: 4px 0; font-size: 13.5px; color: #334155; }}',
        '  .urdu-sec {{ direction: rtl; text-align: right; font-family: "Jameel Noori Nastaleeq", Tahoma, serif; font-size: 20px; margin-bottom: 32px; }}',
        '  .eng-sec {{ direction: ltr; text-align: left; font-size: 15.5px; }}',
        '  h2 {{ color: #0f766e; border-bottom: 1px solid #cbd5e1; padding-bottom: 5px; margin-top: 10px; }}',
        '  ol {{ padding-inline-start: 26px; }}',
        '  li.bib-item {{ margin-bottom: 12px; padding: 6px 10px; border-radius: 6px; border-bottom: 1px solid #f1f5f9; }}',
        '  li.bib-item:hover {{ background: #f8fafc; }}',
        '  .bib-meta {{ color: #334155; }}',
        '  .bib-note {{ font-size: 0.88em; color: #1e40af; margin-top: 2px; }}',
        '  .bib-path {{ font-size: 12px; color: #64748b; word-break: break-all; margin-top: 2px; }}',
        '  mark {{ background: #fde047; color: #000; padding: 0 3px; border-radius: 3px; font-weight: bold; }}',
        '  .empty-state {{ display: none; text-align: center; padding: 36px 20px; color: #64748b; border: 1px dashed #cbd5e1; border-radius: 10px; margin-top: 16px; font-size: 15px; }}',
        '  @page {{ margin: 16mm 15mm; }}',
        '  @media print {{',
        '    body {{ background: #fff; padding: 0; color: #000; }}',
        '    .bib-shell {{ max-width: none; border: none; box-shadow: none; padding: 0; border-radius: 0; }}',
        '    .toolbar-bib, .print-options-bar {{ display: none !important; }}',
        '    h2 {{ color: #000; border-bottom: 1.5px solid #333; break-after: avoid; page-break-after: avoid; }}',
        '    li.bib-item {{ break-inside: avoid; page-break-inside: avoid; border-bottom: 1px solid #e5e7eb; padding: 4px 0; }}',
        '    body:not(.print-marks) mark {{ background: transparent; color: inherit; padding: 0; font-weight: inherit; }}',
        '    .bib-path {{ color: #444; }}',
        '  }}',
        '</style>',
        '</head>',
        '<body>',
        '<div class="bib-shell">',
        '  <div class="toolbar-bib">',
        '    <div class="bib-search-wrap">',
        '      <input type="text" id="bibSearchBox" class="bib-search" placeholder="🔍 Search title, folder, year, tag, note, or path (Urdu / English)...">',
        '      <button type="button" id="bibClearSearchBtn" class="bib-btn-act clear-btn" title="Clear search">✖</button>',
        '    </div>',
        '    <select id="bibLangFilter" class="bib-select" title="Filter language section">',
        '      <option value="all">All Languages</option>',
        '      <option value="urdu">Urdu Only (اردو)</option>',
        '      <option value="english">English / Other Only</option>',
        '    </select>',
        '    <select id="bibSortSelect" class="bib-select" title="Sort bibliography">',
        '      <option value="alpha_asc">Sort: A → Z / ا → ی</option>',
        '      <option value="alpha_desc">Sort: Z → A / ی → ا</option>',
        '      <option value="year_desc">Sort: Year (Newest)</option>',
        '      <option value="year_asc">Sort: Year (Oldest)</option>',
        '      <option value="folder_asc">Sort: Folder → Title</option>',
        '    </select>',
        '    <span id="bibMatchCount" class="match-badge">Showing: ' + pool.length + ' / ' + pool.length + '</span>',
        '    <button type="button" id="bibPrintBtn" class="bib-btn-act print-btn">🖨️ Print / Save PDF</button>',
        '    <button type="button" id="copyBibBtn" class="bib-btn-act copy-btn">📋 Copy Visible</button>',
        '    <button type="button" id="bibWordBtn" class="bib-btn-act word-btn">📘 Download Word (.doc)</button>',
        '  </div>',
        '  <div class="print-options-bar">',
        '    <span><strong>🖨️ Print &amp; Display Options:</strong></span>',
        '    <input type="text" id="bibHeadingInput" class="bib-heading-input" value="جامع کتابیات (Alphabetical Research Bibliography)" placeholder="Custom print title / heading...">',
        '    <label><input type="checkbox" id="optShowMeta" checked> Metadata</label>',
        '    <label><input type="checkbox" id="optShowPath" checked> File Paths</label>',
        '    <label><input type="checkbox" id="optShowNotes" checked> Tags &amp; Notes</label>',
        '    <label><input type="checkbox" id="optPrintMarks"> Print Highlights</label>',
        '  </div>',
        '  <div id="bibContentArea">',
        '    <div class="banner">',
        '      <h1 id="bibDocHeading">📚 جامع کتابیات (Alphabetical Research Bibliography)</h1>',
        '      <p id="bibBannerSummary">Loading entries...</p>',
        '      <p>Prepared with <strong>Dr. Farooq Hussain Shah &amp; Gemini Research Studio</strong></p>',
        '    </div>',
        '    <div id="urduSecWrap" class="urdu-sec"><h2>اردو کتب و مصادر (الف بائی ترتیب)</h2><ol id="urduBibList"></ol></div>',
        '    <div id="engSecWrap" class="eng-sec"><h2>English &amp; International Sources (Alphabetical A–Z)</h2><ol id="engBibList"></ol></div>',
        '    <div id="bibEmptyState" class="empty-state">No bibliography entries match your current search or filter. Clear the search box to show all entries again.</div>',
        '  </div>',
        '</div>',
        '<script>window.BIB_DATA = ' + safePayloadJson + ';<' + '/script>',
        '<script>' + BIB_RUNTIME_JS + '<' + '/script>',
        '</body>',
        '</html>'
    ].join('\\n');

    const blob = new Blob([bibHtml], {{ type: 'text/html;charset=utf-8' }});
    const blobUrl = URL.createObjectURL(blob);
    const win = window.open(blobUrl, '_blank');
    if (!win) {{
        const a = document.createElement('a');
        a.href = blobUrl;
        a.download = 'Academic_Bibliography_Dr_Farooq.html';
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        alert("Pop-up blocked by browser — downloaded Academic_Bibliography_Dr_Farooq.html instead.");
    }}
}}

function copyBookPath(id) {{
    const b = getBookById(id);
    if (!b) return;
    copyTextSafe(b.p).then(() => alert("Path copied:\\n" + b.p));
}}

function copySelectedPaths() {{
    const books = window.LIBRARY_BOOKS || [];
    const lines = [];
    selectedIds.forEach(id => {{
        const b = books.find(item => item.id === id);
        if (b) lines.push(`${{b.t}}${{b.e || ''}} [${{b.dl}}] -> ${{b.p}}`);
    }});
    copyTextSafe(lines.join('\\n')).then(() => alert(`Copied ${{lines.length}} file paths!`));
}}

function exportSelectedList() {{
    const books = window.LIBRARY_BOOKS || [];
    const lines = [
        "=== Digital Research Archive — Selected Bibliography & File List ===",
        "A Loving Gift from Dr. Farooq Hussain Shah & Gemini",
        ""
    ];
    let idx = 1;
    selectedIds.forEach(id => {{
        const b = books.find(item => item.id === id);
        if (b) {{
            lines.push(`${{idx}}. ${{b.t}}${{b.e || ''}} [${{b.tp.toUpperCase()}} | ${{b.s}} MB | ${{b.dt || ''}} | ${{b.dl}}]`);
            lines.push(`   Folder: ${{b.f}}`);
            lines.push(`   Path: ${{b.p}}\\n`);
            idx++;
        }}
    }});
    const blob = new Blob([lines.join('\\n')], {{ type: 'text/plain;charset=utf-8' }});
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = 'Selected_Research_List.txt';
    a.click();
}}
/* ============================================================================
   PERSISTENT SESSION MEMORY & AUTO-RESUME (SURVIVES REFRESH & RESTART)
   ============================================================================ */
function saveReadingSession(book, pageNum) {{
    if (!book) return;
    try {{
        localStorage.setItem("bookmark_" + book.p, String(pageNum));
        localStorage.setItem("drfarooq_last_read", JSON.stringify({{
            path: book.p,
            title: book.t,
            page: pageNum
        }}));
    }} catch (e) {{}}
    updateResumeButtonUI();
}}

function updateResumeButtonUI() {{
    const btn = document.getElementById('resumeBookBtn');
    if (!btn) return;
    try {{
        const raw = localStorage.getItem("drfarooq_last_read");
        if (!raw) {{ btn.style.display = 'none'; return; }}
        const data = JSON.parse(raw);
        const shortTitle = data.title.length > 22 ? data.title.slice(0, 22) + "..." : data.title;
        btn.innerText = `📖 Resume: ${{shortTitle}} (P.${{data.page}})`;
        btn.style.display = 'inline-block';
    }} catch (e) {{
        btn.style.display = 'none';
    }}
}}

function resumeLastBook() {{
    try {{
        const raw = localStorage.getItem("drfarooq_last_read");
        if (!raw) return;
        const data = JSON.parse(raw);
        const book = (window.LIBRARY_BOOKS || []).find(b => b.p === data.path);
        if (book) {{
            openClassicBookReader(book.id);
        }} else {{
            alert("Last read book was not found in current database.");
        }}
    }} catch (e) {{}}
}}

function saveFilterState() {{
    const state = {{
        search: document.getElementById('search').value,
        type: document.getElementById('typeFilter').value,
        ext: document.getElementById('extFilter').value,
        sort: document.getElementById('sortFilter').value,
        drive: document.getElementById('driveFilter').value,
        year: document.getElementById('yearFilter').value,
        folder: document.getElementById('folderFilter').value,
        mode: currentMode,
        page: currentPage
    }};
    localStorage.setItem("drfarooq_filter_state", JSON.stringify(state));
}}

function restoreLibrarySession() {{
    updateResumeButtonUI();
    try {{
        const raw = localStorage.getItem("drfarooq_filter_state");
        if (!raw) return false;
        const st = JSON.parse(raw);
        if (st.search !== undefined) document.getElementById('search').value = st.search;
        if (st.type) {{
            document.getElementById('typeFilter').value = st.type;
            populateExtensionFilter(st.type);
        }}
        if (st.ext) document.getElementById('extFilter').value = st.ext;
        if (st.sort) document.getElementById('sortFilter').value = st.sort;
        if (st.drive) document.getElementById('driveFilter').value = st.drive;
        if (st.year) document.getElementById('yearFilter').value = st.year;
        if (st.folder) document.getElementById('folderFilter').value = st.folder;
        if (st.mode) {{
            currentMode = st.mode;
            document.querySelectorAll('#btnAll, #btnUnique, #btnDup').forEach(b => b.classList.remove('active'));
            const activeBtn = document.getElementById(st.mode === 'dup' ? 'btnDup' : (st.mode === 'unique' ? 'btnUnique' : 'btnAll'));
            if (activeBtn) activeBtn.classList.add('active');
        }}
        resetAndFilter(st.page || 1);
        return true;
    }} catch (e) {{
        return false;
    }}
}}

function resetAllFilters() {{
    try {{ localStorage.removeItem("drfarooq_filter_state"); }} catch (e) {{}}
    clearTimeout(searchDebounceTimer);
    const sEl = document.getElementById('search');
    if (sEl) sEl.value = '';
    const tEl = document.getElementById('typeFilter');
    if (tEl) tEl.value = 'all';
    populateExtensionFilter('all');
    ['extFilter', 'driveFilter', 'yearFilter', 'folderFilter'].forEach(id => {{
        const el = document.getElementById(id);
        if (el) el.value = 'all';
    }});
    const sortEl = document.getElementById('sortFilter');
    if (sortEl) sortEl.value = 'title_asc';
    currentMode = 'all';
    multiSelectMode = false;
    const mBtn = document.getElementById('btnMultiToggle');
    if (mBtn) {{ mBtn.classList.remove('multi-active'); mBtn.innerText = '☑️ Multi-Select'; }}
    clearSelection();
    document.querySelectorAll('#btnAll, #btnUnique, #btnDup').forEach(b => b.classList.remove('active'));
    const allBtn = document.getElementById('btnAll');
    if (allBtn) allBtn.classList.add('active');
    resetAndFilter(1);
    window.scrollTo({{ top: 0, behavior: 'smooth' }});
}}
{CONCORDANCE_MODAL_SCRIPT}

async function syncAndReloadLibrary(isAuto = false) {{
    const bar = document.getElementById('liveSyncBar');
    const txt = document.getElementById('liveSyncText');
    const btn = document.getElementById('liveSyncBtn');
    if (bar) bar.style.display = 'flex';
    if (txt) txt.innerText = isAuto ? '⚡ Active database changed — syncing HTML automatically...' : '⚡ Syncing active database with HTML...';
    if (btn) btn.disabled = true;
    try {{
        const res = await callLocalBridge('rebuild_html', {{}}, 'POST', {{ timeoutMs: 30000 }});
        if (res && res.status === 'ok') {{
            try {{
                sessionStorage.setItem('drfarooq_last_synced_target', `${{res.db_name || ''}}::${{res.db_count || 0}}::${{STUDIO_HTML_VERSION}}`);
            }} catch (e) {{}}
            if (txt) txt.innerText = '✅ Synced! Reloading library...';
            setTimeout(() => window.location.reload(), 250);
        }} else {{
            if (btn) btn.disabled = false;
            if (txt) txt.innerText = '⚠️ Auto-sync failed: ' + ((res && res.message) || 'Unknown error');
        }}
    }} catch (err) {{
        if (btn) btn.disabled = false;
        if (txt) txt.innerText = '⚠️ Keep Dr. Farooq Research Studio open in background and click Sync Now.';
    }}
}}

function checkBridgeSync() {{
    callLocalBridge('ping', {{}}, 'GET', {{ timeoutMs: 1800 }}).then(res => {{
        if (!res || res.status !== 'ok') return;
        const liveSig = `${{res.db_name || ''}}::${{res.db_count || 0}}`;
        const mismatch = (liveSig !== DB_SIGNATURE) || !!res.html_stale;
        if (!mismatch) {{
            try {{ sessionStorage.removeItem('drfarooq_last_synced_target'); }} catch (e) {{}}
            return;
        }}
        const bar = document.getElementById('liveSyncBar');
        const txt = document.getElementById('liveSyncText');
        if (bar) bar.style.display = 'flex';
        if (txt) txt.innerText = `🔄 Active DB (${{res.db_name}}, ${{(res.db_count || 0).toLocaleString()}} items) differs from loaded HTML (${{DB_SIGNATURE}}).`;
        const targetKey = `${{liveSig}}::${{STUDIO_HTML_VERSION}}`;
        let alreadySynced = false;
        try {{
            alreadySynced = sessionStorage.getItem('drfarooq_last_synced_target') === targetKey;
        }} catch (e) {{}}
        if (!alreadySynced && (res.db_count || 0) > 0) {{
            syncAndReloadLibrary(true);
        }}
    }}).catch(() => {{}});
}}

window.addEventListener('DOMContentLoaded', () => {{
    try {{
        initLibrary();
        checkBridgeSync();
    }} catch (err) {{
        console.error(err);
        const st = document.getElementById('statsTitle');
        if (st) st.innerText = "⚠️ UI Initialization Error: " + (err && err.message ? err.message : err);
    }}
}});
</script>
</body>
</html>"""

    global HTML_OUTPUT
    with HTML_BUILD_LOCK:
        HTML_OUTPUT = out_dir / "My_Ultimate_Library.html"
        with open(HTML_OUTPUT, "w", encoding="utf-8") as f:
            f.write(html_content)


def choose_folder_dialog(title_text="Select Folder"):
    if MAIN_TK_ROOT is not None and threading.current_thread() is not threading.main_thread():
        res_q = queue.Queue(maxsize=1)

        def _ask():
            try:
                folder = filedialog.askdirectory(parent=MAIN_TK_ROOT, title=title_text)
            except Exception:
                folder = ""
            res_q.put(folder or "")

        MAIN_TK_ROOT.after(0, _ask)
        return res_q.get()

    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    folder = filedialog.askdirectory(title=title_text)
    root.destroy()
    return folder


class ThreadedBridgeServer(http.server.ThreadingHTTPServer):
    allow_reuse_address = True
    daemon_threads = True


class StudioBridgeHandler(http.server.BaseHTTPRequestHandler):
    def _allowed_origin(self):
        origin = self.headers.get("Origin", "")
        if origin in ("", "null"):
            return origin or "null"
        try:
            parsed = urllib.parse.urlparse(origin)
            if parsed.scheme == "http" and parsed.hostname in ("127.0.0.1", "localhost"):
                return origin
        except Exception:
            pass
        return None

    def _send_cors_headers(self):
        allowed = self._allowed_origin()
        if allowed is not None:
            self.send_header("Access-Control-Allow-Origin", allowed)
            self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
            self.send_header("Access-Control-Allow-Headers", "X-Studio-Token, Content-Type")
            self.send_header("Vary", "Origin")

    def send_json(self, code, payload):
        body = json.dumps(payload).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("X-Frame-Options", "DENY")
        self.send_header("Referrer-Policy", "no-referrer")
        self._send_cors_headers()
        self.end_headers()
        self.wfile.write(body)

    def _is_authorized(self):
        if self._allowed_origin() is None:
            return False
        token = self.headers.get("X-Studio-Token", "")
        if not token:
            return False
        if hmac.compare_digest(token, BRIDGE_TOKEN):
            return True
        active_token = get_or_create_bridge_token()
        return hmac.compare_digest(token, active_token)

    def _parse_post_params(self, parsed):
        raw_len = self.headers.get("Content-Length", "0")
        try:
            content_len = int(raw_len)
        except ValueError:
            return None, (400, "Invalid Content-Length header.")
        if content_len < 0:
            return None, (400, "Invalid Content-Length header.")
        if content_len > MAX_BRIDGE_BODY_BYTES:
            return None, (413, "Request body exceeds maximum allowed size.")

        out = {k: v[0] for k, v in urllib.parse.parse_qs(parsed.query).items() if v}
        if content_len > 0:
            try:
                raw_body = self.rfile.read(content_len)
                body_data = json.loads(raw_body.decode("utf-8"))
                if not isinstance(body_data, dict):
                    return None, (400, "JSON body must be an object.")
                for k, v in body_data.items():
                    if isinstance(v, list):
                        out[str(k)] = [str(item) for item in v if item is not None]
                    else:
                        out[str(k)] = "" if v is None else str(v)
            except Exception:
                return None, (400, "Invalid JSON request body.")
        return out, None

    def do_OPTIONS(self):
        self.send_response(204)
        self._send_cors_headers()
        self.end_headers()

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        if not self._is_authorized():
            self.send_json(403, {"status": "error", "message": "Forbidden: invalid bridge token or origin."})
            return

        post_params, err = self._parse_post_params(parsed)
        if err is not None:
            code, msg = err
            self.send_json(code, {"status": "error", "message": msg})
            return

        target_path = post_params.get("path", "")

        if parsed.path == "/cut_file":
            if not DB_INDEX.find_key(target_path):
                self.send_json(403, {"status": "error", "message": "Forbidden: file is not indexed in the active database."})
                return
            if not target_path or not os.path.isfile(target_path):
                self.send_json(404, {"status": "error", "message": "File not found."})
                return
            dest_dir = choose_folder_dialog("Select Destination Folder to Move File")
            if not dest_dir:
                self.send_json(200, {"status": "cancelled"})
                return
            try:
                src_p = Path(target_path)
                dest_p = Path(dest_dir) / src_p.name
                if src_p.resolve() == dest_p.resolve():
                    self.send_json(200, {"status": "cancelled"})
                    return
                counter = 1
                while dest_p.exists():
                    dest_p = Path(dest_dir) / f"{src_p.stem}_{counter}{src_p.suffix}"
                    counter += 1
                new_path = str(dest_p)
                PDF_CACHE.invalidate_path(target_path)
                shutil.move(target_path, new_path)
                db = load_database()
                active_key = find_authorized_db_key(target_path, db)
                if active_key in db:
                    entry = db.pop(active_key)
                    entry["path"] = new_path
                    entry["folder"] = Path(dest_dir).name or "Root"
                    entry["drive_label"] = get_drive_label(new_path)
                    db[new_path] = entry
                    save_database(db)
                self.send_json(200, {
                    "status": "moved",
                    "new_path": new_path,
                    "new_uri": path_to_file_uri(new_path),
                    "new_folder": Path(dest_dir).name or "Root",
                })
            except Exception as e:
                self.send_json(500, {"status": "error", "message": str(e)})

        elif parsed.path == "/delete_file":
            if not DB_INDEX.find_key(target_path):
                self.send_json(403, {"status": "error", "message": "Forbidden: file is not indexed in the active database."})
                return
            if not target_path or not os.path.isfile(target_path):
                self.send_json(404, {"status": "error", "message": "File not found."})
                return
            try:
                PDF_CACHE.invalidate_path(target_path)
                TRASH_FOLDER.mkdir(parents=True, exist_ok=True)
                src_p = Path(target_path)
                dest_path = TRASH_FOLDER / src_p.name
                counter = 1
                while dest_path.exists():
                    dest_path = TRASH_FOLDER / f"{src_p.stem}_{counter}{src_p.suffix}"
                    counter += 1
                shutil.move(target_path, str(dest_path))
                db = load_database()
                active_key = find_authorized_db_key(target_path, db)
                if active_key in db:
                    db.pop(active_key)
                    save_database(db)
                self.send_json(200, {"status": "deleted"})
            except Exception as e:
                self.send_json(500, {"status": "error", "message": str(e)})

        elif parsed.path == "/save_note":
            note_txt = post_params.get("note", "")
            tag_txt = post_params.get("tag", "")
            if not target_path:
                self.send_json(400, {"status": "error", "message": "Missing file path."})
                return
            if not DB_INDEX.find_key(target_path):
                self.send_json(403, {"status": "error", "message": "Forbidden: file is not indexed in the active database."})
                return
            try:
                db = load_database()
                db_key = find_authorized_db_key(target_path, db)
                if not db_key:
                    self.send_json(403, {"status": "error", "message": "Forbidden: file is not indexed in the active database."})
                    return
                db[db_key]["note"] = note_txt
                db[db_key]["tag"] = tag_txt
                save_database(db)
                self.send_json(200, {"status": "ok"})
            except Exception as e:
                self.send_json(500, {"status": "error", "message": str(e)})

        elif parsed.path == "/run_concordance":
            raw_terms = post_params.get("terms", "")
            folder_kw = post_params.get("filter", "")
            live_ocr = str(post_params.get("live_ocr", "0")).lower() in ("1", "true")
            mode = str(post_params.get("mode", "balanced") or "balanced").lower()
            if mode not in {"fast", "balanced", "deep"}:
                mode = "balanced"
            try:
                max_pages = max(1, min(1000, int(post_params.get("max_pages", "40") or 40)))
            except (TypeError, ValueError):
                max_pages = 40
            raw_paths = post_params.get("paths")
            validated_paths = None
            if isinstance(raw_paths, list) and raw_paths:
                validated_paths = []
                seen_vp = set()
                for cand in raw_paths[:500]:
                    cand_s = str(cand or "").strip()
                    if cand_s and cand_s not in seen_vp and DB_INDEX.find_key(cand_s):
                        seen_vp.add(cand_s)
                        validated_paths.append(cand_s)
            is_async = str(post_params.get("async", "0")).lower() in ("1", "true")
            terms = [t.strip() for t in re.split(r"[,،]+", str(raw_terms)) if t.strip()]
            if not terms:
                self.send_json(400, {"status": "error", "message": "Please enter at least one concept or term."})
                return
            if DB_INDEX.get_stats()["total"] == 0:
                self.send_json(404, {"status": "error", "message": "Database is empty."})
                return
            if is_async:
                state = start_concordance_job(
                    terms,
                    folder_kw=folder_kw,
                    allow_live_ocr=live_ocr,
                    mode=mode,
                    max_pages_per_pdf=max_pages,
                    target_paths=validated_paths,
                    open_browser=True,
                )
                self.send_json(200, state)
                return
            try:
                count, dossier_uri = execute_concordance_search(
                    terms,
                    folder_kw,
                    allow_live_ocr=live_ocr,
                    mode=mode,
                    max_pages_per_pdf=max_pages,
                    target_paths=validated_paths,
                )
                if dossier_uri is None:
                    self.send_json(404, {"status": "error", "message": "Database is empty."})
                    return
                webbrowser.open(dossier_uri)
                self.send_json(200, {"status": "ok", "count": count, "url": dossier_uri})
            except Exception as e:
                self.send_json(500, {"status": "error", "message": str(e)})

        elif parsed.path == "/cancel_concordance":
            self.send_json(200, cancel_concordance_job())

        elif parsed.path == "/rebuild_html":
            try:
                db = load_database()
                generate_html_interface(db)
                db.clear()
                stats = DB_INDEX.get_stats()
                self.send_json(200, {
                    "status": "ok",
                    "db_name": Path(DB_FILE).name,
                    "db_count": int(stats.get("total", 0)),
                    "url": path_to_file_uri(HTML_OUTPUT),
                })
            except Exception as e:
                self.send_json(500, {"status": "error", "message": str(e)})

        elif parsed.path == "/ping":
            self.send_json(200, self._ping_payload())

        else:
            self.send_json(404, {"status": "error", "message": "Endpoint not found."})

    def _ping_payload(self):
        stats = DB_INDEX.get_stats()
        return {
            "status": "ok",
            "version": __version__,
            "html_version": STUDIO_HTML_VERSION,
            "db": str(DB_FILE),
            "db_name": Path(DB_FILE).name,
            "db_count": int(stats.get("total", 0)),
            "html_stale": is_html_interface_stale(),
        }

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        params = urllib.parse.parse_qs(parsed.query)
        if not self._is_authorized():
            self.send_json(403, {"status": "error", "message": "Forbidden: invalid bridge token or origin."})
            return

        if parsed.path == "/ping":
            self.send_json(200, self._ping_payload())
            return

        if parsed.path == "/concordance_status":
            self.send_json(200, get_concordance_status())
            return

        target_path = params.get("path", [""])[0]

        if parsed.path == "/open_folder":
            if not DB_INDEX.find_key(target_path):
                self.send_json(403, {"status": "error", "message": "Forbidden: file is not indexed in the active database."})
                return
            if target_path and os.path.isfile(target_path):
                reveal_in_file_manager(target_path)
                self.send_json(200, {"status": "ok"})
            else:
                self.send_json(404, {"status": "error", "message": "File not found."})

        elif parsed.path == "/read_page":
            if not DB_INDEX.find_key(target_path):
                self.send_json(403, {"status": "error", "message": "Forbidden: file is not indexed in the active database."})
                return
            if Path(target_path).suffix.lower() != ".pdf":
                self.send_json(400, {"status": "error", "message": "Only PDF files can be rendered."})
                return
            try:
                page_num = int(params.get("page", ["1"])[0])
            except ValueError:
                page_num = 1
            if not target_path or not os.path.isfile(target_path):
                self.send_json(404, {"status": "error", "message": "PDF file not found."})
                return
            try:
                page_out, total_pages, img_b64 = PDF_CACHE.render_page(target_path, page_num)
                self.send_json(200, {
                    "status": "ok",
                    "page": page_out,
                    "total_pages": total_pages,
                    "img": img_b64,
                })
            except Exception as e:
                self.send_json(500, {"status": "error", "message": str(e)})

        elif parsed.path == "/extract_page_text":
            if not DB_INDEX.find_key(target_path):
                self.send_json(403, {"status": "error", "text": "", "message": "Forbidden: file is not indexed in the active database."})
                return
            if Path(target_path).suffix.lower() != ".pdf":
                self.send_json(400, {"status": "error", "text": "", "message": "Only PDF files are supported."})
                return
            try:
                page_num = int(params.get("page", ["1"])[0])
            except ValueError:
                page_num = 1
            if not target_path or not os.path.isfile(target_path):
                self.send_json(404, {"status": "error", "text": ""})
                return
            try:
                with MUPDF_LOCK, pymupdf.open(target_path) as doc:
                    p_idx = max(0, min(len(doc) - 1, page_num - 1))
                    ocr_cache = load_database(OCR_CACHE_FILE)
                    txt, mode = get_page_text_hybrid(doc, p_idx, target_path, ocr_cache, allow_live_ocr=True, page_limit=9999)
                    if mode == "ocr_live":
                        save_database(ocr_cache, OCR_CACHE_FILE)
                self.send_json(200, {"status": "ok", "text": txt})
            except Exception as e:
                self.send_json(500, {"status": "error", "text": str(e)})

        elif parsed.path == "/crop_ocr_area":
            if not DB_INDEX.find_key(target_path):
                self.send_json(403, {"status": "error", "message": "Forbidden: file is not indexed in the active database."})
                return
            if Path(target_path).suffix.lower() != ".pdf":
                self.send_json(400, {"status": "error", "message": "Only PDF files are supported."})
                return
            try:
                page_num = int(params.get("page", ["1"])[0])
                x1 = max(0.0, min(1.0, float(params.get("x1", ["0"])[0])))
                y1 = max(0.0, min(1.0, float(params.get("y1", ["0"])[0])))
                x2 = max(0.0, min(1.0, float(params.get("x2", ["1"])[0])))
                y2 = max(0.0, min(1.0, float(params.get("y2", ["1"])[0])))
            except ValueError:
                self.send_json(400, {"status": "error", "message": "Invalid crop coordinates."})
                return
            if not target_path or not os.path.isfile(target_path):
                self.send_json(404, {"status": "error", "message": "File not found."})
                return
            try:
                with MUPDF_LOCK, pymupdf.open(target_path) as doc:
                    p_idx = max(0, min(len(doc) - 1, page_num - 1))
                    page = doc[p_idx]
                    rect = page.rect
                    clip = pymupdf.Rect(
                        rect.width * min(x1, x2),
                        rect.height * min(y1, y2),
                        rect.width * max(x1, x2),
                        rect.height * max(y1, y2),
                    )
                    pix = page.get_pixmap(matrix=pymupdf.Matrix(3.5, 3.5), clip=clip)
                    png_bytes = pix.tobytes("png")
                    crop_b64 = base64.b64encode(png_bytes).decode("utf-8")
                    extracted_txt = page.get_text("text", clip=clip).strip()
                    if len(extracted_txt) < 10 and TESSERACT_READY:
                        ensure_urdu_tessdata(allow_download=True)
                        raw_img = Image.open(io.BytesIO(png_bytes))
                        clean_img = preprocess_pil_for_urdu_ocr(raw_img)
                        lang_arg, cfg_arg = get_tesseract_ocr_args()
                        extracted_txt = pytesseract.image_to_string(
                            clean_img, lang=lang_arg, config=cfg_arg
                        ).strip()
                self.send_json(200, {"status": "ok", "crop_img": crop_b64, "text": extracted_txt})
            except Exception as e:
                self.send_json(500, {"status": "error", "message": str(e)})
        else:
            self.send_json(404, {"status": "error", "message": "Endpoint not found."})

    def log_message(self, format, *args):
        pass


def start_background_bridge():
    def _serve():
        try:
            with ThreadedBridgeServer(("127.0.0.1", LOCAL_PORT), StudioBridgeHandler) as httpd:
                httpd.serve_forever()
        except OSError:
            pass

    t = threading.Thread(target=_serve, daemon=True)
    t.start()


def get_page_text_hybrid(doc, page_idx, full_path, ocr_cache, allow_live_ocr=False, page_limit=20):
    page = doc[page_idx]
    unicode_txt = page.get_text().strip()
    if len(unicode_txt) >= 25:
        return unicode_txt, "unicode"

    cache_key = f"{full_path}::p{page_idx + 1}"
    if cache_key in ocr_cache and ocr_cache[cache_key].strip():
        return ocr_cache[cache_key], "ocr_cached"

    if allow_live_ocr and TESSERACT_READY and page_idx < page_limit:
        try:
            ensure_urdu_tessdata(allow_download=True)
            pix = page.get_pixmap(matrix=pymupdf.Matrix(2.5, 2.5))
            raw_img = Image.open(io.BytesIO(pix.tobytes("png")))
            clean_img = preprocess_pil_for_urdu_ocr(raw_img)
            lang_arg, cfg_arg = get_tesseract_ocr_args()
            ocr_txt = pytesseract.image_to_string(clean_img, lang=lang_arg, config=cfg_arg).strip()
            if ocr_txt:
                ocr_cache[cache_key] = ocr_txt
                return ocr_txt, "ocr_live"
        except Exception:
            pass

    return "", "scanned_empty"


def extract_context_windows(text, term, window=180, compiled_pattern=None, max_snippets=3):
    if not text:
        return []
    snippets = []
    clean_text = re.sub(r"\s+", " ", text)
    pattern = compiled_pattern if compiled_pattern is not None else re.compile(re.escape(term), re.IGNORECASE)
    for match in pattern.finditer(clean_text):
        start = max(0, match.start() - window)
        end = min(len(clean_text), match.end() + window)
        prefix = "..." if start > 0 else ""
        suffix = "..." if end < len(clean_text) else ""
        snippets.append(prefix + clean_text[start:end] + suffix)
        if len(snippets) >= max_snippets:
            break
    return snippets


_CONCORDANCE_LOCK = threading.Lock()
_CONCORDANCE_CANCEL = threading.Event()
_CONCORDANCE_STATE = {
    "running": False,
    "job_id": 0,
    "status": "idle",
    "processed": 0,
    "total": 0,
    "current_title": "",
    "count": 0,
    "url": "",
    "error": "",
    "cancelled": False,
    "mode": "balanced",
}


def get_concordance_status() -> dict:
    with _CONCORDANCE_LOCK:
        return dict(_CONCORDANCE_STATE)


def cancel_concordance_job() -> dict:
    with _CONCORDANCE_LOCK:
        _CONCORDANCE_CANCEL.set()
        if _CONCORDANCE_STATE["running"]:
            _CONCORDANCE_STATE["cancelled"] = True
            _CONCORDANCE_STATE["status"] = "cancelling"
        return dict(_CONCORDANCE_STATE)


def start_concordance_job(
    terms,
    folder_kw="",
    allow_live_ocr=False,
    mode="balanced",
    max_pages_per_pdf=40,
    target_paths=None,
    open_browser=True,
    log_cb=None,
) -> dict:
    global _CONCORDANCE_CANCEL
    with _CONCORDANCE_LOCK:
        _CONCORDANCE_CANCEL.set()
        cancel_ev = threading.Event()
        _CONCORDANCE_CANCEL = cancel_ev
        job_id = int(_CONCORDANCE_STATE.get("job_id", 0)) + 1
        _CONCORDANCE_STATE.update({
            "running": True,
            "job_id": job_id,
            "status": "running",
            "processed": 0,
            "total": 0,
            "current_title": "Preparing search...",
            "count": 0,
            "url": "",
            "error": "",
            "cancelled": False,
            "mode": str(mode or "balanced"),
        })
        snapshot = dict(_CONCORDANCE_STATE)

    def _on_progress(processed: int, total: int, title: str):
        with _CONCORDANCE_LOCK:
            if _CONCORDANCE_STATE.get("job_id") == job_id:
                _CONCORDANCE_STATE["processed"] = int(processed)
                _CONCORDANCE_STATE["total"] = int(total)
                _CONCORDANCE_STATE["current_title"] = str(title or "")[:90]

    def _worker():
        try:
            count, dossier_uri = execute_concordance_search(
                terms,
                folder_kw=folder_kw,
                allow_live_ocr=allow_live_ocr,
                log_cb=log_cb,
                mode=mode,
                max_pages_per_pdf=max_pages_per_pdf,
                target_paths=target_paths,
                cancel_event=cancel_ev,
                progress_cb=_on_progress,
            )
            was_cancelled = cancel_ev.is_set()
            with _CONCORDANCE_LOCK:
                if _CONCORDANCE_STATE.get("job_id") == job_id:
                    _CONCORDANCE_STATE["running"] = False
                    _CONCORDANCE_STATE["cancelled"] = was_cancelled
                    _CONCORDANCE_STATE["count"] = int(count)
                    _CONCORDANCE_STATE["url"] = dossier_uri or ""
                    if dossier_uri is None:
                        _CONCORDANCE_STATE["status"] = "error"
                        _CONCORDANCE_STATE["error"] = "Database is empty."
                    elif was_cancelled:
                        _CONCORDANCE_STATE["status"] = "cancelled"
                    else:
                        _CONCORDANCE_STATE["status"] = "done"
            if open_browser and dossier_uri and not was_cancelled:
                webbrowser.open(dossier_uri)
        except Exception as exc:
            with _CONCORDANCE_LOCK:
                if _CONCORDANCE_STATE.get("job_id") == job_id:
                    _CONCORDANCE_STATE["running"] = False
                    _CONCORDANCE_STATE["status"] = "error"
                    _CONCORDANCE_STATE["error"] = str(exc)

    threading.Thread(target=_worker, daemon=True).start()
    return snapshot


def execute_concordance_search(
    terms,
    folder_kw="",
    allow_live_ocr=False,
    log_cb=None,
    mode="balanced",
    max_pages_per_pdf=40,
    target_paths=None,
    cancel_event=None,
    progress_cb=None,
):
    clean_terms = []
    seen_terms = set()
    for t in (terms or []):
        ts = str(t or "").strip()
        if ts and ts.casefold() not in seen_terms:
            seen_terms.add(ts.casefold())
            clean_terms.append(ts)
    if not clean_terms:
        return 0, None

    db = load_database()
    if not db:
        return 0, None

    mode_norm = str(mode or "balanced").lower()
    if mode_norm not in {"fast", "balanced", "deep"}:
        mode_norm = "balanced"

    started_at = time.monotonic()
    ocr_cache = load_database(OCR_CACHE_FILE)
    ocr_dirty = False
    if log_cb:
        log_cb(f"[{mode_norm.upper()}] Mapping concepts: {', '.join(clean_terms)} ...")

    combined_rx = re.compile("|".join(re.escape(t) for t in clean_terms), re.IGNORECASE)
    term_patterns = [(t, re.compile(re.escape(t), re.IGNORECASE)) for t in clean_terms]

    # Resolve candidate documents cleanly before scanning
    kw = (folder_kw or "").strip().lower()
    allowed_norm_paths = None
    if target_paths:
        allowed_norm_paths = set()
        for tp in target_paths:
            tps = str(tp or "").strip()
            if not tps:
                continue
            allowed_norm_paths.add(os.path.normcase(tps))
            try:
                allowed_norm_paths.add(os.path.normcase(os.path.realpath(tps)))
            except OSError:
                pass

    candidates = []
    for path, info in db.items():
        if not isinstance(info, dict):
            continue
        ext = os.path.splitext(path)[1].lower()
        if mode_norm != "fast" and ext not in {".pdf", ".docx", ".pptx", ".txt", ".md"}:
            continue
        if allowed_norm_paths is not None:
            norm_p = os.path.normcase(path)
            if norm_p not in allowed_norm_paths:
                try:
                    real_p = os.path.normcase(os.path.realpath(path))
                except OSError:
                    real_p = norm_p
                if real_p not in allowed_norm_paths:
                    continue
        if kw:
            hay = f"{path} {info.get('title', '')} {info.get('folder', '')}".lower()
            if kw not in hay:
                continue
        if mode_norm != "fast" and not os.path.exists(path):
            continue
        candidates.append((path, info, ext))

    # Index cached OCR text once by path so fast/balanced modes avoid per-page cache misses
    ocr_by_path = {}
    if isinstance(ocr_cache, dict) and ocr_cache:
        for ck, cval in ocr_cache.items():
            if not isinstance(cval, str) or not cval.strip() or "::p" not in str(ck):
                continue
            doc_p, _, page_s = str(ck).rpartition("::p")
            try:
                p_num = int(page_s)
            except ValueError:
                continue
            ocr_by_path.setdefault(os.path.normcase(doc_p), []).append((p_num, cval))
        for p_list in ocr_by_path.values():
            p_list.sort(key=lambda pair: pair[0])

    records = []
    term_counts = {t: 0 for t in clean_terms}
    co_occ = {}
    edge_books = {}
    matched_book_paths = set()
    total_candidates = len(candidates)
    scanned_count = 0
    cancelled = False
    per_book_term_cap = 15 if mode_norm != "deep" else 30
    pdf_batch_size = 12

    if progress_cb:
        progress_cb(0, total_candidates, "Starting...")

    def _add_matches(text_val, page_label, rec_mode, url_val, title_val, folder_val, dt_val, path_val, found_set, book_term_hits):
        if not text_val or not combined_rx.search(text_val):
            return
        for t, pat in term_patterns:
            snips = extract_context_windows(text_val, t, compiled_pattern=pat)
            if not snips:
                continue
            term_counts[t] += len(snips)
            found_set.add(t)
            already = book_term_hits.get(t, 0)
            for sn in snips:
                if already >= per_book_term_cap or len(records) >= 2000:
                    break
                records.append({
                    "term": t,
                    "title": title_val,
                    "folder": folder_val,
                    "date": dt_val,
                    "path": path_val,
                    "url": url_val,
                    "page": page_label,
                    "mode": rec_mode,
                    "snippet": sn,
                })
                already += 1
            book_term_hits[t] = already

    for idx, (path, info, ext) in enumerate(candidates, 1):
        if cancel_event is not None and cancel_event.is_set():
            cancelled = True
            break

        title = info.get("title", os.path.basename(path))
        folder = info.get("folder", "Root")
        _, _, full_dt = format_timestamp_parts(info.get("mtime"))
        found_in_doc = set()
        book_term_hits = {}
        scanned_count = idx

        if progress_cb and (idx == 1 or idx % 5 == 0 or idx == total_candidates):
            progress_cb(idx, total_candidates, title)

        try:
            file_uri = path_to_file_uri(path)
            if mode_norm == "fast":
                meta_text = "\n".join(
                    str(x) for x in (title, folder, info.get("tag", ""), info.get("note", ""), info.get("snippet", "")) if x
                )
                _add_matches(meta_text, "Metadata", "metadata", file_uri, title, folder, full_dt, path, found_in_doc, book_term_hits)
                for p_num, o_txt in ocr_by_path.get(os.path.normcase(path), []):
                    _add_matches(o_txt, p_num, "ocr_cached", f"{file_uri}#page={p_num}", title, folder, full_dt, path, found_in_doc, book_term_hits)
            else:
                meta_notes = "\n".join(str(x) for x in (info.get("tag", ""), info.get("note", "")) if x)
                if meta_notes:
                    _add_matches(meta_notes, "Note", "metadata", file_uri, title, folder, full_dt, path, found_in_doc, book_term_hits)

                if ext == ".pdf":
                    with MUPDF_LOCK, pymupdf.open(path) as doc:
                        doc_len = len(doc)
                    page_cap = doc_len if mode_norm == "deep" else min(doc_len, max(1, int(max_pages_per_pdf or 40)))
                    ocr_lim = page_cap if mode_norm == "deep" else 15

                    for batch_start in range(0, page_cap, pdf_batch_size):
                        if cancel_event is not None and cancel_event.is_set():
                            cancelled = True
                            break
                        batch_end = min(page_cap, batch_start + pdf_batch_size)
                        with MUPDF_LOCK, pymupdf.open(path) as doc:
                            for p_idx in range(batch_start, min(batch_end, len(doc))):
                                if cancel_event is not None and cancel_event.is_set():
                                    cancelled = True
                                    break
                                p_txt, txt_mode = get_page_text_hybrid(doc, p_idx, path, ocr_cache, allow_live_ocr, page_limit=ocr_lim)
                                if txt_mode == "ocr_live":
                                    ocr_dirty = True
                                if p_txt:
                                    _add_matches(
                                        p_txt, p_idx + 1, txt_mode, f"{file_uri}#page={p_idx + 1}",
                                        title, folder, full_dt, path, found_in_doc, book_term_hits,
                                    )
                        if cancelled:
                            break
                elif ext == ".docx" and HAS_DOCX:
                    d = docx.Document(path)
                    txt = "\n".join(p.text for p in d.paragraphs)
                    _add_matches(txt, "Word", "docx", file_uri, title, folder, full_dt, path, found_in_doc, book_term_hits)
                elif ext == ".pptx" and HAS_PPTX:
                    prs = pptx.Presentation(path)
                    for s_idx, slide in enumerate(prs.slides, 1):
                        if cancel_event is not None and cancel_event.is_set():
                            cancelled = True
                            break
                        s_txt = "\n".join(
                            sh.text.strip() for sh in slide.shapes if hasattr(sh, "text") and sh.text.strip()
                        )
                        if s_txt:
                            _add_matches(s_txt, f"Slide {s_idx}", "pptx", file_uri, title, folder, full_dt, path, found_in_doc, book_term_hits)
                elif ext in {".txt", ".md"}:
                    with open(path, "r", encoding="utf-8", errors="ignore") as tf:
                        txt = tf.read()
                    _add_matches(txt, ext.upper(), "text", file_uri, title, folder, full_dt, path, found_in_doc, book_term_hits)
        except Exception:
            continue

        if found_in_doc:
            matched_book_paths.add(path)
        fl = sorted(found_in_doc)
        for i in range(len(fl)):
            for j in range(i + 1, len(fl)):
                edge_key = (fl[i], fl[j])
                co_occ[edge_key] = co_occ.get(edge_key, 0) + 1
                blist = edge_books.setdefault(edge_key, [])
                if len(blist) < 25:
                    blist.append({"title": title, "path": path})

        if cancelled:
            break

    if ocr_dirty:
        save_database(ocr_cache, OCR_CACHE_FILE)

    meta = {
        "mode": mode_norm,
        "filter": folder_kw or "",
        "docs_scanned": scanned_count,
        "docs_total": total_candidates,
        "matched_books": len(matched_book_paths),
        "elapsed_sec": round(time.monotonic() - started_at, 2),
        "cancelled": bool(cancelled),
        "built_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "max_pages_per_pdf": int(max_pages_per_pdf) if mode_norm == "balanced" else 0,
    }
    build_research_dossier_html(clean_terms, term_counts, co_occ, records, edge_books=edge_books, meta=meta)
    return len(records), path_to_file_uri(DOSSIER_OUTPUT)


def build_research_dossier_html(terms, term_counts, co_occurrence, records, edge_books=None, meta=None):
    nodes = [{"id": t, "count": term_counts.get(t, 0)} for t in terms]
    eb_map = edge_books or {}
    edges = [
        {
            "source": k[0],
            "target": k[1],
            "weight": v,
            "books": eb_map.get(k, [])[:25],
        }
        for k, v in co_occurrence.items()
    ]
    payload = {
        "graph": {"nodes": nodes, "edges": edges},
        "citations": list(records[:2000]),
        "meta": meta or {},
    }
    dossier_json = safe_js_json(payload)

    html_doc = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; img-src data:; base-uri 'none'; form-action 'none';">
<title>Conceptual Concordance &amp; Knowledge Graph — Research Dossier</title>
<style>
{DOSSIER_VIEWER_STYLE}
</style>
</head>
<body>
<div class="header">
    <h1>🧠 Conceptual Concordance &amp; Interactive Knowledge Graph</h1>
    <div class="gift">✨ A Loving Gift from <strong>Dr. Farooq Hussain Shah</strong> &amp; <strong>Gemini</strong> to All Students &amp; Scholars ✨</div>
    <div id="dossierKpiBar" class="kpi-bar"></div>
    <div class="header-actions">
        <button id="btnPrintDossier" type="button" class="action-btn" style="background:#00897b;">🖨️ Print / Save PDF</button>
        <button id="btnCopyDossier" type="button" class="action-btn" style="background:#1565c0;">📋 Copy Visible Citations</button>
        <button id="btnDownloadWord" type="button" class="action-btn" style="background:#4527a0;">📘 Download MS Word (.doc)</button>
    </div>
</div>
<div class="layout">
    <div class="panel">
        <div class="panel-top">
            <h2>🕸️ Interactive Concept Web</h2>
            <div style="display:flex; gap:6px; flex-wrap:wrap;">
                <button id="btnResetLayout" type="button" class="mini-btn">🔄 Reset Layout</button>
                <button id="btnSaveGraphPng" type="button" class="mini-btn">🖼️ Save PNG</button>
            </div>
        </div>
        <div class="graph-stage">
            <canvas id="graphCanvas" width="560" height="420"></canvas>
            <div id="graphTooltip" class="graph-tooltip"></div>
        </div>
        <div class="graph-hint">💡 <strong>Tip:</strong> Click any concept circle to filter its citations, click any connecting link line to inspect books mentioning <em>both</em> concepts together, or drag nodes to arrange your diagram.</div>
        <div id="statsSummary" class="concept-chips"></div>
    </div>
    <div class="panel">
        <div class="panel-top">
            <h2>📖 Contextual Citations</h2>
            <span id="citationsCountLabel" style="font-size:12.5px; color:#8b949e;"></span>
        </div>
        <div class="filter-bar">
            <select id="termSelect">
                <option value="all">All Concepts ({len(records)})</option>
            </select>
            <input type="text" id="localFilter" placeholder="Filter inside citations, book titles, or folders..." style="flex:1; min-width:200px;">
        </div>
        <div id="activeFilterBar" class="active-filter-bar">
            <span id="activeFilterText"></span>
            <button id="clearGraphFilterBtn" type="button" class="mini-btn" style="border-color:#ffd54f; color:#ffd54f;">✕ Clear Filter</button>
        </div>
        <div id="citationsList"></div>
    </div>
</div>
<script>window.DOSSIER_DATA = {dossier_json};</script>
<script>
{DOSSIER_VIEWER_SCRIPT}
</script>
</body>
</html>"""

    with open(DOSSIER_OUTPUT, "w", encoding="utf-8") as f:
        f.write(html_doc)


# ==============================================================================
#  RESPONSIVE GUI DASHBOARD APPLICATION
# ==============================================================================

UI_FONT, MONO_FONT = get_ui_fonts()


def _adjust_hex_color(hex_color: str, delta: int) -> str:
    """Lighten (positive delta) or darken (negative delta) a #rrggbb hex color."""
    if not isinstance(hex_color, str) or not hex_color.startswith("#"):
        return hex_color
    raw = hex_color.lstrip("#")
    if len(raw) == 3:
        raw = "".join(ch * 2 for ch in raw)
    if len(raw) != 6:
        return hex_color
    try:
        r = max(0, min(255, int(raw[0:2], 16) + delta))
        g = max(0, min(255, int(raw[2:4], 16) + delta))
        b = max(0, min(255, int(raw[4:6], 16) + delta))
        return f"#{r:02x}{g:02x}{b:02x}"
    except ValueError:
        return hex_color


class ModernActionButton(tk.Frame):
    """Dynamic dark-theme action button with fixed icon slot alignment and smooth hover/press feedback."""

    def __init__(self, parent, icon, text, color, command, hint="", on_hover=None, compact=False):
        self.base_color = color
        self.hover_color = _adjust_hex_color(color, 24)
        self.press_color = _adjust_hex_color(color, -20)
        self.disabled_color = "#1b212a"
        self.border_rest = _adjust_hex_color(color, 34)
        self.border_hover = "#80cbc4"
        self.accent_rest = _adjust_hex_color(color, 46)
        self.accent_hover = "#ffd54f"
        self.command = command
        self.hint = hint
        self.on_hover = on_hover
        self.compact = compact
        self._enabled = True
        self._hovered = False
        self._pressed = False
        self._icon = icon
        self._text = text

        super().__init__(
            parent,
            bg=self.base_color,
            highlightthickness=1,
            highlightbackground=self.border_rest,
            highlightcolor=self.border_hover,
            cursor="hand2",
            takefocus=1,
        )

        self.accent_bar = None
        if not compact:
            self.accent_bar = tk.Frame(self, width=4, bg=self.accent_rest)
            self.accent_bar.pack(side="left", fill="y")

        icon_w = 24 if compact else 34
        icon_h = 24 if compact else 30
        self.icon_slot = tk.Frame(self, width=icon_w, height=icon_h, bg=self.base_color)
        self.icon_slot.pack_propagate(False)
        self.icon_slot.pack(side="left", padx=(4 if compact else 6, 2), pady=(1 if compact else 2))

        self.icon_lbl = tk.Label(
            self.icon_slot,
            text=icon,
            font=(UI_FONT, 10 if compact else 11),
            fg="#ffffff",
            bg=self.base_color,
            anchor="center",
        )
        self.icon_lbl.pack(fill="both", expand=True)

        self.text_lbl = tk.Label(
            self,
            text=text,
            font=(UI_FONT, 9 if compact else 10, "bold"),
            fg="#ffffff",
            bg=self.base_color,
            anchor="w",
            justify="left",
            padx=4 if compact else 6,
            pady=3 if compact else 5,
        )
        self.text_lbl.pack(side="left", fill="both", expand=True)

        self.chevron_lbl = None
        if not compact:
            self.chevron_lbl = tk.Label(
                self,
                text="›",
                font=(UI_FONT, 13, "bold"),
                fg="#cfd8dc",
                bg=self.base_color,
                width=2,
                anchor="center",
            )
            self.chevron_lbl.pack(side="right", fill="y", padx=(0, 3))

        self._bind_tree(self)

    def _bind_tree(self, widget):
        widget.bind("<Enter>", self._on_enter, add="+")
        widget.bind("<Leave>", self._on_leave, add="+")
        widget.bind("<ButtonPress-1>", self._on_press, add="+")
        widget.bind("<ButtonRelease-1>", self._on_release, add="+")
        if widget is self:
            widget.bind("<FocusIn>", self._on_focus_in, add="+")
            widget.bind("<FocusOut>", self._on_focus_out, add="+")
            widget.bind("<Return>", lambda _e: self._invoke(), add="+")
            widget.bind("<space>", lambda _e: self._invoke(), add="+")
        for child in widget.winfo_children():
            self._bind_tree(child)

    def _belongs_to_self(self, widget) -> bool:
        cur = widget
        while cur is not None:
            if cur is self:
                return True
            cur = getattr(cur, "master", None)
        return False

    def _apply_visual_state(self, state: str):
        if not self._enabled:
            bg = self.disabled_color
            fg = "#607d8b"
            border = "#28323e"
            accent = "#37474f"
            chev_txt = "›"
            chev_fg = "#455a64"
            cursor = "arrow"
        elif state == "press":
            bg = self.press_color
            fg = "#ffffff"
            border = self.accent_hover
            accent = self.accent_hover
            chev_txt = "»"
            chev_fg = self.accent_hover
            cursor = "hand2"
        elif state == "hover":
            bg = self.hover_color
            fg = "#ffffff"
            border = self.border_hover
            accent = self.accent_hover
            chev_txt = "→"
            chev_fg = "#ffffff"
            cursor = "hand2"
        else:
            bg = self.base_color
            fg = "#ffffff"
            border = self.border_rest
            accent = self.accent_rest
            chev_txt = "›"
            chev_fg = "#cfd8dc"
            cursor = "hand2"

        try:
            self.configure(bg=bg, highlightbackground=border, cursor=cursor)
            self.icon_slot.configure(bg=bg)
            self.icon_lbl.configure(bg=bg, fg=fg)
            self.text_lbl.configure(bg=bg, fg=fg)
            if self.accent_bar is not None:
                self.accent_bar.configure(bg=accent)
            if self.chevron_lbl is not None:
                self.chevron_lbl.configure(bg=bg, text=chev_txt, fg=chev_fg)
        except tk.TclError:
            pass

    def _on_enter(self, _event=None):
        if not self._enabled:
            return
        if not self._hovered:
            self._hovered = True
            self._apply_visual_state("press" if self._pressed else "hover")
            if self.on_hover and self.hint:
                self.on_hover(self.hint)

    def _on_leave(self, _event=None):
        try:
            px, py = self.winfo_pointerxy()
            under = self.winfo_containing(px, py)
        except tk.TclError:
            under = None
        if self._belongs_to_self(under):
            return
        self._hovered = False
        self._pressed = False
        self._apply_visual_state("rest")
        if self.on_hover:
            self.on_hover("")

    def _on_press(self, _event=None):
        if not self._enabled:
            return
        self._pressed = True
        self._apply_visual_state("press")

    def _on_release(self, _event=None):
        was_pressed = self._pressed
        self._pressed = False
        try:
            px, py = self.winfo_pointerxy()
            inside = self._belongs_to_self(self.winfo_containing(px, py))
        except tk.TclError:
            inside = False
        self._hovered = inside
        self._apply_visual_state("hover" if inside else "rest")
        if was_pressed and inside and self._enabled:
            self._invoke()

    def _on_focus_in(self, _event=None):
        if self._enabled:
            try:
                self.configure(highlightbackground=self.border_hover)
            except tk.TclError:
                pass

    def _on_focus_out(self, _event=None):
        self._apply_visual_state("hover" if self._hovered else "rest")

    def _invoke(self):
        if self._enabled and callable(self.command):
            self.command()

    def set_enabled(self, enabled: bool):
        self._enabled = bool(enabled)
        if not self._enabled:
            self._hovered = False
            self._pressed = False
        self._apply_visual_state("rest")

    def set_content(self, icon=None, text=None, color=None, hint=None):
        if icon is not None:
            self._icon = icon
            self.icon_lbl.configure(text=icon)
        if text is not None:
            self._text = text
            self.text_lbl.configure(text=text)
        if color is not None:
            self.base_color = color
            self.hover_color = _adjust_hex_color(color, 24)
            self.press_color = _adjust_hex_color(color, -20)
            self.border_rest = _adjust_hex_color(color, 34)
            self.accent_rest = _adjust_hex_color(color, 46)
        if hint is not None:
            self.hint = hint
        state = "hover" if self._hovered else "rest"
        self._apply_visual_state(state)

    @property
    def button_text(self) -> str:
        return self._text


class ResearchStudioGUI:
    def __init__(self, root, auto_discover: bool = True):
        self.root = root
        self.root.title("Dr. Farooq Research Studio — Digital Archive & 3D Book Reader")
        self.root.geometry("1100x860")
        self.root.minsize(820, 680)
        self.root.configure(bg="#0c0f14")
        self.is_busy = False
        self.auto_watch_active = False
        self.cancel_event = threading.Event()
        self.discovered_dbs = []
        self.section1_buttons = []
        self.section2_buttons = []
        self._idle_status_text = "⚡ Current Status: Ready"
        self._apply_window_icon()

        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure(
            "Studio.Horizontal.TProgressbar",
            troughcolor="#090c10",
            background="#26a69a",
            bordercolor="#1e2733",
            lightcolor="#4db6ac",
            darkcolor="#00796b",
            thickness=8,
        )

        # Responsive Root Grid Configuration
        self.root.grid_rowconfigure(0, weight=0)
        self.root.grid_rowconfigure(1, weight=0)
        self.root.grid_rowconfigure(2, weight=0)
        self.root.grid_rowconfigure(3, weight=0)
        self.root.grid_rowconfigure(4, weight=1)
        self.root.grid_columnconfigure(0, weight=1)

        # Row 0: Top Hero Banner
        header = tk.Frame(root, bg="#151a22", highlightbackground="#26303d", highlightthickness=1, padx=16, pady=10)
        header.grid(row=0, column=0, sticky="ew", padx=14, pady=(10, 4))

        photo_path = get_author_photo_path()
        if photo_path and HAS_PIL:
            try:
                pil_img = Image.open(photo_path).resize((60, 60))
                self.avatar_img = ImageTk.PhotoImage(pil_img)
                tk.Label(header, image=self.avatar_img, bg="#ffd54f", bd=2).pack(side="left", padx=(0, 14))
            except Exception:
                pass

        title_box = tk.Frame(header, bg="#151a22")
        title_box.pack(side="left", fill="x", expand=True)

        tk.Label(
            title_box,
            text="📚 Dr. Farooq Research Studio — Digital Archive & 3D Book Reader",
            font=(UI_FONT, 14, "bold"),
            fg="#4db6ac",
            bg="#151a22",
            anchor="w",
        ).pack(fill="x")

        tk.Label(
            title_box,
            text="✨ A Loving Academic Gift from Dr. Farooq Hussain Shah & Gemini to All Students & Scholars ✨",
            font=(UI_FONT, 10, "bold"),
            fg="#ffd54f",
            bg="#151a22",
            anchor="w",
        ).pack(fill="x", pady=(2, 0))

        self.status_lbl = tk.Label(
            title_box,
            text="",
            font=(UI_FONT, 9),
            fg="#9fb0c3",
            bg="#151a22",
            anchor="w",
        )
        self.status_lbl.pack(fill="x", pady=(3, 0))

        util_box = tk.Frame(header, bg="#151a22")
        util_box.pack(side="right", padx=(10, 0))
        self._make_button(
            util_box, "📖", "User Guide", "#263238", self.open_user_guide,
            hint="Open the bilingual English & Urdu User Guide", compact=True,
        ).pack(fill="x", pady=2)
        self._make_button(
            util_box, "📂", "Data Folder", "#263238", self.open_data_folder,
            hint="Open the Research Studio data directory", compact=True,
        ).pack(fill="x", pady=2)

        # Row 1: Database Auto-Discovery & Status Banner
        self.db_banner = tk.Frame(
            root, bg="#131c24", highlightbackground="#29434e", highlightthickness=1, padx=12, pady=6
        )
        self.db_banner.grid(row=1, column=0, sticky="ew", padx=14, pady=(2, 4))

        self.db_banner_lbl = tk.Label(
            self.db_banner,
            text="🔎 Checking for existing Research Studio database profiles...",
            font=(UI_FONT, 9, "bold"),
            fg="#80cbc4",
            bg="#131c24",
            anchor="w",
        )
        self.db_banner_lbl.pack(side="left", fill="x", expand=True, padx=(0, 10))

        db_banner_btns = tk.Frame(self.db_banner, bg="#131c24")
        db_banner_btns.pack(side="right")

        self.db_banner_load_btn = self._make_button(
            db_banner_btns, "📂", "Switch / Load DB", "#00838f", self.open_discovered_dbs_dialog,
            hint="View discovered database profiles or switch to another .json database", compact=True,
        )
        self.db_banner_load_btn.pack(side="left", padx=(0, 6))

        self.db_banner_scan_btn = self._make_button(
            db_banner_btns, "🔍", "Find DBs on PC", "#283593", self.scan_for_existing_databases_gui,
            hint="Search connected drives and folders for existing library .json databases", compact=True,
        )
        self.db_banner_scan_btn.pack(side="left")

        # Row 2: Interactive Analytics & Quick Search Bar
        dash_strip = tk.Frame(root, bg="#13171f", highlightbackground="#252c38", highlightthickness=1, padx=12, pady=6)
        dash_strip.grid(row=2, column=0, sticky="ew", padx=14, pady=(2, 4))

        self.analytics_lbl = tk.Label(
            dash_strip,
            text="",
            font=(UI_FONT, 9, "bold"),
            fg="#ffd54f",
            bg="#13171f",
            anchor="w",
        )
        self.analytics_lbl.pack(side="left", fill="x", expand=True)

        quick_box = tk.Frame(dash_strip, bg="#13171f")
        quick_box.pack(side="right")
        tk.Label(quick_box, text="🔍 Quick Search:", bg="#13171f", fg="#80cbc4", font=(UI_FONT, 9, "bold")).pack(side="left", padx=(0, 6))
        self.quick_search_entry = tk.Entry(
            quick_box, width=26, bg="#0c0e12", fg="#fff", insertbackground="#fff",
            relief="flat", highlightbackground="#37474f", highlightthickness=1, font=(UI_FONT, 9)
        )
        self.quick_search_entry.pack(side="left", padx=(0, 6), ipady=3)
        self.quick_search_entry.bind("<Return>", lambda _e: self.quick_search_in_studio())
        self._make_button(
            quick_box, "↗", "Go", "#00897b", self.quick_search_in_studio,
            hint="Open Library Studio filtered to your Quick Search text", compact=True,
        ).pack(side="left")

        # Row 3: Responsive Balanced Two-Column Button Grid
        btn_container = tk.Frame(root, bg="#0c0f14")
        btn_container.grid(row=3, column=0, sticky="ew", padx=14, pady=4)
        btn_container.grid_columnconfigure(0, weight=1, uniform="cols")
        btn_container.grid_columnconfigure(1, weight=1, uniform="cols")

        left_col = tk.LabelFrame(
            btn_container,
            text=" 1. Database Profiles & Selective Indexing ",
            font=(UI_FONT, 10, "bold"),
            fg="#80cbc4",
            bg="#13171f",
            padx=10,
            pady=8,
        )
        left_col.grid(row=0, column=0, sticky="nsew", padx=(0, 6))

        right_col = tk.LabelFrame(
            btn_container,
            text=" 2. Library Studio, Research & Maintenance ",
            font=(UI_FONT, 10, "bold"),
            fg="#ffd54f",
            bg="#13171f",
            padx=10,
            pady=8,
        )
        right_col.grid(row=0, column=1, sticky="nsew", padx=(6, 0))

        # Button #1 (TOP): Switch / Load Database Profile (.json)
        top_db_btn = self._make_button(
            left_col,
            "📂",
            "Switch / Load Database Profile (.json)...",
            "#00838f",
            self.import_existing_database,
            hint="Load an existing library_database.json profile in 0 seconds",
        )
        top_db_btn.pack(fill="x", pady=(0, 6))
        self.section1_buttons.append(top_db_btn)

        # Custom Selective Category Checkboxes Card
        cb_card = tk.Frame(left_col, bg="#171d27", highlightbackground="#2a3545", highlightthickness=1, padx=8, pady=5)
        cb_card.pack(fill="x", pady=(0, 6))

        cb_hdr = tk.Frame(cb_card, bg="#171d27")
        cb_hdr.pack(fill="x", pady=(0, 3))
        tk.Label(
            cb_hdr, text="Scan Categories:", bg="#171d27", fg="#9fb0c3", font=(UI_FONT, 8, "bold")
        ).pack(side="left")

        preset_pdf = tk.Label(cb_hdr, text="PDF Only", bg="#171d27", fg="#80cbc4", font=(UI_FONT, 8, "bold"), cursor="hand2")
        preset_pdf.pack(side="right", padx=(8, 0))
        preset_pdf.bind("<Button-1>", lambda _e: self._apply_category_preset("pdf"))
        preset_all = tk.Label(cb_hdr, text="Select All", bg="#171d27", fg="#ffd54f", font=(UI_FONT, 8, "bold"), cursor="hand2")
        preset_all.pack(side="right")
        preset_all.bind("<Button-1>", lambda _e: self._apply_category_preset("all"))

        cb_frame = tk.Frame(cb_card, bg="#171d27")
        cb_frame.pack(fill="x")
        for c_i in range(5):
            cb_frame.grid_columnconfigure(c_i, weight=1)
        self.cat_vars = {
            "pdf": tk.BooleanVar(value=True),
            "ebook": tk.BooleanVar(value=False),
            "word": tk.BooleanVar(value=False),
            "presentation": tk.BooleanVar(value=False),
            "spreadsheet": tk.BooleanVar(value=False),
            "text": tk.BooleanVar(value=False),
            "audio": tk.BooleanVar(value=False),
            "video": tk.BooleanVar(value=False),
            "image": tk.BooleanVar(value=False),
            "archive": tk.BooleanVar(value=False),
        }
        cb_specs = [
            ("📕 PDF", "pdf"),
            ("📚 E-Books", "ebook"),
            ("📘 Word", "word"),
            ("📽️ PPT", "presentation"),
            ("📊 Excel", "spreadsheet"),
            ("📝 Text", "text"),
            ("🎧 Audio", "audio"),
            ("🎬 Video", "video"),
            ("🖼️ Images", "image"),
            ("📦 ZIP", "archive"),
        ]
        for idx_cb, (lbl_txt, key_cat) in enumerate(cb_specs):
            chk = tk.Checkbutton(
                cb_frame,
                text=lbl_txt,
                variable=self.cat_vars[key_cat],
                bg="#171d27",
                fg="#e4e6eb",
                selectcolor="#0c0f14",
                activebackground="#222b38",
                activeforeground="#80cbc4",
                font=(UI_FONT, 8, "bold"),
                cursor="hand2",
                anchor="w",
            )
            chk.bind("<Enter>", lambda _e, w=chk: w.configure(fg="#80cbc4"))
            chk.bind("<Leave>", lambda _e, w=chk: w.configure(fg="#e4e6eb"))
            chk.grid(row=idx_cb // 5, column=idx_cb % 5, sticky="ew", padx=2, pady=1)

        scan_buttons = [
            ("✅", "Scan Checked Categories (All Drives)", "#00695c", self.scan_checked_categories, "Scan all connected drives for checked categories"),
            ("📁", "Scan Checked Categories in Folder...", "#2e7d32", self.scan_checked_in_folder, "Choose a folder or USB drive to scan checked categories"),
            ("🌐", "Scan ALL Connected Drives (Complete)", "#00796b", lambda: self.start_scan(get_all_drives(), SUPPORTED_EXTS), "Full non-destructive scan of all supported research files"),
            ("📕", "Scan ONLY PDF Books (.pdf)", "#1565c0", lambda: self.start_scan(get_all_drives(), {".pdf": "pdf"}), "Fast scan for PDF books across connected drives"),
            ("📽️", "Scan Presentations & Word (.pptx/.docx)", "#d84315", lambda: self.start_scan(get_all_drives(), {k: v for k, v in SUPPORTED_EXTS.items() if v in {"presentation", "word", "spreadsheet", "text"}}), "Index Word, PowerPoint, Excel, LaTeX, and text documents"),
            ("🆕", "Create New Empty Database Profile...", "#37474f", self.create_new_database_profile, "Create a fresh .json database profile for a separate collection"),
            ("🗑️", "Clear Current Database (Reset Archive)", "#b71c1c", self.clear_current_database, "Clear indexed entries from the active DB without deleting files on disk"),
        ]

        for icon, txt, color, cmd, hint in scan_buttons:
            btn = self._make_button(left_col, icon, txt, color, cmd, hint=hint)
            btn.pack(fill="x", pady=2)
            self.section1_buttons.append(btn)

        studio_buttons = [
            ("🚀", "Open Visual Library Studio (0 Sec)", "#00897b", self.launch_existing_studio, "Open the interactive visual catalog in your browser immediately"),
            ("🔄", "Rebuild Studio HTML from Active DB", "#0277bd", self.rebuild_studio_html, "Regenerate My_Ultimate_Library.html from the active database"),
            ("🧠", "Conceptual Concordance & Knowledge Graph", "#5e35b1", self.run_knowledge_graph_gui, "Map concepts and thinkers across books into a Knowledge Graph"),
            ("🔍", "Permanent Urdu & English Scanned OCR", "#00695c", self.run_ocr_gui, "Extract searchable Urdu/Arabic/English text from scanned PDFs"),
            ("⚡", "Toggle Auto-Start Background Reader Bridge", "#3949ab", self.toggle_windows_startup_bridge, "Start the localhost 3D Reader bridge automatically at login"),
            ("🔌", "Toggle Auto-Watch for External USB Drives", "#455a64", self.toggle_auto_watch, "Automatically detect and scan newly connected USB/external drives"),
            ("🧹", "Quarantine Verified SHA-256 Duplicates", "#ad1457", self.quarantine_duplicates_gui, "Safely move verified duplicate files to Duplicate_Books_Quarantine"),
            ("🩹", "Clean Missing / Deleted File Entries", "#4e342e", self.clean_missing_files_gui, "Remove stale entries whose files were deleted outside Studio"),
        ]

        self.auto_watch_btn = None
        for icon, txt, color, cmd, hint in studio_buttons:
            btn = self._make_button(right_col, icon, txt, color, cmd, hint=hint)
            btn.pack(fill="x", pady=2)
            self.section2_buttons.append(btn)
            if cmd == self.toggle_auto_watch:
                self.auto_watch_btn = btn

        # Row 4: Live Activity, Progress Bar & Log Panel
        log_frame = tk.LabelFrame(
            root,
            text=" Live Activity & Progress Log (Keep this window open for Book Reader, Cut, Delete & File Manager Bridge) ",
            font=(UI_FONT, 10, "bold"),
            fg="#9fb0c3",
            bg="#13171f",
            padx=8,
            pady=6,
        )
        log_frame.grid(row=4, column=0, sticky="nsew", padx=14, pady=(4, 10))

        status_row = tk.Frame(log_frame, bg="#13171f")
        status_row.pack(fill="x", pady=(0, 4))

        self.live_action_lbl = tk.Label(
            status_row,
            text=self._idle_status_text,
            font=(UI_FONT, 9, "bold"),
            fg="#ffd54f",
            bg="#13171f",
            anchor="w",
        )
        self.live_action_lbl.pack(side="left", fill="x", expand=True)

        self.stop_btn = self._make_button(
            status_row, "⏹", "Stop Scan", "#c62828", self.request_cancel,
            hint="Stop the active scan safely and save progress so far", compact=True,
        )
        self.stop_btn.set_enabled(False)
        self.stop_btn.pack(side="right", padx=(8, 0))

        self.progress_bar = ttk.Progressbar(
            log_frame,
            style="Studio.Horizontal.TProgressbar",
            orient="horizontal",
            mode="determinate",
            maximum=100,
            value=0,
        )
        self.progress_bar.pack(fill="x", pady=(0, 5))

        self.log_box = scrolledtext.ScrolledText(
            log_frame,
            height=8,
            bg="#090c10",
            fg="#80cbc4",
            font=(MONO_FONT, 10),
            relief="flat",
        )
        self.log_box.pack(fill="both", expand=True)

        self.refresh_status_bar()
        self.log(f"Ready! Book Reader & File Manager Bridge is active on 127.0.0.1:{LOCAL_PORT} (v{__version__}).")
        if auto_discover:
            self.root.after(120, self.run_startup_db_discovery)

    def _safe_ui(self, fn):
        try:
            if self.root.winfo_exists():
                self.root.after(0, fn)
        except tk.TclError:
            pass

    def _on_button_hover_hint(self, hint_text: str):
        if self.is_busy or not hasattr(self, "live_action_lbl"):
            return
        try:
            if hint_text:
                self.live_action_lbl.config(text=f"💡 {hint_text}", fg="#80cbc4")
            else:
                self.live_action_lbl.config(text=self._idle_status_text, fg="#ffd54f")
        except tk.TclError:
            pass

    def _apply_category_preset(self, mode: str):
        if mode == "all":
            for var in self.cat_vars.values():
                var.set(True)
        elif mode == "pdf":
            for key, var in self.cat_vars.items():
                var.set(key == "pdf")

    def _apply_window_icon(self):
        try:
            ico_path = get_resource_path("assets", "app_icon.ico")
            if sys.platform == "win32" and ico_path.is_file():
                self.root.iconbitmap(str(ico_path))
            png_path = get_resource_path("assets", "app_icon.png")
            if png_path.is_file():
                self._icon_photo = tk.PhotoImage(file=str(png_path))
                self.root.iconphoto(True, self._icon_photo)
        except Exception:
            pass

    def _make_button(self, parent, icon, text, color, command, hint="", compact=False):
        """Create a dynamic aligned button with consistent icon slot and hover/press feedback."""
        return ModernActionButton(
            parent,
            icon=icon,
            text=text,
            color=color,
            command=command,
            hint=hint,
            on_hover=self._on_button_hover_hint,
            compact=compact,
        )

    def request_cancel(self):
        if not self.is_busy:
            return
        self.cancel_event.set()
        self.stop_btn.set_enabled(False)
        self.log("Stopping current scan cleanly... saving completed entries...")

    def _set_busy_ui(self, busy: bool, indeterminate: bool = False):
        def _apply():
            try:
                if hasattr(self, "stop_btn"):
                    self.stop_btn.set_enabled(busy)
                if hasattr(self, "progress_bar"):
                    if busy and indeterminate:
                        self.progress_bar.configure(mode="indeterminate")
                        self.progress_bar.start(14)
                    else:
                        self.progress_bar.stop()
                        self.progress_bar.configure(mode="determinate", maximum=100, value=0)
            except tk.TclError:
                pass
        self._safe_ui(_apply)

    def _update_progress(self, current: int, total: int, label_text: str = ""):
        def _apply():
            try:
                if hasattr(self, "progress_bar"):
                    self.progress_bar.stop()
                    self.progress_bar.configure(mode="determinate", maximum=max(1, total), value=min(total, current))
                if label_text and hasattr(self, "live_action_lbl"):
                    self.live_action_lbl.config(text=label_text, fg="#ffd54f")
            except tk.TclError:
                pass
        self._safe_ui(_apply)

    def open_user_guide(self):
        guide = get_resource_path("docs", "User_Guide.html")
        if guide.is_file():
            webbrowser.open(path_to_file_uri(guide))
            self.log("Opened bilingual User Guide in your web browser.")
        else:
            messagebox.showinfo("User Guide", "User Guide HTML file was not found in the docs folder.")

    def open_data_folder(self):
        try:
            DATA_DIR.mkdir(parents=True, exist_ok=True)
            open_with_default_app(DATA_DIR)
            self.log(f"Opened Data Folder: {DATA_DIR}")
        except Exception as e:
            messagebox.showerror("Error", f"Could not open data folder:\n{e}")

    def log(self, msg):
        timestamp = datetime.datetime.now().strftime("%H:%M:%S")
        self._safe_ui(lambda: self._append_log(f"[{timestamp}] {msg}\n"))

    def _append_log(self, line):
        try:
            self.log_box.insert("end", line)
            self.log_box.see("end")
            self._idle_status_text = "⚡ " + line.strip()
            if hasattr(self, "live_action_lbl"):
                self.live_action_lbl.config(text=self._idle_status_text, fg="#ffd54f")
        except tk.TclError:
            pass

    def _apply_status_bar_stats(self, stats: dict):
        db_name = Path(DB_FILE).name
        total = stats.get("total", 0)
        db_status = f"{total:,} Files [{db_name}]" if total else f"Empty [{db_name}]"
        ocr_status = "Ready" if TESSERACT_READY else "Optional"
        try:
            self.status_lbl.config(text=f"Active DB: {db_status}  |  Urdu OCR: {ocr_status}  |  Data: {DATA_DIR}")
            if hasattr(self, "analytics_lbl"):
                self.analytics_lbl.config(
                    text=(
                        f"📊 Library Breakdown:  📕 PDFs: {stats.get('pdfs', 0):,}  |  "
                        f"📘 Docs/PPT: {stats.get('docs', 0):,}  |  🎬 Media: {stats.get('media', 0):,}  |  "
                        f"💾 Total Size: {stats.get('total_gb', 0.0)} GB"
                    )
                )
        except tk.TclError:
            pass

    def refresh_status_bar(self):
        stats = DB_INDEX.get_cached_stats_nowait()
        if stats is not None:
            self._apply_status_bar_stats(stats)
            return
        db_name = Path(DB_FILE).name
        ocr_status = "Ready" if TESSERACT_READY else "Optional"
        try:
            self.status_lbl.config(text=f"Active DB: Loading [{db_name}]...  |  Urdu OCR: {ocr_status}  |  Data: {DATA_DIR}")
            if hasattr(self, "analytics_lbl"):
                self.analytics_lbl.config(text="📊 Library Breakdown: Loading database stats...")
        except tk.TclError:
            pass

        def _warm():
            loaded_stats = DB_INDEX.get_stats()
            self._safe_ui(lambda: self._apply_status_bar_stats(loaded_stats))

        threading.Thread(target=_warm, daemon=True).start()

    def _refresh_banner_async(self, active_count=None):
        def _bg():
            try:
                found = discover_existing_databases(deep=False)
                cnt = active_count if active_count is not None else DB_INDEX.get_stats()["total"]
                self._safe_ui(lambda: self._update_db_banner(found, cnt))
            except Exception:
                pass

        threading.Thread(target=_bg, daemon=True).start()

    def _update_db_banner(self, found_list, active_count: int):
        self.discovered_dbs = found_list or []
        try:
            active_name = Path(DB_FILE).name
            if active_count > 0:
                extra_count = sum(1 for d in self.discovered_dbs if not d.get("is_active"))
                extra_txt = f" (+{extra_count} other DB profile{'s' if extra_count != 1 else ''} found on PC)" if extra_count > 0 else ""
                self.db_banner.configure(bg="#122320", highlightbackground="#2e7d32")
                self.db_banner_lbl.configure(
                    text=f"✅ Active Database Loaded: {active_name} ({active_count:,} files){extra_txt}",
                    fg="#a5d6a7",
                    bg="#122320",
                )
                self.db_banner_load_btn.set_content(icon="📂", text="Switch DB" if extra_count else "Browse DB...", color="#00838f")
            elif self.discovered_dbs:
                top = self.discovered_dbs[0]
                cnt_txt = f"{top['entry_count']:,} files, " if top.get("entry_count") is not None else ""
                self.db_banner.configure(bg="#261e12", highlightbackground="#ffb300")
                self.db_banner_lbl.configure(
                    text=(
                        f"💾 Existing Database Found! {top['name']} ({cnt_txt}{top['size_mb']} MB) — "
                        f"{len(self.discovered_dbs)} DB(s) discovered. Click 'Load Found DB' to open immediately!"
                    ),
                    fg="#ffd54f",
                    bg="#261e12",
                )
                self.db_banner_load_btn.set_content(icon="📂", text=f"Load Found DB ({len(self.discovered_dbs)})", color="#e65100")
            else:
                self.db_banner.configure(bg="#151b24", highlightbackground="#37474f")
                self.db_banner_lbl.configure(
                    text=f"ℹ️ No populated database loaded yet ({active_name} is empty). Load an existing .json profile or scan folders below.",
                    fg="#b0bec5",
                    bg="#151b24",
                )
                self.db_banner_load_btn.set_content(icon="📂", text="Load .json DB...", color="#00838f")
        except tk.TclError:
            pass

    def run_startup_db_discovery(self):
        def _discover():
            try:
                found = discover_existing_databases(deep=False)
                active_cnt = DB_INDEX.get_stats()["total"]
                self._safe_ui(lambda: self._update_db_banner(found, active_cnt))
                if active_cnt > 0:
                    self.log(f"Database ready: {Path(DB_FILE).name} ({active_cnt:,} indexed files).")
                    if is_html_interface_stale() and not self.is_busy:
                        self.log("Active DB or Studio template changed — auto-syncing My_Ultimate_Library.html...")
                        try:
                            db_data = load_database()
                            if db_data:
                                generate_html_interface(db_data)
                                db_data.clear()
                                self.log("My_Ultimate_Library.html auto-synced cleanly (ready in 0 sec).")
                        except Exception as sync_err:
                            self.log(f"Background HTML auto-sync note: {sync_err}")
                elif found:
                    self.log(f"Auto-discovery found {len(found)} existing database profile(s): {found[0]['path']}")
                else:
                    self.log("No pre-existing library database found in default folders. Click 'Find DBs on PC' or scan folders to build one.")
            except Exception:
                pass

        threading.Thread(target=_discover, daemon=True).start()

    def scan_for_existing_databases_gui(self):
        if self.is_busy:
            messagebox.showinfo("Busy", "Another operation is currently in progress. Please wait.")
            return
        self.is_busy = True
        self._set_busy_ui(True, indeterminate=True)
        self.log("Searching connected drives & user folders for existing .json library databases...")

        def _deep_discover():
            try:
                found = discover_existing_databases(deep=True)
                active_cnt = DB_INDEX.get_stats()["total"]
                self._safe_ui(lambda: self._update_db_banner(found, active_cnt))
                if found:
                    self.log(f"Database search complete: found {len(found)} library database(s).")
                    self._safe_ui(self.open_discovered_dbs_dialog)
                else:
                    self.log("No existing library .json databases found across scanned drives.")
                    self._safe_ui(
                        lambda: messagebox.showinfo(
                            "No Databases Found",
                            "No existing Research Studio .json databases were found in Studio folders or top drive directories.\n\n"
                            "You can browse manually with 'Switch / Load Database Profile (.json)...' or scan your books below.",
                        )
                    )
            finally:
                self.is_busy = False
                self._set_busy_ui(False)

        threading.Thread(target=_deep_discover, daemon=True).start()

    def open_discovered_dbs_dialog(self):
        if not self.discovered_dbs:
            self.import_existing_database()
            return

        dlg = tk.Toplevel(self.root)
        dlg.title("📂 Existing Research Studio Databases Found")
        dlg.geometry("760x380")
        dlg.configure(bg="#151a22")
        dlg.transient(self.root)
        dlg.grab_set()

        tk.Label(
            dlg,
            text=f"📂 Found {len(self.discovered_dbs)} Existing Library Database Profile(s)",
            font=(UI_FONT, 12, "bold"),
            fg="#4db6ac",
            bg="#151a22",
        ).pack(anchor="w", padx=16, pady=(14, 4))

        tk.Label(
            dlg,
            text="Select a database below to switch immediately, or browse manually for another .json file:",
            font=(UI_FONT, 9),
            fg="#b0bec5",
            bg="#151a22",
        ).pack(anchor="w", padx=16, pady=(0, 8))

        list_frame = tk.Frame(dlg, bg="#0c0e12", highlightbackground="#2a3545", highlightthickness=1)
        list_frame.pack(fill="both", expand=True, padx=16, pady=4)

        sb = tk.Scrollbar(list_frame)
        sb.pack(side="right", fill="y")

        lb = tk.Listbox(
            list_frame,
            bg="#0c0e12",
            fg="#e4e6eb",
            selectbackground="#00897b",
            selectforeground="#ffffff",
            font=(MONO_FONT, 9),
            relief="flat",
            yscrollcommand=sb.set,
            activestyle="none",
        )
        lb.pack(side="left", fill="both", expand=True, padx=4, pady=4)
        sb.config(command=lb.yview)

        for info in self.discovered_dbs:
            tag = "[ACTIVE] " if info.get("is_active") else ""
            cnt = f"{info['entry_count']:,} files | " if info.get("entry_count") is not None else ""
            dt_str = datetime.datetime.fromtimestamp(info["mtime"]).strftime("%Y-%m-%d %H:%M") if info.get("mtime") else ""
            lb.insert("end", f"{tag}{info['name']}  ({cnt}{info['size_mb']} MB | {dt_str})  —  {info['path']}")

        if self.discovered_dbs:
            lb.selection_set(0)

        def _load_selected():
            sel = lb.curselection()
            if not sel:
                return
            chosen = self.discovered_dbs[sel[0]]["path"]
            dlg.destroy()
            self._load_database_from_path(str(chosen))

        def _browse_manual():
            dlg.destroy()
            self.import_existing_database()

        lb.bind("<Double-Button-1>", lambda _e: _load_selected())

        btn_row = tk.Frame(dlg, bg="#151a22")
        btn_row.pack(fill="x", padx=16, pady=12)
        ModernActionButton(
            btn_row, "✖", "Close", "#37474f", dlg.destroy, compact=True
        ).pack(side="right", padx=(6, 0))
        ModernActionButton(
            btn_row, "🔍", "Browse Manually...", "#1565c0", _browse_manual, compact=True
        ).pack(side="right", padx=6)
        ModernActionButton(
            btn_row, "✅", "Load Selected Database", "#00897b", _load_selected, compact=True
        ).pack(side="right", padx=6)

    def quick_search_in_studio(self):
        q = (self.quick_search_entry.get() or "").strip()
        if not HTML_OUTPUT.is_file():
            messagebox.showinfo("Not Built Yet", "Studio HTML not found. Click 'Rebuild Studio HTML' or run a scan first.")
            return
        uri = path_to_file_uri(HTML_OUTPUT)
        if q:
            uri += "?q=" + urllib.parse.quote(q)
        webbrowser.open(uri)
        self.log(f"Opened Library Studio{f' searching for: {q}' if q else ''}.")

    def create_new_database_profile(self):
        if self.is_busy:
            messagebox.showinfo("Busy", "Another operation is currently in progress. Please wait.")
            return
        new_path = filedialog.asksaveasfilename(
            title="Create New Empty Database Profile (.json)",
            initialdir=str(DATA_DIR),
            initialfile="custom_library.json",
            defaultextension=".json",
            filetypes=[("JSON Database", "*.json")],
        )
        if not new_path:
            return
        set_active_db_file(Path(new_path))
        save_database({})
        generate_html_interface({})
        self.refresh_status_bar()
        self._refresh_banner_async(active_count=0)
        self.log(f"Created and switched to new empty database: {DB_FILE}")
        messagebox.showinfo("New Database Ready", f"Switched to new empty database:\n{DB_FILE}\n\nYou can now scan any folder or drive into this clean profile!")

    def clear_current_database(self):
        if self.is_busy:
            messagebox.showinfo("Busy", "Another operation is currently in progress. Please wait.")
            return
        total_entries = DB_INDEX.get_stats()["total"]
        if not messagebox.askyesno(
            "Clear Active Database",
            f"Are you sure you want to clear all {total_entries:,} indexed entries from:\n{DB_FILE}\n\n"
            "(Your actual PDF/book files on disk will NOT be touched—only the index list is cleared.)",
        ):
            return
        save_database({})
        generate_html_interface({})
        self.refresh_status_bar()
        self._refresh_banner_async(active_count=0)
        self.log(f"Cleared active database: {DB_FILE}")
        messagebox.showinfo("Database Cleared", "Active database is now empty and ready for fresh scanning or import.")

    def clean_missing_files_gui(self):
        if self.is_busy:
            return
        if DB_INDEX.get_stats()["total"] == 0:
            messagebox.showwarning("No Database", "Active database is empty.")
            return
        self.is_busy = True
        self._set_busy_ui(True, indeterminate=True)

        def _clean_worker():
            try:
                db = load_database()
                online_roots = get_all_drives()
                removed = 0
                for p in list(db.keys()):
                    if is_path_online(p, online_roots) and not os.path.exists(p):
                        db.pop(p, None)
                        removed += 1
                if removed > 0:
                    save_database(db)
                    generate_html_interface(db)
                    self._safe_ui(self.refresh_status_bar)
                    found = discover_existing_databases(deep=False)
                    db_len = len(db)
                    self._safe_ui(lambda: self._update_db_banner(found, db_len))
                self.log(f"Cleaned {removed:,} missing/deleted file entries from database.")
            finally:
                self.is_busy = False
                self._set_busy_ui(False)

        threading.Thread(target=_clean_worker, daemon=True).start()

    def start_scan(self, paths, allowed_exts):
        if self.is_busy:
            messagebox.showinfo("Busy", "Another operation is currently in progress. Please wait.")
            return
        self.is_busy = True
        self.cancel_event.clear()
        threading.Thread(target=self._worker_scan, args=(paths, allowed_exts), daemon=True).start()

    def _get_selected_exts_from_checkboxes(self):
        chosen_cats = {cat for cat, var in self.cat_vars.items() if var.get()}
        if not chosen_cats:
            return {}
        return {ext: cat for ext, cat in SUPPORTED_EXTS.items() if cat in chosen_cats}

    def scan_checked_categories(self):
        allowed = self._get_selected_exts_from_checkboxes()
        if not allowed:
            messagebox.showwarning("No Category Selected", "Please tick at least one file category checkbox above (e.g. PDF).")
            return
        self.start_scan(get_all_drives(), allowed)

    def scan_checked_in_folder(self):
        allowed = self._get_selected_exts_from_checkboxes()
        if not allowed:
            messagebox.showwarning("No Category Selected", "Please tick at least one file category checkbox above (e.g. PDF).")
            return
        folder = filedialog.askdirectory(title="Select Folder or External USB Drive to Scan")
        if folder:
            self.start_scan([folder], allowed)

    def toggle_windows_startup_bridge(self):
        if sys.platform != "win32":
            messagebox.showinfo(
                "Background Bridge",
                "On macOS/Linux, you can run with '--bridge-only' in background at login. "
                "Even without it, the HTML Book Reader now automatically opens PDFs in Standalone Browser Mode!",
            )
            return
        try:
            startup_dir = Path(os.environ.get("APPDATA", "")) / "Microsoft" / "Windows" / "Start Menu" / "Programs" / "Startup"
            startup_dir.mkdir(parents=True, exist_ok=True)
            vbs_path = startup_dir / "DrFarooq_Research_Studio_Bridge.vbs"
            if vbs_path.is_file():
                vbs_path.unlink()
                self.log("Removed background Reader Bridge from Windows Startup.")
                messagebox.showinfo("Startup Disabled", "Background Reader Bridge removed from Windows Startup.")
                return
            if getattr(sys, "frozen", False):
                exe_str = str(Path(sys.executable).resolve())
                if not Path(exe_str).is_file() or any(ch in exe_str for ch in ("\r", "\n", "\x00")):
                    raise ValueError("Invalid executable path for startup registration.")
                cmd = f'"{exe_str}" --bridge-only'
            else:
                run_py = Path(__file__).resolve().parents[2] / "run.py"
                target_script = run_py if run_py.is_file() else Path(__file__).resolve()
                pythonw = Path(sys.executable).with_name("pythonw.exe")
                py_exe = str((pythonw if pythonw.is_file() else Path(sys.executable)).resolve())
                target_str = str(target_script.resolve())
                if not Path(py_exe).is_file() or not Path(target_str).is_file():
                    raise ValueError("Python launcher or target script path does not exist.")
                if any(ch in val for val in (py_exe, target_str) for ch in ("\r", "\n", "\x00")):
                    raise ValueError("Unsafe control characters detected in startup path.")
                cmd = f'"{py_exe}" "{target_str}" --bridge-only'
            vbs_content = f'Set WshShell = CreateObject("WScript.Shell")\nWshShell.Run "{cmd.replace(chr(34), chr(34)*2)}", 0, False\n'
            vbs_path.write_text(vbs_content, encoding="utf-8")
            self.log("Enabled silent Auto-Start Reader Bridge on Windows login!")
            messagebox.showinfo(
                "Auto-Start Enabled",
                "Silent Background Reader Bridge is now enabled!\n\n"
                "Even after restarting your PC, you can open My_Ultimate_Library.html directly and flip pages in the 3D Book Reader immediately.",
            )
        except Exception as e:
            messagebox.showerror("Startup Error", f"Could not update Windows Startup:\n{e}")

    def scan_custom_folder(self):
        folder = filedialog.askdirectory(title="Select Folder or External USB Drive to Scan")
        if folder:
            self.start_scan([folder], SUPPORTED_EXTS)

    def _worker_scan(self, search_paths, allowed_exts):
        self._set_busy_ui(True, indeterminate=True)
        scan_t0 = time.monotonic()
        try:
            db = load_database()
            self.log("Fast-scanning target folders (Non-Destructive Merge Mode)...")

            def _on_walk_progress(found_n, cur_dir):
                short_dir = cur_dir if len(cur_dir) <= 55 else "..." + cur_dir[-52:]
                self._safe_ui(
                    lambda n=found_n, sd=short_dir: self.live_action_lbl.config(
                        text=f"⚡ Scanning directories... {n:,} matching files found ({sd})",
                        fg="#80cbc4",
                    )
                    if hasattr(self, "live_action_lbl") and self.root.winfo_exists() else None
                )

            discovered = fast_scan_files(
                search_paths, allowed_exts, cancel_event=self.cancel_event, progress_cb=_on_walk_progress
            )
            if self.cancel_event.is_set():
                self.log("Directory scan cancelled before indexing.")
                return

            to_index = []
            skipped_count = 0
            dirty = False
            for item in discovered:
                full_path, _fname, ftype, drv_label, mtime, _size = item
                existing = db.get(full_path)
                if isinstance(existing, dict) and existing.get("thumb"):
                    old_mtime = float(existing.get("mtime") or 0)
                    if abs(old_mtime - float(mtime)) < 5.0:
                        if existing.get("drive_label") != drv_label or existing.get("type") != ftype:
                            existing["drive_label"] = drv_label
                            existing["type"] = ftype
                            dirty = True
                        skipped_count += 1
                        continue
                to_index.append(item)

            workers = min(8, (os.cpu_count() or 4) * 2)
            self.log(
                f"Found {len(discovered):,} files ({skipped_count:,} unchanged skipped instantly; "
                f"{len(to_index):,} to index using {workers} parallel workers)..."
            )

            new_count, updated_count = 0, 0
            if to_index:
                idx_t0 = time.monotonic()
                last_ui_t = idx_t0
                last_save_t = idx_t0
                processed = 0
                total_todo = len(to_index)
                batch_size = 256

                with concurrent.futures.ThreadPoolExecutor(max_workers=workers) as pool:
                    for b_start in range(0, total_todo, batch_size):
                        if self.cancel_event.is_set():
                            break
                        batch = to_index[b_start : b_start + batch_size]
                        futures = [pool.submit(_index_single_file, item) for item in batch]
                        for fut in concurrent.futures.as_completed(futures):
                            processed += 1
                            try:
                                full_path, entry = fut.result()
                            except Exception:
                                continue
                            if entry is not None:
                                is_new = full_path not in db
                                db[full_path] = entry
                                if is_new:
                                    new_count += 1
                                else:
                                    updated_count += 1
                                dirty = True

                            now = time.monotonic()
                            if now - last_ui_t >= 0.2 or processed == total_todo:
                                last_ui_t = now
                                elapsed = max(0.05, now - idx_t0)
                                rate = processed / elapsed
                                pct = int((processed * 100) / max(1, total_todo))
                                self._update_progress(
                                    processed,
                                    total_todo,
                                    f"⚡ Indexing {processed:,}/{total_todo:,} ({pct}%) — {rate:.1f} files/s",
                                )

                            if (new_count + updated_count) > 0 and ((processed % 250 == 0) or (now - last_save_t >= 30.0)):
                                last_save_t = now
                                save_database(db)
                                self.log(f"Progress: {processed:,} / {total_todo:,} indexed (Auto-saved)...")

            if dirty or not Path(DB_FILE).is_file():
                save_database(db)

            total_secs = round(time.monotonic() - scan_t0, 2)
            if self.cancel_event.is_set():
                self.log(
                    f"Scan stopped by user after {total_secs}s. Saved progress — Added: {new_count:,} | Updated: {updated_count:,} | Total DB: {len(db):,}"
                )
            else:
                self.log(
                    f"Scan Complete in {total_secs}s! Added: {new_count:,} | Updated: {updated_count:,} | Skipped: {skipped_count:,} | Total DB: {len(db):,}"
                )

            self._set_busy_ui(True, indeterminate=True)
            self.log("Building Visual Library Studio HTML...")
            generate_html_interface(db)
            self._safe_ui(self.refresh_status_bar)
            found = discover_existing_databases(deep=False)
            db_len = len(db)
            self._safe_ui(lambda: self._update_db_banner(found, db_len))
            if not self.cancel_event.is_set():
                webbrowser.open(path_to_file_uri(HTML_OUTPUT))
                self.log("Studio launched in your default web browser!")
        finally:
            self.is_busy = False
            self._set_busy_ui(False)

    def _load_database_from_path(self, selected: str):
        if self.is_busy:
            messagebox.showinfo("Busy", "Another operation is currently in progress. Please wait.")
            return
        self.is_busy = True
        self._set_busy_ui(True, indeterminate=True)
        self.log(f"Loading database from: {selected} ...")

        def _import_worker():
            try:
                with open(selected, "r", encoding="utf-8") as f:
                    data = json.load(f)
                is_valid, count = validate_database_dict(data)
                if not is_valid:
                    self._safe_ui(
                        lambda: messagebox.showerror(
                            "Invalid Database",
                            "The selected JSON file is empty or is not a valid Research Studio library database.",
                        )
                    )
                    return
                set_active_db_file(Path(selected))
                DB_INDEX.update_from_dict(data, Path(selected))
                self._safe_ui(self.refresh_status_bar)
                found = discover_existing_databases(deep=False)
                self._safe_ui(lambda: self._update_db_banner(found, count))
                self.log(f"Switched active database to {Path(selected).name} ({count:,} indexed files). Building Studio HTML...")
                generate_html_interface(data)
                data.clear()
                self.log("Studio HTML ready! Opening in browser...")
                webbrowser.open(path_to_file_uri(HTML_OUTPUT))
            except Exception as e:
                err_msg = str(e)
                self._safe_ui(lambda: messagebox.showerror("Import Error", f"Could not load database:\n{err_msg}"))
            finally:
                self.is_busy = False
                self._set_busy_ui(False)

        threading.Thread(target=_import_worker, daemon=True).start()

    def import_existing_database(self):
        if self.is_busy:
            messagebox.showinfo("Busy", "Another operation is currently in progress. Please wait.")
            return
        selected = filedialog.askopenfilename(
            title="Select Existing library_database.json File",
            initialdir=str(DATA_DIR) if DATA_DIR.is_dir() else str(Path.home()),
            filetypes=[("JSON Database", "*.json"), ("All Files", "*.*")],
        )
        if not selected:
            return
        self._load_database_from_path(selected)

    def rebuild_studio_html(self):
        if self.is_busy:
            return
        if DB_INDEX.get_stats()["total"] == 0:
            messagebox.showwarning("No Database", "No database found yet. Please run a scan first!")
            return
        self.is_busy = True
        self._set_busy_ui(True, indeterminate=True)

        def _rebuild():
            try:
                db = load_database()
                self.log(f"Rebuilding Studio HTML for {len(db):,} items...")
                generate_html_interface(db)
                self.log("Studio HTML updated! Opening in browser...")
                webbrowser.open(path_to_file_uri(HTML_OUTPUT))
            finally:
                self.is_busy = False
                self._set_busy_ui(False)

        threading.Thread(target=_rebuild, daemon=True).start()

    def launch_existing_studio(self):
        stats_cnt = DB_INDEX.get_stats()["total"]
        if not HTML_OUTPUT.is_file() or (stats_cnt > 0 and is_html_interface_stale()):
            if stats_cnt == 0:
                messagebox.showinfo("Not Built Yet", "Studio HTML not found. Click 'Rebuild Studio HTML' or run a scan first.")
                return
            if self.is_busy:
                if HTML_OUTPUT.is_file():
                    webbrowser.open(path_to_file_uri(HTML_OUTPUT))
                    self.log("Opened existing Studio HTML (another task is busy).")
                else:
                    messagebox.showinfo("Busy", "Another operation is currently in progress. Please wait.")
                return
            self.is_busy = True
            self._set_busy_ui(True, indeterminate=True)
            self.log("Syncing Studio HTML with active database before opening...")

            def _auto_sync_launch():
                try:
                    db = load_database()
                    generate_html_interface(db)
                    db.clear()
                    self.log("Studio HTML synced! Opening in browser...")
                    webbrowser.open(path_to_file_uri(HTML_OUTPUT))
                except Exception as e:
                    err_msg = str(e)
                    self._safe_ui(lambda: messagebox.showerror("Launch Error", f"Could not sync Studio HTML:\n{err_msg}"))
                finally:
                    self.is_busy = False
                    self._set_busy_ui(False)

            threading.Thread(target=_auto_sync_launch, daemon=True).start()
            return
        webbrowser.open(path_to_file_uri(HTML_OUTPUT))
        self.log("Opened existing Visual Library Studio in browser (0 sec).")

    def quarantine_duplicates_gui(self):
        if self.is_busy:
            return
        if DB_INDEX.get_stats()["total"] == 0:
            messagebox.showwarning("No Database", "No database found.")
            return
        if not messagebox.askyesno("Quarantine Duplicates", "Move all verified SHA-256 duplicate files safely to 'Duplicate_Books_Quarantine' folder?"):
            return
        self.is_busy = True
        self._set_busy_ui(True, indeterminate=True)

        def _dup():
            try:
                db = load_database()
                QUARANTINE_FOLDER.mkdir(parents=True, exist_ok=True)
                seen = {}
                moved, saved_mb = 0, 0.0
                for full_path, info in list(db.items()):
                    h = info.get("hash")
                    if h and h in seen and os.path.exists(full_path):
                        src_p = Path(full_path)
                        dest = QUARANTINE_FOLDER / src_p.name
                        c = 1
                        while dest.exists():
                            dest = QUARANTINE_FOLDER / f"{src_p.stem}_{c}{src_p.suffix}"
                            c += 1
                        PDF_CACHE.invalidate_path(full_path)
                        shutil.move(full_path, str(dest))
                        db.pop(full_path, None)
                        saved_mb += info.get("size_mb", 0)
                        moved += 1
                    elif h:
                        seen[h] = full_path
                if moved > 0:
                    save_database(db)
                    self._safe_ui(self.refresh_status_bar)
                    found = discover_existing_databases(deep=False)
                    db_len = len(db)
                    self._safe_ui(lambda: self._update_db_banner(found, db_len))
                self.log(f"Quarantined {moved} verified duplicate files ({round(saved_mb, 2)} MB freed).")
            finally:
                self.is_busy = False
                self._set_busy_ui(False)

        threading.Thread(target=_dup, daemon=True).start()

    def toggle_auto_watch(self):
        if self.auto_watch_active:
            self.auto_watch_active = False
            if self.auto_watch_btn is not None:
                self.auto_watch_btn.set_content(
                    icon="🔌", text="Toggle Auto-Watch for External USB Drives", color="#455a64"
                )
            self.log("Auto-Watch for USB/External Drives stopped.")
            return
        self.auto_watch_active = True
        if self.auto_watch_btn is not None:
            self.auto_watch_btn.set_content(
                icon="🟢", text="Auto-Watch ACTIVE (Click to Stop)", color="#2e7d32"
            )
        self.log("Auto-Watch ACTIVE: Connect any USB or External Hard Drive to index automatically...")

        def _watch():
            known = set(get_all_drives())
            while self.auto_watch_active:
                time.sleep(3)
                curr = set(get_all_drives())
                added = curr - known
                if added and not self.is_busy:
                    for drv in sorted(added):
                        self.log(f"New external drive detected: {get_drive_label(drv)}")
                        self.is_busy = True
                        self.cancel_event.clear()
                        self._worker_scan([drv], SUPPORTED_EXTS)
                known = curr

        threading.Thread(target=_watch, daemon=True).start()

    def run_knowledge_graph_gui(self):
        if self.is_busy:
            messagebox.showinfo("Busy", "Another operation is currently in progress. Please wait.")
            return
        total_cnt = DB_INDEX.get_stats()["total"]
        if total_cnt == 0:
            messagebox.showwarning("No Database", "Please scan your books first!")
            return

        dlg = tk.Toplevel(self.root)
        dlg.title("🧠 Conceptual Concordance & Knowledge Graph Builder")
        dlg.geometry("640x475")
        dlg.minsize(560, 420)
        dlg.configure(bg="#151a22")
        dlg.transient(self.root)
        dlg.grab_set()

        tk.Label(
            dlg,
            text="🧠 Build Conceptual Concordance & Knowledge Graph",
            font=(UI_FONT, 12, "bold"),
            fg="#b39ddb",
            bg="#151a22",
        ).pack(anchor="w", padx=16, pady=(14, 2))
        tk.Label(
            dlg,
            text=f"Active archive: {Path(DB_FILE).name} ({total_cnt:,} items). Add 2+ concepts to plot co-occurrence links.",
            font=(UI_FONT, 9),
            fg="#90a4ae",
            bg="#151a22",
        ).pack(anchor="w", padx=16, pady=(0, 10))

        step1 = tk.LabelFrame(
            dlg,
            text=" Step 1 · Concepts or Thinkers (comma-separated, Urdu or English) ",
            font=(UI_FONT, 9, "bold"),
            fg="#80cbc4",
            bg="#11161d",
            padx=12,
            pady=8,
        )
        step1.pack(fill="x", padx=16, pady=(0, 8))

        terms_var = tk.StringVar()
        terms_entry = tk.Entry(
            step1,
            textvariable=terms_var,
            font=(UI_FONT, 11),
            bg="#0c0e12",
            fg="#ffffff",
            insertbackground="#ffffff",
            relief="flat",
        )
        terms_entry.pack(fill="x", ipady=6)

        preset_row = tk.Frame(step1, bg="#11161d")
        preset_row.pack(fill="x", pady=(8, 0))
        tk.Label(preset_row, text="Presets:", font=(UI_FONT, 8), fg="#8b949e", bg="#11161d").pack(side="left", padx=(0, 6))
        for p_label, p_val in (
            ("🕌 Urdu Literature", "تنقید, معنی, علامت"),
            ("📜 Islamic Studies", "قرآن, حدیث, فقہ, تصوف"),
            ("⚖️ Critical Theory", "Marx, Hegel, History, Ideology"),
        ):
            tk.Button(
                preset_row,
                text=p_label,
                font=(UI_FONT, 8, "bold"),
                bg="#1c2430",
                fg="#cfd8dc",
                activebackground="#2c384a",
                activeforeground="#ffffff",
                relief="flat",
                cursor="hand2",
                padx=8,
                pady=3,
                command=lambda v=p_val: terms_var.set(v),
            ).pack(side="left", padx=(0, 6))

        step2 = tk.LabelFrame(
            dlg,
            text=" Step 2 · Optional Folder / Title Filter ",
            font=(UI_FONT, 9, "bold"),
            fg="#80cbc4",
            bg="#11161d",
            padx=12,
            pady=8,
        )
        step2.pack(fill="x", padx=16, pady=(0, 8))
        filter_var = tk.StringVar()
        tk.Entry(
            step2,
            textvariable=filter_var,
            font=(UI_FONT, 10),
            bg="#0c0e12",
            fg="#ffffff",
            insertbackground="#ffffff",
            relief="flat",
        ).pack(fill="x", ipady=5)

        step3 = tk.LabelFrame(
            dlg,
            text=" Step 3 · Search Speed & Depth ",
            font=(UI_FONT, 9, "bold"),
            fg="#80cbc4",
            bg="#11161d",
            padx=12,
            pady=8,
        )
        step3.pack(fill="x", padx=16, pady=(0, 10))
        mode_var = tk.StringVar(value="fast" if total_cnt > 150 else "balanced")
        live_ocr_var = tk.BooleanVar(value=False)

        for m_val, m_txt in (
            ("fast", "⚡ Instant (<1 sec) — Search titles, folders, notes, tags & OCR cache"),
            ("balanced", "⚖️ Balanced (Recommended) — First 40 pages/PDF + Word, PPTX & Text"),
            ("deep", "🔍 Deep Scan (All Pages) — Every page across matched files"),
        ):
            tk.Radiobutton(
                step3,
                text=m_txt,
                variable=mode_var,
                value=m_val,
                bg="#11161d",
                fg="#e4e6eb",
                selectcolor="#0c0e12",
                activebackground="#11161d",
                activeforeground="#80cbc4",
                font=(UI_FONT, 9),
                anchor="w",
            ).pack(fill="x", pady=1)

        tk.Checkbutton(
            step3,
            text="Run live Urdu/English OCR on unindexed scanned PDFs (first 15 pages/book)",
            variable=live_ocr_var,
            bg="#11161d",
            fg="#b0bec5",
            selectcolor="#0c0e12",
            activebackground="#11161d",
            activeforeground="#80cbc4",
            font=(UI_FONT, 8),
            anchor="w",
        ).pack(fill="x", pady=(6, 0))

        btn_row = tk.Frame(dlg, bg="#151a22")
        btn_row.pack(fill="x", padx=16, pady=(4, 12))

        def _launch_build():
            raw_val = terms_var.get().strip()
            terms = [t.strip() for t in re.split(r"[,،]+", raw_val) if t.strip()]
            if not terms:
                messagebox.showwarning("Concepts Needed", "Please enter at least one concept or pick a preset.", parent=dlg)
                return
            sel_mode = mode_var.get()
            folder_kw = filter_var.get().strip()
            use_ocr = bool(live_ocr_var.get()) and sel_mode != "fast"
            dlg.destroy()

            self.is_busy = True
            self.cancel_event.clear()
            self._set_busy_ui(True, indeterminate=(sel_mode == "fast"))

            def _kg():
                try:
                    count, dossier_uri = execute_concordance_search(
                        terms,
                        folder_kw=folder_kw,
                        allow_live_ocr=use_ocr,
                        log_cb=self.log,
                        mode=sel_mode,
                        cancel_event=self.cancel_event,
                        progress_cb=lambda cur, tot, t_name: self._update_progress(
                            cur, tot, f"Concordance ({cur}/{tot}): {t_name[:42]}"
                        ),
                    )
                    if dossier_uri:
                        prefix = "Stopped early — " if self.cancel_event.is_set() else ""
                        self.log(f"{prefix}Knowledge Graph compiled ({count} citations, {sel_mode} mode). Opening Dossier...")
                        webbrowser.open(dossier_uri)
                finally:
                    self.is_busy = False
                    self._set_busy_ui(False)

            threading.Thread(target=_kg, daemon=True).start()

        cancel_btn = self._make_button(btn_row, "✖", "Cancel", "#37474f", dlg.destroy, compact=True)
        cancel_btn.pack(side="right", padx=(8, 0))
        build_btn = self._make_button(btn_row, "🚀", "Build Knowledge Graph", "#5e35b1", _launch_build, compact=True)
        build_btn.pack(side="right")

        dlg.bind("<Return>", lambda _e: _launch_build())
        dlg.bind("<Escape>", lambda _e: dlg.destroy())
        terms_entry.focus_set()

    def run_ocr_gui(self):
        if self.is_busy:
            messagebox.showinfo("Busy", "Another operation is currently in progress. Please wait.")
            return
        if not TESSERACT_READY:
            messagebox.showinfo(
                "Tesseract OCR Not Detected",
                "Tesseract OCR engine was not found on this PC.\n\n"
                "Install Tesseract-OCR (e.g., via UB-Mannheim Windows installer or 'winget install UB-Mannheim.TesseractOCR') "
                "and restart the Studio. The Urdu language pack (urd.traineddata) will then be configured automatically!",
            )
            return

        dlg = tk.Toplevel(self.root)
        dlg.title("🔍 Permanent Urdu & English Scanned PDF OCR Indexer")
        dlg.geometry("520x350")
        dlg.configure(bg="#151a22")
        dlg.transient(self.root)
        dlg.grab_set()

        tk.Label(
            dlg,
            text="🔍 Offline Urdu / Arabic / English OCR for Scanned PDFs",
            font=(UI_FONT, 11, "bold"),
            fg="#4db6ac",
            bg="#151a22",
        ).pack(pady=(14, 4), padx=16, anchor="w")

        tk.Label(
            dlg,
            text="Auto-configures Urdu Nastaliq language data (urd.traineddata), enhances page contrast,\nand saves extracted text permanently for search, Reader extraction & Knowledge Graph.",
            font=(UI_FONT, 9),
            fg="#b0bec5",
            bg="#151a22",
            justify="left",
        ).pack(pady=(0, 10), padx=16, anchor="w")

        mode_var = tk.StringVar(value="single")
        tk.Radiobutton(
            dlg, text="📕 Choose a Specific Scanned PDF File...", variable=mode_var, value="single",
            bg="#151a22", fg="#fff", selectcolor="#0c0f14", activebackground="#151a22", font=(UI_FONT, 9, "bold")
        ).pack(anchor="w", padx=20, pady=2)
        tk.Radiobutton(
            dlg, text="📚 Batch OCR All Scanned PDFs in Library (or filtered by keyword):", variable=mode_var, value="batch",
            bg="#151a22", fg="#fff", selectcolor="#0c0f14", activebackground="#151a22", font=(UI_FONT, 9, "bold")
        ).pack(anchor="w", padx=20, pady=2)

        kw_entry = tk.Entry(dlg, bg="#0c0e12", fg="#fff", insertbackground="#fff", font=(UI_FONT, 10))
        kw_entry.pack(fill="x", padx=38, pady=(2, 8))
        kw_entry.insert(0, "")

        page_row = tk.Frame(dlg, bg="#151a22")
        page_row.pack(fill="x", padx=20, pady=4)
        tk.Label(page_row, text="Pages per book (0 = ALL pages):", bg="#151a22", fg="#ffd54f", font=(UI_FONT, 9, "bold")).pack(side="left")
        pages_entry = tk.Entry(page_row, width=8, bg="#0c0e12", fg="#fff", insertbackground="#fff", font=(UI_FONT, 10))
        pages_entry.pack(side="left", padx=8)
        pages_entry.insert(0, "0")

        def _launch_ocr():
            chosen_mode = mode_var.get()
            kw_val = kw_entry.get().strip()
            try:
                max_p = max(0, int(pages_entry.get().strip() or "0"))
            except ValueError:
                max_p = 0
            dlg.destroy()

            target_books = []
            db = load_database()
            if chosen_mode == "single":
                pdf_path = filedialog.askopenfilename(
                    title="Select Scanned PDF Book for Urdu/English OCR",
                    filetypes=[("PDF Books", "*.pdf")],
                )
                if not pdf_path:
                    return
                title_guess = db.get(pdf_path, {}).get("title", Path(pdf_path).stem)
                target_books = [(pdf_path, {"title": title_guess})]
            else:
                if not db:
                    messagebox.showwarning("No Database", "Please scan your books first!")
                    return
                target_books = [
                    (p, info) for p, info in db.items()
                    if p.lower().endswith(".pdf") and os.path.exists(p)
                    and (not kw_val or kw_val.lower() in info.get("title", "").lower() or kw_val.lower() in p.lower())
                ]

            if not target_books:
                messagebox.showinfo("No Matching PDFs", "No matching PDF files were found.")
                return

            self.is_busy = True
            self._set_busy_ui(True, indeterminate=True)

            def _ocr_worker():
                try:
                    self.log("Checking Urdu language pack (urd.traineddata)...")
                    has_urd = ensure_urdu_tessdata(allow_download=True)
                    lang_arg, _ = get_tesseract_ocr_args()
                    self.log(f"OCR Engine Ready (Languages: {lang_arg} | Local Urdu Pack: {'Yes' if has_urd else 'System'})")

                    ocr_cache = load_database(OCR_CACHE_FILE)
                    db_updated = False
                    extracted_pages = 0

                    for b_idx, (p, info) in enumerate(target_books, 1):
                        b_title = info.get("title", Path(p).stem)
                        try:
                            with MUPDF_LOCK, pymupdf.open(p) as doc:
                                total_p = len(doc)
                                limit_p = total_p if max_p == 0 else min(total_p, max_p)
                                self.log(f"[{b_idx}/{len(target_books)}] OCR: {b_title} ({limit_p}/{total_p} pages)...")
                                self._update_progress(b_idx, len(target_books), f"⚡ OCR [{b_idx}/{len(target_books)}]: {b_title}")
                                book_snips = []
                                for pi in range(limit_p):
                                    txt, mode = get_page_text_hybrid(doc, pi, p, ocr_cache, allow_live_ocr=True, page_limit=limit_p)
                                    if mode == "ocr_live":
                                        extracted_pages += 1
                                    if txt and len(book_snips) < 3:
                                        book_snips.append(f"--- Page {pi + 1} ---\n" + txt[:1100])
                                if p in db and book_snips and len(db[p].get("snippet", "")) < 40:
                                    db[p]["snippet"] = "\n\n".join(book_snips)[:3200]
                                    db_updated = True
                            save_database(ocr_cache, OCR_CACHE_FILE)
                        except Exception as book_err:
                            self.log(f"Skipped {b_title}: {book_err}")

                    if db_updated:
                        save_database(db)
                    self.log(f"Urdu/English OCR Complete! Newly extracted pages: {extracted_pages:,} (Saved permanently in ocr_text_cache.json).")
                finally:
                    self.is_busy = False
                    self._set_busy_ui(False)

            threading.Thread(target=_ocr_worker, daemon=True).start()

        btn_row = tk.Frame(dlg, bg="#151a22")
        btn_row.pack(fill="x", padx=16, pady=(12, 10))
        ModernActionButton(
            btn_row, "✖", "Cancel", "#37474f", dlg.destroy, compact=True
        ).pack(side="right", padx=4)
        ModernActionButton(
            btn_row, "🚀", "Start Permanent OCR", "#00897b", _launch_ocr, compact=True
        ).pack(side="right", padx=4)


_CRASH_LOG_FH = None


def enable_crash_diagnostics():
    global _CRASH_LOG_FH
    try:
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        _CRASH_LOG_FH = open(DATA_DIR / "crash.log", "a", encoding="utf-8")
        faulthandler.enable(file=_CRASH_LOG_FH, all_threads=True)
    except Exception:
        pass


def main():
    global MAIN_TK_ROOT
    enable_crash_diagnostics()
    try:
        import pyi_splash
        pyi_splash.update_text("Loading Research Studio...")
        pyi_splash.close()
    except Exception:
        pass

    start_background_bridge()
    if "--bridge-only" in sys.argv:
        try:
            while True:
                time.sleep(60)
        except KeyboardInterrupt:
            return

    app_root = tk.Tk()
    MAIN_TK_ROOT = app_root
    ResearchStudioGUI(app_root)
    app_root.mainloop()


if __name__ == "__main__":
    main()