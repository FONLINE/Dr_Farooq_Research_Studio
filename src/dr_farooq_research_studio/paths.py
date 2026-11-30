"""Cross-platform path resolution, OS user-data directories, and native desktop helpers."""

from __future__ import annotations

import ctypes
import os
from pathlib import Path
import shutil
import string
import subprocess
import sys
import urllib.parse

try:
    from platformdirs import user_data_dir as _platformdirs_user_data_dir
except ImportError:
    _platformdirs_user_data_dir = None

from . import __app_name__


def get_bundle_root() -> Path:
    """Return the root directory where bundled assets/docs live."""
    if hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS)
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    # Source checkout: src/dr_farooq_research_studio/paths.py -> repo root
    return Path(__file__).resolve().parents[2]


def get_resource_path(*parts: str) -> Path:
    """Locate a bundled read-only asset or doc file across source, Nuitka, and PyInstaller."""
    candidates = []
    if hasattr(sys, "_MEIPASS"):
        candidates.append(Path(sys._MEIPASS).joinpath(*parts))
    if getattr(sys, "frozen", False):
        exe_dir = Path(sys.executable).resolve().parent
        candidates.append(exe_dir.joinpath(*parts))
        # macOS .app bundle Resources directory
        candidates.append(exe_dir.parent.joinpath("Resources", *parts))
    # Nuitka onefile / standalone extracts alongside __file__
    pkg_dir = Path(__file__).resolve().parent
    candidates.append(pkg_dir.joinpath(*parts))
    candidates.append(pkg_dir.parents[1].joinpath(*parts))
    if len(pkg_dir.parents) >= 2:
        candidates.append(pkg_dir.parents[1].parent.joinpath(*parts))

    for candidate in candidates:
        if candidate.exists():
            return candidate
    return candidates[0] if candidates else Path(*parts)


def get_data_dir() -> Path:
    """Return a writable OS-standard user-data directory for database, cache, and generated HTML.

    Can be overridden via the DRFAROOQ_DATA_DIR environment variable (useful for tests
    or portable deployments).
    """
    override = os.environ.get("DRFAROOQ_DATA_DIR", "").strip()
    if override:
        data_dir = Path(override).expanduser().resolve()
    elif _platformdirs_user_data_dir is not None:
        data_dir = Path(_platformdirs_user_data_dir(__app_name__, appauthor=False))
    else:
        if sys.platform == "win32":
            base = Path(os.environ.get("LOCALAPPDATA") or (Path.home() / "AppData" / "Local"))
            data_dir = base / __app_name__
        elif sys.platform == "darwin":
            data_dir = Path.home() / "Library" / "Application Support" / __app_name__
        else:
            base = Path(os.environ.get("XDG_DATA_HOME") or (Path.home() / ".local" / "share"))
            data_dir = base / __app_name__

    data_dir.mkdir(parents=True, exist_ok=True)
    return data_dir


def path_to_file_uri(path_value: str | Path) -> str:
    """Convert any local file path (Windows, macOS, Linux, Unicode) into a valid file:// URI."""
    raw = str(path_value)
    try:
        p = Path(raw)
        if p.is_absolute():
            return p.as_uri()
        return p.resolve().as_uri()
    except Exception:
        normalized = raw.replace("\\", "/")
        if not normalized.startswith("/"):
            normalized = "/" + normalized
        return "file://" + urllib.parse.quote(normalized, safe="/:")


def get_all_drives() -> list[str]:
    """Return a list of scannable root drives / mounted user volumes for the current OS."""
    if sys.platform == "win32":
        drives = []
        for letter in string.ascii_uppercase:
            root = Path(f"{letter}:\\")
            if root.exists():
                drives.append(str(root))
        return drives

    roots: list[Path] = []
    home = Path.home()
    if home.exists():
        roots.append(home)

    if sys.platform == "darwin":
        volumes = Path("/Volumes")
        if volumes.is_dir():
            for vol in sorted(volumes.iterdir()):
                try:
                    # Skip the symlink pointing to '/'
                    if vol.is_symlink() and vol.resolve() == Path("/"):
                        continue
                    if vol.is_dir():
                        roots.append(vol)
                except OSError:
                    continue
    else:
        # Linux / BSD removable & mounted drives
        user = os.environ.get("USER") or home.name
        mount_parents = [
            Path("/media") / user,
            Path("/run/media") / user,
            Path("/media"),
            Path("/mnt"),
        ]
        seen = {r.resolve() for r in roots if r.exists()}
        for parent in mount_parents:
            if not parent.is_dir():
                continue
            try:
                for entry in sorted(parent.iterdir()):
                    if entry.is_dir() and entry.name != user:
                        resolved = entry.resolve()
                        if resolved not in seen:
                            seen.add(resolved)
                            roots.append(entry)
            except OSError:
                continue

    return [str(r) for r in roots]


def get_drive_label(path: str | Path) -> str:
    """Return a human-friendly drive or volume label for the given path."""
    raw = str(path)
    if sys.platform == "win32":
        drive = os.path.splitdrive(raw)[0]
        if not drive:
            return "Local"
        root = drive + "\\"
        try:
            vol_name_buf = ctypes.create_unicode_buffer(1024)
            ctypes.windll.kernel32.GetVolumeInformationW(
                ctypes.c_wchar_p(root),
                vol_name_buf,
                ctypes.sizeof(vol_name_buf),
                None,
                None,
                None,
                None,
                0,
            )
            label = vol_name_buf.value.strip()
            return f"{drive} ({label})" if label else drive
        except Exception:
            return drive

    p = Path(raw)
    parts = p.parts
    if sys.platform == "darwin":
        if len(parts) >= 3 and parts[1] == "Volumes":
            return f"Volume ({parts[2]})"
        try:
            if p.resolve().is_relative_to(Path.home().resolve()):
                return "Home"
        except Exception:
            pass
        return "Macintosh HD"

    # Linux / POSIX
    if len(parts) >= 4 and parts[1] == "run" and parts[2] == "media":
        return f"Drive ({parts[4] if len(parts) >= 5 else parts[3]})"
    if len(parts) >= 3 and parts[1] in {"media", "mnt"}:
        return f"Drive ({parts[-1] if len(parts) == 3 else parts[2]})"
    try:
        if p.resolve().is_relative_to(Path.home().resolve()):
            return "Home"
    except Exception:
        pass
    return "Local"


def is_path_online(raw_path: str | Path, online_roots: list[str] | set[str]) -> bool:
    """Check whether the volume/drive holding raw_path is currently connected/online."""
    raw = str(raw_path)
    if sys.platform == "win32":
        online_drives = {os.path.splitdrive(d)[0].upper() for d in online_roots}
        drv = os.path.splitdrive(raw)[0].upper()
        return bool(drv) and drv in online_drives

    p = Path(raw)
    parts = p.parts
    # On macOS/Linux, external volumes live under /Volumes/<name>, /media/..., /mnt/...
    if sys.platform == "darwin" and len(parts) >= 3 and parts[1] == "Volumes":
        return Path("/Volumes", parts[2]).exists()
    if len(parts) >= 5 and parts[1] == "run" and parts[2] == "media":
        return Path("/run/media", parts[3], parts[4]).exists()
    if len(parts) >= 4 and parts[1] == "media":
        return Path("/media", parts[2], parts[3]).exists()
    if len(parts) >= 3 and parts[1] == "mnt":
        return Path("/mnt", parts[2]).exists()
    return p.exists() or p.parent.exists()


def reveal_in_file_manager(filepath: str | Path) -> None:
    """Open the OS file manager and highlight/reveal the target file."""
    target = Path(filepath).resolve()
    if sys.platform == "win32":
        subprocess.Popen(["explorer", "/select,", str(target)])
    elif sys.platform == "darwin":
        subprocess.Popen(["open", "-R", str(target)])
    else:
        folder = target if target.is_dir() else target.parent
        subprocess.Popen(["xdg-open", str(folder)])


def open_with_default_app(filepath: str | Path) -> None:
    """Open a file or folder with the operating system's default application."""
    target = Path(filepath).resolve()
    if sys.platform == "win32":
        os.startfile(str(target))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(target)])
    else:
        subprocess.Popen(["xdg-open", str(target)])


def find_tesseract_binary() -> str | None:
    """Locate the Tesseract OCR executable across Windows, macOS, and Linux."""
    found = shutil.which("tesseract")
    if found:
        return found

    candidates: list[Path] = []
    if sys.platform == "win32":
        candidates.extend(
            [
                Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe"),
                Path(r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"),
                Path(os.environ.get("LOCALAPPDATA", "")) / "Programs" / "Tesseract-OCR" / "tesseract.exe",
            ]
        )
    elif sys.platform == "darwin":
        candidates.extend(
            [
                Path("/opt/homebrew/bin/tesseract"),
                Path("/usr/local/bin/tesseract"),
                Path("/opt/local/bin/tesseract"),
            ]
        )
    else:
        candidates.extend(
            [
                Path("/usr/bin/tesseract"),
                Path("/usr/local/bin/tesseract"),
                Path("/snap/bin/tesseract"),
            ]
        )

    for candidate in candidates:
        if candidate.is_file():
            return str(candidate)
    return None


def get_ui_fonts() -> tuple[str, str]:
    """Return (sans_family, mono_family) appropriate for the current OS."""
    if sys.platform == "win32":
        return ("Segoe UI", "Consolas")
    if sys.platform == "darwin":
        return ("Helvetica Neue", "Menlo")
    return ("DejaVu Sans", "DejaVu Sans Mono")
