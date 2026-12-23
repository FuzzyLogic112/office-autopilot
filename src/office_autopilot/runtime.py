from __future__ import annotations

import json
import os
import socket
import sys
import time
import urllib.request
from functools import lru_cache
from pathlib import Path

APP_DIR_NAME = "OfficeAutoPilot"
LEGACY_DIR_NAME = "office-autopilot"


def is_frozen() -> bool:
    return bool(getattr(sys, "frozen", False))


def _package_dir() -> Path:
    return Path(__file__).resolve().parent


@lru_cache(maxsize=1)
def get_resources_dir() -> Path:
    """Directory holding bundled read-only resources (static/, recipes/, fonts/, sample_data/).

    Resolution order:
    1. PyInstaller frozen bundle (``sys._MEIPASS``): ``office_autopilot/resources`` or ``resources``
    2. ``importlib.resources`` of the installed package (works for non-editable ``pip install`` wheels)
    3. Development source tree (``<package>/resources``)
    """
    if is_frozen() and hasattr(sys, "_MEIPASS"):
        meipass = Path(getattr(sys, "_MEIPASS")).resolve()
        for rel in (
            Path("office_autopilot") / "resources",
            Path("resources"),
        ):
            cand = meipass / rel
            if cand.is_dir():
                return cand
    try:
        from importlib import resources as importlib_resources

        root = importlib_resources.files("office_autopilot").joinpath("resources")
        p = Path(str(root))
        if p.is_dir():
            return p.resolve()
    except Exception:
        pass
    return (_package_dir() / "resources").resolve()


def _first_existing_dir(candidates: list[Path]) -> Path | None:
    for cand in candidates:
        try:
            if cand.is_dir():
                return cand.resolve()
        except OSError:
            continue
    return None


def get_static_dir() -> Path:
    res = get_resources_dir()
    found = _first_existing_dir([res / "static", get_bundle_dir() / "static"])
    return found or (res / "static")


def get_recipes_dir() -> Path:
    bundle = get_bundle_dir()
    res = get_resources_dir()
    found = _first_existing_dir(
        [
            bundle / "recipes",
            bundle / "resources" / "recipes",
            res / "recipes",
        ]
    )
    return found or (res / "recipes")


def get_fonts_dir() -> Path:
    res = get_resources_dir()
    found = _first_existing_dir(
        [
            bundle_assets := (get_bundle_dir() / "assets" / "fonts"),
            res / "fonts",
            get_app_dir() / "assets" / "fonts",
        ]
    )
    return found or (res / "fonts")


def get_bundled_font_path(name: str = "wqy-zenhei.ttc") -> Path | None:
    """Path to the bundled CJK font (WenQuanYi Zen Hei) if shipped with the app."""
    for folder in (get_fonts_dir(), _package_dir() / "resources" / "fonts"):
        try:
            p = folder / name
            if p.is_file():
                return p
        except OSError:
            continue
    return None


def get_sample_data_dir() -> Path:
    res = get_resources_dir()
    found = _first_existing_dir(
        [
            res / "sample_data",
            get_bundle_dir() / "sample_data",
            get_app_dir() / "sample_data",
        ]
    )
    return found or (res / "sample_data")


def get_bundle_dir() -> Path:
    """Directory holding bundled read-only assets (recipes/, static/)."""
    if is_frozen() and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS).resolve()
    here = Path(__file__).resolve()
    candidate = here.parents[2]
    if (candidate / "pyproject.toml").exists() or (candidate / "recipes").exists():
        return candidate
    return _package_dir()


def get_app_dir() -> Path:
    """Directory where the executable (or repo root in dev) lives."""
    if is_frozen():
        return Path(sys.executable).resolve().parent
    return get_bundle_dir()


def _default_user_data_dir() -> Path:
    if sys.platform == "darwin":
        return Path.home() / "Library" / "Application Support" / APP_DIR_NAME
    if sys.platform.startswith("win"):
        local_app = os.environ.get("LOCALAPPDATA")
        return (Path(local_app) / APP_DIR_NAME) if local_app else (Path.home() / ".office-autopilot")
    xdg = os.environ.get("XDG_DATA_HOME")
    return (Path(xdg) / LEGACY_DIR_NAME) if xdg else (Path.home() / ".local" / "share" / LEGACY_DIR_NAME)


def get_writable_data_dir(app_dir: Path | None = None) -> Path:
    """Return writable portable data dir next to exe, falling back to OS user data dir if read-only or inside a macOS .app."""
    target = (app_dir or get_app_dir()).resolve()
    # Inside a macOS .app bundle: never mutate bundle internals; store user runs in Application Support
    if app_dir is None and sys.platform == "darwin" and ".app/Contents/MacOS" in target.as_posix():
        fallback = _default_user_data_dir()
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback.resolve()

    probe = target / f".officeautopilot_write_probe_{os.getpid()}"
    try:
        target.mkdir(parents=True, exist_ok=True)
        probe.write_bytes(b"ok")
        probe.unlink(missing_ok=True)
        return target
    except OSError:
        fallback = _default_user_data_dir()
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback.resolve()


def get_bundled_libreoffice_candidates() -> list[Path]:
    """Portable LibreOffice paths bundled alongside or inside the app.

    Supports both the ``runtime/LibreOffice`` layout and the ``vendor/libreoffice``
    / ``vendor/LibreOffice.app`` layout produced by the release workflow.
    """
    roots: list[Path] = []
    for root in (get_app_dir(), get_bundle_dir()):
        try:
            r = root.resolve()
        except OSError:
            r = root
        if r not in roots:
            roots.append(r)

    rel_candidates: tuple[Path, ...] = (
        # PyInstaller layout: runtime/LibreOffice...
        Path("runtime") / "LibreOffice" / "program" / "soffice.com",
        Path("runtime") / "LibreOffice" / "program" / "soffice.exe",
        Path("runtime") / "LibreOffice" / "program" / "soffice",
        Path("runtime") / "LibreOffice.app" / "Contents" / "MacOS" / "soffice",
        Path("LibreOffice") / "program" / "soffice.com",
        Path("LibreOffice") / "program" / "soffice.exe",
        Path("LibreOffice") / "program" / "soffice",
        # Release workflow layout: vendor/libreoffice (Windows / macOS / Linux)
        Path("vendor") / "libreoffice" / "program" / "soffice.com",
        Path("vendor") / "libreoffice" / "program" / "soffice.exe",
        Path("vendor") / "libreoffice" / "program" / "soffice",
        Path("vendor") / "libreoffice" / "soffice.exe",
        Path("vendor") / "libreoffice" / "soffice",
        Path("vendor") / "libreoffice" / "LibreOffice.AppImage",
        Path("vendor") / "LibreOffice.AppImage",
        Path("vendor") / "LibreOffice.app" / "Contents" / "MacOS" / "soffice",
        Path("vendor") / "libreoffice" / "LibreOffice.app" / "Contents" / "MacOS" / "soffice",
        Path("vendor") / "LibreOfficePortable" / "App" / "libreoffice" / "program" / "soffice.exe",
    )

    candidates: list[Path] = []
    for root in roots:
        for rel in rel_candidates:
            candidates.append(root / rel)
    return candidates


def is_port_free(host: str, port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(0.2)
        try:
            s.bind((host, port))
            return True
        except OSError:
            return False


def find_free_port(host: str = "127.0.0.1", preferred_port: int = 8765, max_tries: int = 35) -> int:
    for p in range(preferred_port, preferred_port + max_tries):
        if is_port_free(host, p):
            return p
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind((host, 0))
        return int(s.getsockname()[1])


def probe_workbench_url(url: str, timeout: float = 0.4) -> bool:
    try:
        req = urllib.request.Request(f"{url.rstrip('/')}/api/system/capabilities", method="GET")
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            if resp.status != 200:
                return False
            data = json.loads(resp.read().decode("utf-8"))
            return data.get("ai_enabled") is False and data.get("offline_mode") is True
    except Exception:
        return False


# Backwards-friendly alias
probe_app_url = probe_workbench_url


def detect_running_workbench(host: str = "127.0.0.1", start_port: int = 8765, count: int = 12) -> str | None:
    for p in range(start_port, start_port + count):
        if is_port_free(host, p):
            continue
        url = f"http://{host}:{p}"
        if probe_workbench_url(url):
            return url
    return None


def wait_until_ready(url: str, timeout_seconds: float = 15.0) -> bool:
    deadline = time.time() + timeout_seconds
    while time.time() < deadline:
        if probe_workbench_url(url, timeout=0.5):
            return True
        time.sleep(0.15)
    return False
