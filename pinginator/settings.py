"""Load and save user settings, and pick default folders.

Running from source:   settings.json and reports\\ live in the project folder.
Running as Pinginator.exe: settings go to %APPDATA%\\Pinginator\\settings.json (per user, and the
.exe may sit in a read-only place such as a network share), reports default to
Documents\\Pinginator Reports.
"""

from __future__ import annotations

import json
import os
import sys
from pathlib import Path

DEFAULTS: dict = {
    "delay_seconds": 5,
    "timeout_ms": 1000,
    "loop_enabled": False,
    "max_loops": 5,
    "export_format": "XLSX",
    "last_load_dir": "",
    "last_export_dir": "",
    "last_workbook": "",
    "geometry": "",
}


def is_frozen() -> bool:
    """True when running as the packaged Pinginator.exe."""
    return bool(getattr(sys, "frozen", False))


def app_dir() -> Path:
    """Folder holding the program (the .exe's folder, or the project folder when run from source)."""
    if is_frozen():
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def documents_dir() -> Path:
    """The user's Documents folder, following OneDrive / folder redirection when Windows reports it."""
    if os.name == "nt":
        try:
            import ctypes
            from ctypes import wintypes
            from uuid import UUID

            class GUID(ctypes.Structure):
                _fields_ = [("data", ctypes.c_ubyte * 16)]

            folder_id = GUID()
            folder_id.data[:] = UUID("{FDD39AD0-238F-46AF-ADB4-6C85480369C7}").bytes_le   # FOLDERID_Documents
            buf = ctypes.c_wchar_p()
            shell32, ole32 = ctypes.windll.shell32, ctypes.windll.ole32
            shell32.SHGetKnownFolderPath.argtypes = [ctypes.POINTER(GUID), wintypes.DWORD, wintypes.HANDLE,
                                                     ctypes.POINTER(ctypes.c_wchar_p)]
            if shell32.SHGetKnownFolderPath(ctypes.byref(folder_id), 0, None, ctypes.byref(buf)) == 0:
                try:
                    if buf.value:
                        return Path(buf.value)
                finally:
                    ole32.CoTaskMemFree(buf)
        except (OSError, AttributeError, ValueError):
            pass
    return Path.home() / "Documents"


def user_dir() -> Path:
    """Default folder for the Open dialogs."""
    return documents_dir() if is_frozen() else app_dir()


def reports_dir() -> Path:
    """Default folder for exported reports (created when needed)."""
    return documents_dir() / "Pinginator Reports" if is_frozen() else app_dir() / "reports"


def settings_path() -> Path:
    if is_frozen():
        base = Path(os.environ.get("APPDATA") or Path.home() / "AppData" / "Roaming")
        return base / "Pinginator" / "settings.json"
    return app_dir() / "settings.json"


def load_settings() -> dict:
    settings = dict(DEFAULTS)
    try:
        data = json.loads(settings_path().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return settings
    if isinstance(data, dict):
        for key, default in DEFAULTS.items():
            value = data.get(key)
            # bool is a subclass of int, so compare exact types for safety.
            if value is not None and type(value) is type(default):
                settings[key] = value
            elif isinstance(default, (int, float)) and not isinstance(default, bool) \
                    and isinstance(value, (int, float)) and not isinstance(value, bool):
                settings[key] = value
    return settings


def save_settings(settings: dict) -> None:
    try:
        path = settings_path()
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(settings, indent=2), encoding="utf-8")
    except OSError:
        pass  # Settings are a convenience; never crash over them.
