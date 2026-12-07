"""Load and save user settings in settings.json next to the application."""

from __future__ import annotations

import json
import sys
from pathlib import Path

DEFAULTS: dict = {
    "delay_seconds": 10,
    "timeout_ms": 1000,
    "loop_enabled": False,
    "max_loops": 5,
    "export_format": "XLSX",
    "last_load_dir": "",
    "last_export_dir": "",
    "last_workbook": "",
    "geometry": "",
}


def app_dir() -> Path:
    """Folder that holds settings.json and reports\\ (works for a future .exe build too)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def settings_path() -> Path:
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
        settings_path().write_text(json.dumps(settings, indent=2), encoding="utf-8")
    except OSError:
        pass  # Settings are a convenience; never crash over them.
