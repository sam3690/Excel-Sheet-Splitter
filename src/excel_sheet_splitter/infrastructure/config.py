"""JSON-backed application configuration with safe platform defaults."""
from __future__ import annotations

import json
import os
from copy import deepcopy
from pathlib import Path
from typing import Any

DEFAULTS: dict[str, Any] = {
    "application": {"name": "Excel Sheet Splitter", "version": "0.1.0"},
    "ui": {"theme": "system", "window_width": 1100, "window_height": 720},
    "processing": {"worker_threads": 0},
    "recent_files": [],
}


def user_config_dir() -> Path:
    """Return the conventional per-user config directory on Windows/Linux."""
    if os.name == "nt":
        base = Path(os.environ.get("APPDATA", Path.home() / "AppData" / "Roaming"))
        return base / "ExcelSheetSplitter"
    return Path(os.environ.get("XDG_CONFIG_HOME", Path.home() / ".config")) / "excel-sheet-splitter"


class ConfigError(RuntimeError):
    """Raised when an existing configuration file cannot be read safely."""


class ConfigManager:
    def __init__(self, path: Path | str | None = None) -> None:
        self.path = Path(path) if path is not None else user_config_dir() / "settings.json"
        self._data: dict[str, Any] = deepcopy(DEFAULTS)

    def load(self) -> dict[str, Any]:
        if not self.path.exists():
            self.save()
            return deepcopy(self._data)
        try:
            loaded = json.loads(self.path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            raise ConfigError(f"Could not read configuration at {self.path}: {exc}") from exc
        if not isinstance(loaded, dict):
            raise ConfigError("Configuration root must be a JSON object.")
        self._data = _merge_defaults(DEFAULTS, loaded)
        return deepcopy(self._data)

    def save(self) -> None:
        try:
            self.path.parent.mkdir(parents=True, exist_ok=True)
            self.path.write_text(json.dumps(self._data, indent=2) + "\n", encoding="utf-8")
        except OSError as exc:
            raise ConfigError(f"Could not save configuration at {self.path}: {exc}") from exc

    def get(self, key: str, default: Any = None) -> Any:
        value: Any = self._data
        for part in key.split("."):
            if not isinstance(value, dict) or part not in value:
                return default
            value = value[part]
        return deepcopy(value)

    def set(self, key: str, value: Any) -> None:
        parts = key.split(".")
        target = self._data
        for part in parts[:-1]:
            child = target.get(part)
            if not isinstance(child, dict):
                child = {}
                target[part] = child
            target = child
        target[parts[-1]] = value


def _merge_defaults(defaults: dict[str, Any], supplied: dict[str, Any]) -> dict[str, Any]:
    result = deepcopy(defaults)
    for key, value in supplied.items():
        if isinstance(value, dict) and isinstance(result.get(key), dict):
            result[key] = _merge_defaults(result[key], value)
        else:
            result[key] = value
    return result
