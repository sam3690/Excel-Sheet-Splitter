import json

import pytest

from excel_sheet_splitter.infrastructure.config import ConfigError, ConfigManager


def test_missing_config_creates_defaults(tmp_path):
    path = tmp_path / "settings.json"
    manager = ConfigManager(path)
    data = manager.load()
    assert data["ui"]["window_width"] == 1100
    assert json.loads(path.read_text(encoding="utf-8"))["application"]["name"] == "Excel Sheet Splitter"


def test_load_merges_missing_defaults(tmp_path):
    path = tmp_path / "settings.json"
    path.write_text('{"ui": {"theme": "dark"}}', encoding="utf-8")
    manager = ConfigManager(path)
    data = manager.load()
    assert data["ui"]["theme"] == "dark"
    assert data["ui"]["window_height"] == 720
    assert data["application"]["version"] == "0.1.0"


def test_get_set_and_save(tmp_path):
    manager = ConfigManager(tmp_path / "settings.json")
    manager.load()
    manager.set("ui.theme", "dark")
    manager.save()
    assert ConfigManager(manager.path).load()["ui"]["theme"] == "dark"
    assert manager.get("missing.value", "fallback") == "fallback"


def test_invalid_json_raises_config_error(tmp_path):
    path = tmp_path / "settings.json"
    path.write_text("{invalid", encoding="utf-8")
    with pytest.raises(ConfigError):
        ConfigManager(path).load()
