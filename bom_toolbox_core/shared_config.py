import json
import os
import sys
from pathlib import Path
from threading import RLock


CONFIG_FILENAME = "bom_toolbox_config.json"


def get_app_dir():
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def get_config_path():
    return str(get_app_dir() / CONFIG_FILENAME)


def _read_json(path):
    try:
        with open(path, "r", encoding="utf-8") as handle:
            data = json.load(handle)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _merge(defaults, saved):
    merged = dict(defaults)
    for key, value in (saved or {}).items():
        if isinstance(value, dict) and isinstance(merged.get(key), dict):
            nested = dict(merged[key])
            nested.update(value)
            merged[key] = nested
        else:
            merged[key] = value
    return merged


def _legacy_paths(filenames):
    roots = [get_app_dir(), Path.cwd(), Path(__file__).resolve().parent]
    seen = set()
    for root in roots:
        for filename in filenames:
            path = str((root / filename).resolve())
            if path not in seen:
                seen.add(path)
                yield path


def load_section(section, defaults=None, legacy_filenames=(), legacy_validator=None):
    defaults = defaults or {}
    config_path = get_config_path()
    unified = _read_json(config_path)

    saved = unified.get(section)
    if isinstance(saved, dict):
        return _merge(defaults, saved)

    for legacy_path in _legacy_paths(legacy_filenames):
        legacy = _read_json(legacy_path)
        if legacy and (legacy_validator is None or legacy_validator(legacy)):
            value = _merge(defaults, legacy)
            save_section(section, value)
            return value

    save_section(section, defaults)
    return dict(defaults)


_save_lock = RLock()


def save_section(section, value):
    # Desktop pages and workers can save different sections during the same import.
    with _save_lock:
        return _save_section(section, value)


def _save_section(section, value):
    config_path = get_config_path()
    os.makedirs(os.path.dirname(config_path), exist_ok=True)
    unified = _read_json(config_path)
    unified[section] = value
    tmp_path = config_path + ".tmp"
    with open(tmp_path, "w", encoding="utf-8") as handle:
        json.dump(unified, handle, ensure_ascii=False, indent=2)
    os.replace(tmp_path, config_path)
    return True
