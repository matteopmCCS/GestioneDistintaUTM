"""Percorsi scelti dall'utente nell'interfaccia."""

import json
import os
from pathlib import Path
from tempfile import NamedTemporaryFile


def _settings_path():
    base = os.environ.get("LOCALAPPDATA") or Path.home() / ".config"
    return Path(base) / "GeneratoreDistinta_UTM" / "percorsi.json"


def load_paths():
    try:
        paths = json.loads(_settings_path().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
    if not isinstance(paths, dict):
        return {}
    return {
        key: paths[key]
        for key in ("distinta", "modelli")
        if isinstance(paths.get(key), str) and paths[key]
    }


def save_path(key, value):
    paths = load_paths()
    if paths.get(key) == value:
        return
    paths[key] = value
    destination = _settings_path()
    destination.parent.mkdir(parents=True, exist_ok=True)
    stream = NamedTemporaryFile(dir=destination.parent, mode="w", encoding="utf-8", delete=False)
    temporary = Path(stream.name)
    try:
        with stream:
            json.dump(paths, stream, ensure_ascii=False, indent=2)
        temporary.replace(destination)
    finally:
        temporary.unlink(missing_ok=True)
