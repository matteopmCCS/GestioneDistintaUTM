"""Selezione del file Excel della macchina da elaborare."""

import os
from pathlib import Path

WORKBOOK_STEM = "Distinta articoli"


def composition_stem(prefix):
    return f"{prefix}_{WORKBOOK_STEM}"


def _is_excel(path):
    return path.suffix.casefold() == ".xlsx" and not path.name.startswith("~$")


def _expected_name(folder):
    return f"{WORKBOOK_STEM} {folder.name}.xlsx"


def _matches_machine(path):
    return bool(path.parent.name) and path.name.casefold() == _expected_name(path.parent).casefold()


def resolve_workbook(selection):
    """Verifica il file indicato o trova l'unica distinta valida in una cartella."""
    path = Path(os.path.abspath(Path(selection).expanduser()))
    if path.is_dir():
        candidates = [child for child in path.iterdir() if _is_excel(child) and child.is_file()]
        matches = [child for child in candidates if _matches_machine(child)]
        if len(matches) == 1:
            return matches[0]
        if matches:
            raise ValueError(f'Più file Excel corrispondono alla cartella "{path.name}". Scegline uno con Sfoglia.')
        if candidates:
            raise ValueError(f'Nessun file Excel corrisponde alla cartella "{path.name}". '
                             f'Il nome richiesto è "{_expected_name(path)}".')
        raise FileNotFoundError(f'Nessun file .xlsx trovato nella cartella "{path}".')

    if not path.is_file():
        raise FileNotFoundError(f'File Excel non trovato: {path}')
    if not _is_excel(path):
        raise ValueError(f'Seleziona un file Excel .xlsx: {path.name}')
    if not _matches_machine(path):
        raise ValueError(f'Il file "{path.name}" non corrisponde alla cartella "{path.parent.name}". '
                         f'Il nome richiesto è "{_expected_name(path.parent)}".')
    return path
