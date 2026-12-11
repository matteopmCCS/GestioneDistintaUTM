from itertools import chain, zip_longest
from pathlib import Path

from utility import get_last_file_version, next_history_version, read_source_workbook, save_history_version
from workbook_name import resolve_workbook


def _contents(workbook):
    _, header, rows = read_source_workbook(workbook)
    for row in chain((header,), rows):
        values = tuple((index, value) for index, value in enumerate(row) if value not in (None, ""))
        if values:
            yield values


def update_history(workbook_path=None):
    workbook = resolve_workbook(workbook_path or Path.cwd())
    directory = workbook.parent / "STORICO"
    latest = get_last_file_version(directory)
    if latest != "vuoto" and all(
        current == archived for current, archived in zip_longest(_contents(workbook), _contents(directory / latest))
    ):
        print("Distinta completa invariata.")
        return
    version = next_history_version(latest)
    saved = save_history_version(directory, workbook, workbook, version=version)
    print(f"Distinta completa archiviata: {saved}")
