from collections import Counter, defaultdict
from pathlib import Path

from openpyxl.utils import get_column_letter

from utility import get_last_file_version, next_history_version, read_source_workbook, save_history_version
from workbook_name import resolve_workbook


def _record(row):
    return tuple((index, value) for index, value in enumerate(row) if value not in (None, ""))


def _contents(workbook):
    _, header, rows = read_source_workbook(workbook)
    return _record(header), tuple(fields for row in rows if (fields := _record(row)))


def _group_by_sef(rows):
    groups = defaultdict(Counter)
    for row in rows:
        groups[dict(row).get(1)][row] += 1
    return groups


def _field_label(index, headers):
    column = get_column_letter(index + 1)
    return f"{column} ({headers[index]})" if index in headers else column


def _change_details(previous, current):
    previous_header, previous_rows = previous
    current_header, current_rows = current
    headers = dict(current_header)
    old_headers = dict(previous_header)
    for index in sorted(old_headers.keys() | headers.keys()):
        old, new = old_headers.get(index), headers.get(index)
        if old != new:
            yield f"Intestazione {get_column_letter(index + 1)}: {old!r} -> {new!r}"

    old_groups, new_groups = _group_by_sef(previous_rows), _group_by_sef(current_rows)
    row_changes = False
    for sef in dict.fromkeys((*old_groups, *new_groups)):
        old_rows, new_rows = old_groups[sef], new_groups[sef]
        removed = old_rows - new_rows
        added = new_rows - old_rows
        if not (removed or added):
            continue
        row_changes = True
        if sef is not None and sum(removed.values()) == sum(added.values()) == 1:
            old, new = dict(next(iter(removed))), dict(next(iter(added)))
            for index in sorted(old.keys() | new.keys()):
                if old.get(index) != new.get(index):
                    yield f"SEF {sef!r}, {_field_label(index, headers)}: {old.get(index)!r} -> {new.get(index)!r}"
            continue
        for action, rows, labels in (("Riga rimossa", removed, old_headers), ("Riga aggiunta", added, headers)):
            for row, count in rows.items():
                fields = ", ".join(f"{_field_label(index, labels)}={value!r}" for index, value in row)
                yield f"{action} ({count}): {fields}"

    if not row_changes and previous_rows != current_rows:
        yield "Ordine delle righe modificato."


def update_history(workbook_path=None):
    workbook = resolve_workbook(workbook_path or Path.cwd())
    directory = workbook.parent / "STORICO"
    latest = get_last_file_version(directory)
    details = ()
    if latest != "vuoto":
        current = _contents(workbook)
        previous = _contents(directory / latest)
        if previous == current:
            print("Distinta completa invariata.")
            return
        details = tuple(_change_details(previous, current))
    version = next_history_version(latest)
    saved = save_history_version(directory, workbook, workbook, version=version, details=details)
    print(f"Distinta completa archiviata: {saved}")
