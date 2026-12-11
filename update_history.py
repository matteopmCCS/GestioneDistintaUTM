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


def _column_groups(rows, columns):
    groups = defaultdict(Counter)
    for row, count in rows.items():
        fields = dict(row)
        key = tuple(fields.get(index) for index in columns)
        groups[key][row] = count
    return groups


def _field_label(index, headers):
    column = get_column_letter(index + 1)
    return f"{column} ({headers[index]})" if index in headers else column


def _value(value):
    return "(vuoto)" if value is None else repr(value)


def _scope(kit):
    return "Macchina" if kit is None else f"Kit {_value(kit)}"


def _kit_column(headers):
    return next((index for index, value in headers.items() if str(value).strip().casefold() == "kit"), None)


def _row_differences(removed, added, old_kit_column, kit_column):
    # Un SEF può comparire in più posizioni. Prima abbina per posizione e kit,
    # poi per SEF se rimane un solo candidato per parte.
    old_sefs = _column_groups(removed, (1,))
    new_sefs = _column_groups(added, (1,))
    for key in dict.fromkeys((*old_sefs, *new_sefs)):
        old_rows, new_rows = old_sefs[key], new_sefs[key]
        if key != (None,):
            old_positions = _column_groups(old_rows, (*range(5), old_kit_column))
            new_positions = _column_groups(new_rows, (*range(5), kit_column))
            for position, old_matches in old_positions.items():
                new_matches = new_positions.get(position)
                if new_matches is None:
                    continue
                if sum(old_matches.values()) == sum(new_matches.values()) == 1:
                    old, new = next(iter(old_matches)), next(iter(new_matches))
                    del old_rows[old], new_rows[new]
                    yield old, new, 1
            if sum(old_rows.values()) == sum(new_rows.values()) == 1:
                yield next(iter(old_rows)), next(iter(new_rows)), 1
                continue
        for row, count in old_rows.items():
            yield row, None, count
        for row, count in new_rows.items():
            yield None, row, count


def _change_details(previous, current):
    previous_header, previous_rows = previous
    current_header, current_rows = current
    headers = dict(current_header)
    old_headers = dict(previous_header)
    for index in sorted(old_headers.keys() | headers.keys()):
        old, new = old_headers.get(index), headers.get(index)
        if old != new:
            yield f"Intestazione {get_column_letter(index + 1)}: {_value(old)} → {_value(new)}"

    old_kit_column, kit_column = _kit_column(old_headers), _kit_column(headers)
    removed, added = Counter(previous_rows), Counter(current_rows)
    for old_row, new_row, count in _row_differences(removed - added, added - removed, old_kit_column, kit_column):
        old, new = dict(old_row or ()), dict(new_row or ())
        old_scope, new_scope = _scope(old.get(old_kit_column)), _scope(new.get(kit_column))
        if old_row is not None and new_row is not None:
            scope = old_scope if old_scope == new_scope else f"{old_scope} → {new_scope}"
            reference = f"{scope} | SEF {_value(new.get(1))}"
            for index in sorted(old.keys() | new.keys()):
                if old.get(index) != new.get(index):
                    label = _field_label(index, headers if index in headers else old_headers)
                    yield f"{reference} | {label}: {_value(old.get(index))} → {_value(new.get(index))}"
            continue
        row, labels, scope, action = (
            (old, old_headers, old_scope, "Riga rimossa") if old_row is not None
            else (new, headers, new_scope, "Riga aggiunta")
        )
        identity = ", ".join(f"{labels.get(index) or _field_label(index, labels)} {_value(row[index])}"
                             for index in range(1, 5) if index in row)
        suffix = f" ({count})" if count > 1 else ""
        yield f"{scope} | {action}{suffix}" + (f" | {identity}" if identity else "")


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
