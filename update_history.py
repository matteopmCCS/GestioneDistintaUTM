import re
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl.utils import get_column_letter

from log_distinta import log_history_message
from utility import get_last_file_version, next_history_version, read_source_workbook, save_history_version
from workbook_name import resolve_workbook


_PAGED_SEF = re.compile(r"[0-9]+([A-Za-z].*)")


def _record(row):
    return tuple((index, value) for index, value in enumerate(row) if value not in (None, ""))


def _contents(workbook):
    _, header, rows = read_source_workbook(workbook)
    records, positions = [], []
    for number, row in enumerate(rows, start=4):
        if fields := _record(row):
            records.append(fields)
            positions.append(number)
    return _record(header), records, positions


def _column_groups(rows, columns, *, use_sef_suffix):
    groups = defaultdict(Counter)
    for row, count in rows.items():
        fields = dict(row)
        if use_sef_suffix:
            match = _PAGED_SEF.fullmatch(str(fields.get(1, "")).strip())
            fields[1] = match[1] if match else None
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


def _match_unique_rows(removed, added, old_columns, new_columns, *, use_sef_suffix=False):
    if not removed or not added:
        return
    old_groups = _column_groups(removed, old_columns, use_sef_suffix=use_sef_suffix)
    new_groups = _column_groups(added, new_columns, use_sef_suffix=use_sef_suffix)
    for key, old_rows in old_groups.items():
        new_rows = new_groups.get(key)
        if key[0] is not None and new_rows and sum(old_rows.values()) == sum(new_rows.values()) == 1:
            old, new = next(iter(old_rows)), next(iter(new_rows))
            del removed[old], added[new]
            yield old, new, 1


def _row_differences(removed, added, old_kit_column, kit_column):
    # La posizione e il kit distinguono le occorrenze dello stesso SEF.
    position = (1, 0, 2, 3, 4)
    yield from _match_unique_rows(removed, added, (*position, old_kit_column), (*position, kit_column))
    yield from _match_unique_rows(removed, added, (1, old_kit_column), (1, kit_column))
    yield from _match_unique_rows(removed, added, (1,), (1,))
    # Dopo un cambio di pagina, RN7 e RN8 restano distinguibili anche quando
    # articolo e posizione coincidono. Cerca prima nello stesso kit, poi tra kit e macchina.
    article = (4, 2, 3)
    component = (1, *article)
    yield from _match_unique_rows(
        removed, added, (*component, old_kit_column), (*component, kit_column), use_sef_suffix=True
    )
    yield from _match_unique_rows(removed, added, component, component, use_sef_suffix=True)
    yield from _match_unique_rows(removed, added, (*article, old_kit_column), (*article, kit_column))
    for row, count in removed.items():
        yield row, None, count
    for row, count in added.items():
        yield None, row, count


def _change_details(previous, current):
    previous_header, previous_rows, previous_positions = previous
    current_header, current_rows, current_positions = current
    # Escludere prima le occorrenze identiche rimaste sulla stessa riga.
    # In caso di duplicati le posizioni residue individuano la riga cambiata.
    old_at = dict(zip(previous_positions, previous_rows))
    new_at = dict(zip(current_positions, current_rows))
    old_numbers = {row: pos for pos, row in old_at.items() if new_at.get(pos) != row}
    new_numbers = {row: pos for pos, row in new_at.items() if old_at.get(pos) != row}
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
            if old.get(1) == new.get(1):
                reference = f"{scope} | SEF {_value(new.get(1))}"
            else:
                reference = f"{scope} | Articolo {_value(new.get(4))}"
            old_number, new_number = old_numbers[old_row], new_numbers[new_row]
            positions = str(old_number) if old_number == new_number else f"{old_number} → {new_number}"
            reference = f"{reference} | Riga Excel {positions}"
            for index in sorted(old.keys() | new.keys()):
                if old.get(index) != new.get(index):
                    label = _field_label(index, headers if index in headers else old_headers)
                    yield f"{reference} | {label}: {_value(old.get(index))} → {_value(new.get(index))}"
            continue
        row, labels, scope, action = (
            (old, old_headers, old_scope, "RIGA RIMOSSA") if old_row is not None
            else (new, headers, new_scope, "RIGA AGGIUNTA")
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
        # I numeri di riga servono come riferimenti e non cambiano il contenuto.
        if previous[:2] == current[:2]:
            log_history_message(workbook, "Nessuna modifica rilevata")
            print("Distinta completa invariata.")
            return
        details = tuple(_change_details(previous, current))
    version = next_history_version(latest)
    saved = save_history_version(directory, workbook, workbook, version=version, details=details)
    if latest == "vuoto":
        log_history_message(workbook, "Prima esecuzione: creazione cartelle")
    elif not details:
        log_history_message(workbook, "Nessuna modifica rilevata")
    print(f"Distinta completa archiviata: {saved}")
