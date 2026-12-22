"""Apertura e salvataggio dei report di confronto con lo storico."""

from collections import Counter, defaultdict
from copy import copy
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

from controllo_colori import apply_colors, clear_change_fills
from template_paths import REPORT_TEMPLATE_PATH
from utility import (
    DESIGNATION_INDEX, EXPECTED_COLUMNS, TRAILING_HEADERS, copy_worksheet_with_images,
    load_template, save_workbook_atomic,
)


RED_FILL = PatternFill("solid", fgColor="00FF0000", bgColor="00FF0000")
GREEN_FILL = PatternFill("solid", fgColor="008FBC8F", bgColor="008FBC8F")
YELLOW_FILL = PatternFill("solid", fgColor="00FFFF99", bgColor="00FFFF99")
ORANGE_FILL = PatternFill("solid", fgColor="00FF9900", bgColor="00FF9900")
BLACK_FONT = Font(color="00000000")


def _numeric_fill(old, new):
    try:
        before, after = (Decimal(value.replace(",", ".")) for value in (old, new))
    except InvalidOperation:
        return YELLOW_FILL
    if before.is_finite() and after.is_finite():
        if after > before:
            return GREEN_FILL
        if after < before:
            return RED_FILL
    return YELLOW_FILL


def _write_modified_fields(sheet, row_number, old, new):
    write_change_row(sheet, row_number, new)
    for column, (before, after) in enumerate(zip(old, new), start=1):
        if before == after:
            continue
        cell = sheet.cell(row_number, column)
        cell.value = f"{after} ({before})" if before else after
        if column in (10, 11):
            cell.fill = _numeric_fill(before, after)
        else:
            cell.fill = ORANGE_FILL if column == 13 else YELLOW_FILL
        cell.font = BLACK_FONT


def write_report_differences(sheet, previous_rows, current_rows):
    """Confronta le righe per posizione A:E, considerando anche la molteplicità."""
    previous = Counter(map(tuple, previous_rows))
    current = Counter(map(tuple, current_rows))
    removed, added = previous - current, current - previous
    old_by_key, new_by_key = defaultdict(list), defaultdict(list)
    for row in removed.elements():
        old_by_key[row[:5]].append(row)
    for row in added.elements():
        new_by_key[row[:5]].append(row)

    row_number = 4
    for row in added.elements():
        key = row[:5]
        old_matches = old_by_key[key]
        if len(old_matches) == len(new_by_key[key]) == 1:
            old = old_matches[0]
            _write_modified_fields(sheet, row_number, old, row)
            del removed[old]
        else:
            write_change_row(sheet, row_number, row, fill=GREEN_FILL, font=BLACK_FONT)
        row_number += 1
    for row in removed.elements():
        write_change_row(sheet, row_number, row, fill=RED_FILL, font=BLACK_FONT)
        row_number += 1


def create_change_report(path, version, previous_rows, current_rows, name, date, *, template_path):
    workbook, sheet = open_change_report(path, version, template_path=template_path)
    sheet["F1"], sheet["F2"] = name, date
    write_report_differences(sheet, previous_rows, current_rows)
    return save_change_report(workbook, sheet, path, version)


def write_change_row(sheet, row, values, *, fill=None, font=None):
    for column, value in enumerate(values, start=1):
        cell = sheet.cell(row=row, column=column, value=value)
        if cell._style is not None:
            cell._style = copy(cell._style)
        if fill is RED_FILL or (fill is not None and value not in (None, "")):
            cell.fill = fill
        if font is not None:
            cell.font = font


def _has_changes(sheet, row=4):
    return any(cell.value is not None for cell in sheet[row][:EXPECTED_COLUMNS])


def _clear_change_rows(sheet, *, reset_styles=True):
    first_free_row = 4
    while _has_changes(sheet, first_free_row):
        first_free_row += 1
    if first_free_row > 4:
        blank_row = sheet[first_free_row][:EXPECTED_COLUMNS]
        for row in sheet.iter_rows(min_row=4, max_row=first_free_row - 1, max_col=EXPECTED_COLUMNS):
            for cell, blank_cell in zip(row, blank_row):
                cell.value = None
                if reset_styles:
                    cell._style = copy(blank_cell._style)


def open_change_report(path, version, *, template_path=REPORT_TEMPLATE_PATH):
    existing_report = Path(path).is_file()
    if existing_report:
        workbook = load_workbook(path)
        base = workbook["0"] if "0" in workbook.sheetnames else workbook.worksheets[0]
    else:
        workbook = load_template(template_path)
        base = workbook["0"] if "0" in workbook.sheetnames else workbook.active
        # Il foglio 1 è il modello del confronto. Gli altri fogli numerati
        # non appartengono allo storico della distinta.
        for worksheet in workbook.worksheets:
            if worksheet is not base and worksheet.title != "1" and worksheet.title.isdecimal():
                workbook.remove(worksheet)
        workbook.move_sheet(base, offset=-workbook.index(base))
        base.title = "0"

    layout = workbook["1"] if "1" in workbook.sheetnames else base
    if version == 1 and layout is not base and (not existing_report or not _has_changes(layout)):
        sheet = layout
        _clear_change_rows(sheet, reset_styles=False)
    else:
        sheet = copy_worksheet_with_images(layout)
        _clear_change_rows(sheet, reset_styles=existing_report)
    clear_change_fills(sheet)
    for column, header in enumerate(TRAILING_HEADERS, start=DESIGNATION_INDEX + 1):
        cell = sheet.cell(row=3, column=column, value=header)
        if not cell.has_style:
            cell._style = copy(sheet.cell(row=3, column=DESIGNATION_INDEX + 1)._style)
    return workbook, sheet


def _align_existing_sheets(workbook, previous_version):
    numbered = [sheet for sheet in workbook.worksheets if sheet.title.isdecimal()]
    renamed = False
    for sheet in numbered:
        number = int(sheet.title)
        title = str(number)
        if sheet.title != title and number <= previous_version and title not in workbook.sheetnames:
            sheet.title = title
            renamed = True
    return renamed


def _activate_last_sheet(workbook):
    worksheets = workbook.worksheets
    visible = [sheet for sheet in worksheets if sheet.sheet_state == "visible"]
    last_sheet = max((sheet for sheet in visible if sheet.title.isdecimal()),
                     key=lambda sheet: int(sheet.title), default=visible[-1])
    changed = workbook.active is not last_sheet
    workbook.active = last_sheet
    for sheet in worksheets:
        selected = sheet is last_sheet
        if bool(sheet.sheet_view.tabSelected) != selected:
            sheet.sheet_view.tabSelected = selected
            changed = True
    return changed


def save_change_report(workbook, sheet, path, version):
    """Colora e salva il report una sola volta, dopo aver scritto le differenze."""
    try:
        has_changes = _has_changes(sheet)
        title = str(version)
        repaired = _align_existing_sheets(workbook, version - 1)
        if has_changes:
            if sheet.title != title and title in workbook.sheetnames:
                existing = workbook[title]
                if _has_changes(existing):
                    raise ValueError(f"Il foglio {title} esiste già nel report {path}.")
                workbook.remove(existing)
            sheet.title = title
            apply_colors(sheet)
            _activate_last_sheet(workbook)
            save_workbook_atomic(workbook, path, fit_sheets=(sheet,))
            return True
        if sheet.title != title and (repaired or Path(path).is_file()):
            workbook.remove(sheet)
            selection_changed = _activate_last_sheet(workbook)
            if repaired or selection_changed:
                save_workbook_atomic(workbook, path, fit_sheets=())
        return False
    finally:
        workbook.close()
