"""Apertura e salvataggio dei report di confronto con lo storico."""

from copy import copy
from pathlib import Path

from openpyxl import load_workbook

from controllo_colori import apply_colors
from template_paths import REPORT_TEMPLATE_PATH
from utility import (
    DESIGNATION_INDEX, EXPECTED_COLUMNS, TRAILING_HEADERS, copy_worksheet_with_images,
    load_template, save_workbook_atomic,
)


def write_change_row(sheet, row, values, *, fill=None, font=None):
    for column, value in enumerate(values, start=1):
        cell = sheet.cell(row=row, column=column, value=value)
        if fill is not None:
            cell.fill = fill
        if font is not None:
            cell.font = font


def _has_changes(sheet, row=4):
    return any(cell.value is not None for cell in sheet[row][:EXPECTED_COLUMNS])


def _clear_change_rows(sheet):
    first_free_row = 4
    while _has_changes(sheet, first_free_row):
        first_free_row += 1
    if first_free_row > 4:
        blank_row = sheet[first_free_row][:EXPECTED_COLUMNS]
        for row in sheet.iter_rows(min_row=4, max_row=first_free_row - 1, max_col=EXPECTED_COLUMNS):
            for cell, blank_cell in zip(row, blank_row):
                cell.value = None
                cell._style = copy(blank_cell._style)


def open_change_report(path, *, template_path=REPORT_TEMPLATE_PATH):
    if Path(path).is_file():
        workbook = load_workbook(path)
        base = workbook.worksheets[0]
    else:
        workbook = load_template(template_path)
        base = workbook["0"] if "0" in workbook.sheetnames else workbook.active
        # I fogli numerati del modello non appartengono allo storico della distinta.
        for worksheet in workbook.worksheets:
            if worksheet is not base and worksheet.title.isdecimal():
                workbook.remove(worksheet)
        workbook.move_sheet(base, offset=-workbook.index(base))
        base.title = "0"
        _clear_change_rows(base)
    sheet = copy_worksheet_with_images(base)
    _clear_change_rows(sheet)
    for column, header in enumerate(TRAILING_HEADERS, start=DESIGNATION_INDEX + 1):
        cell = sheet.cell(row=3, column=column, value=header)
        if not cell.has_style:
            cell._style = copy(sheet.cell(row=3, column=DESIGNATION_INDEX + 1)._style)
    return workbook, sheet


def _align_existing_sheets(workbook, previous_version):
    base = workbook.worksheets[0]
    numbered = [sheet for sheet in workbook.worksheets if sheet.title.isdecimal()]
    # I report precedenti potevano inserire direttamente il primo confronto nel foglio 0.
    if base.title == "0" and _has_changes(base) and len(numbered) <= previous_version:
        start = previous_version - len(numbered) + 1
        for sheet in numbered:
            sheet.title = "_Numerazione_"
        for version, sheet in enumerate(numbered, start=start):
            sheet.title = str(version)
        blank = copy_worksheet_with_images(base)
        _clear_change_rows(blank)
        blank.title = "0"
        workbook.move_sheet(blank, offset=-workbook.index(blank))
        return True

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
    last_sheet = next(sheet for sheet in reversed(worksheets) if sheet.sheet_state == "visible")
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
        repaired = _align_existing_sheets(workbook, version - 1)
        if has_changes:
            title = str(version)
            if title in workbook.sheetnames:
                existing = workbook[title]
                if _has_changes(existing):
                    raise ValueError(f"Il foglio {title} esiste già nel report {path}.")
                workbook.remove(existing)
            sheet.title = title
            apply_colors(sheet)
            _activate_last_sheet(workbook)
            save_workbook_atomic(workbook, path)
            return True
        if repaired or Path(path).is_file():
            workbook.remove(sheet)
            selection_changed = _activate_last_sheet(workbook)
            if repaired or selection_changed:
                save_workbook_atomic(workbook, path)
        return False
    finally:
        workbook.close()
