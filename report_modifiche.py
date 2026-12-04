"""Apertura e salvataggio dei report di confronto con lo storico."""

from copy import copy
from pathlib import Path

from openpyxl import load_workbook

from controllo_colori import apply_colors
from template_paths import REPORT_TEMPLATE_PATH
from utility import copy_worksheet_with_images, load_template, save_workbook_atomic


def open_change_report(path, *, template_path=REPORT_TEMPLATE_PATH):
    if Path(path).is_file():
        workbook = load_workbook(path)
        sheet = copy_worksheet_with_images(workbook.worksheets[0])
        # Se il primo foglio contiene un confronto, riparti dal formato
        # della prima riga libera senza riportare i dati e i colori precedenti.
        first_free_row = 4
        while any(cell.value is not None for cell in sheet[first_free_row][:16]):
            first_free_row += 1
        if first_free_row > 4:
            blank_row = sheet[first_free_row][:16]
            for row in sheet.iter_rows(min_row=4, max_row=first_free_row - 1, max_col=16):
                for cell, blank_cell in zip(row, blank_row):
                    cell.value = None
                    cell._style = copy(blank_cell._style)
    else:
        workbook = load_template(template_path)
        sheet = workbook["0"] if "0" in workbook.sheetnames else workbook.active
        workbook.move_sheet(sheet, offset=-workbook.index(sheet))
    return workbook, sheet


def _number_change_sheets(workbook, new_sheet):
    worksheets = workbook.worksheets
    change_sheets = [
        sheet for sheet in worksheets
        if sheet is worksheets[0] or sheet is new_sheet or sheet.title.isdecimal()
    ]
    renames = [
        (sheet, str(index))
        for index, sheet in enumerate(change_sheets)
        if sheet.title != str(index)
    ]
    # Libera i nomi prima di riassegnarli per evitare i suffissi automatici di openpyxl.
    for sheet, _ in renames:
        sheet.title = "_Numerazione_"
    for sheet, title in renames:
        sheet.title = title


def save_change_report(workbook, sheet, path):
    """Colora e salva il report una sola volta, dopo aver scritto le differenze."""
    try:
        if any(cell.value is not None for cell in sheet[4][:16]):
            apply_colors(sheet)
            _number_change_sheets(workbook, sheet)
            save_workbook_atomic(workbook, path)
            return True
        return False
    finally:
        workbook.close()
