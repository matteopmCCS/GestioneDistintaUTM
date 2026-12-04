"""Apertura e salvataggio dei report di confronto con lo storico."""

from pathlib import Path

from openpyxl import load_workbook

from controllo_colori import apply_colors
from utility import TEMPLATE_DIRECTORY, copy_worksheet_with_images, load_template, save_workbook_atomic


REPORT_TEMPLATE_PATH = TEMPLATE_DIRECTORY / "Commessa_Distinta_Articoli_Posizioni_Template.xlsx"


def open_change_report(path, previous_version):
    if Path(path).is_file():
        workbook = load_workbook(path)
        previous_title = workbook.worksheets[-1].title
        sheet = copy_worksheet_with_images(workbook.worksheets[0])
        sheet.title = str(int(previous_title) + 1) if previous_title.isdecimal() else previous_title
    else:
        workbook = load_template(REPORT_TEMPLATE_PATH)
        sheet = workbook.active
        sheet.title = previous_version
    return workbook, sheet


def save_change_report(workbook, sheet, path, previous_version):
    """Colora e salva il report una sola volta, dopo aver scritto le differenze."""
    try:
        if any(cell.value is not None for cell in sheet[4][:16]):
            apply_colors(sheet)
            save_workbook_atomic(workbook, path)
            return True
        names = workbook.sheetnames
        if len(names) < 2 or (names[0] == "0" and names[1] == previous_version):
            Path(path).unlink(missing_ok=True)
        return False
    finally:
        workbook.close()
