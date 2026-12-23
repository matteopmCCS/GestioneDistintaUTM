"""Completa l'evidenziazione delle modifiche confrontate con lo storico."""

from collections import defaultdict, deque
from copy import copy
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import PatternFill

from utility import DESIGNATION_INDEX, EXPECTED_COLUMNS, save_workbook_atomic


RED = {"00FF0000", "FFFF0000"}
GREEN = {"008FBC8F", "FF8FBC8F"}
MATCH_FILL = PatternFill(start_color="00FFFF99", end_color="00FFA500", fill_type="solid")
CHANGE_COLORS = RED | GREEN | {"00FFFF99", "FFFFFF99", "00FF9900", "FFFF9900"}
NO_FILL = PatternFill()


def clear_change_fills(sheet):
    """Rimuove dall'area dati i riempimenti del confronto precedente."""
    fill_ids = set()
    for index, fill in enumerate(sheet.parent._fills):
        color = getattr(fill, "fgColor", None)
        if color is not None and color.type == "rgb" and color.rgb in CHANGE_COLORS:
            fill_ids.add(index)
    if not fill_ids:
        return
    for (row, column), cell in sheet._cells.items():
        if row >= 4 and column <= EXPECTED_COLUMNS and cell._style is not None and cell._style.fillId in fill_ids:
            cell._style = copy(cell._style)
            cell.fill = NO_FILL


def apply_colors(sheet):
    """Evidenzia i codici nelle coppie di righe verdi e rosse."""
    fills = {}
    for index, fill in enumerate(sheet.parent._fills):
        color = getattr(fill, "fgColor", None)
        if color is not None and color.type == "rgb":
            if color.rgb in RED:
                fills[index] = "red"
            elif color.rgb in GREEN:
                fills[index] = "green"

    columns = range(1, sheet.max_column + 1)
    if sheet.max_column >= EXPECTED_COLUMNS and str(sheet.cell(3, EXPECTED_COLUMNS).value).casefold() == "kit":
        columns = (*range(1, DESIGNATION_INDEX + 1), EXPECTED_COLUMNS)

    cells = sheet._cells
    colored = sorted(
        ((cell.row, cell.column), cell, fills[cell._style.fillId])
        for cell in cells.values()
        if cell.row >= 4 and cell.column in columns and cell.value not in (None, "")
        and cell._style is not None and cell._style.fillId in fills
    )

    last_color_by_row = {}
    red_by_value, green_by_value = defaultdict(deque), defaultdict(deque)
    for (row, column), cell, color in colored:
        last_color_by_row[row] = color
        if column != 5:
            continue
        candidates = red_by_value if color == "red" else green_by_value
        candidates[cell.value].append(cell)

    green_codes, red_codes = set(), []
    for row, color in last_color_by_row.items():
        nonempty = sum(
            cell is not None and cell.value not in (None, "")
            for cell in (cells.get((row, col)) for col in columns)
        )
        if len(columns) - nonempty >= 12:
            continue
        article = cells.get((row, 5))
        code = article.value if article is not None and article.value != "" else None
        if color == "red":
            red_codes.append(code)
        else:
            green_codes.add(code)

    changed = False
    for code in red_codes:
        if code not in green_codes or not green_by_value[code]:
            continue
        green = green_by_value[code].popleft()
        green._style = copy(green._style)
        green.fill = MATCH_FILL
        changed = True
        reds = red_by_value[code]
        while reds and reds[0].row <= green.row:
            reds.popleft()
        if reds:
            red = reds.popleft()
            red._style = copy(red._style)
            red.fill = MATCH_FILL
    return changed


def aggiorna_colori_file(path):
    if not Path(path).is_file():
        return
    workbook = load_workbook(path)
    try:
        if apply_colors(workbook.worksheets[-1]):
            save_workbook_atomic(workbook, path)
    finally:
        workbook.close()


def controllo_colori():
    aggiorna_colori_file("MODIFICHE_DISTINTA.xlsx")
