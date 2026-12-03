"""Completa l'evidenziazione delle modifiche confrontate con lo storico."""

from collections import defaultdict, deque
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import PatternFill

from utility import save_workbook_atomic


RED = {"00FF0000", "FFFF0000"}
GREEN = {"008FBC8F", "FF8FBC8F"}
MATCH_FILL = PatternFill(start_color="00FFFF99", end_color="00FFA500", fill_type="solid")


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

    cells = sheet._cells
    colored = sorted(
        ((cell.row, cell.column), cell, fills[cell._style.fillId])
        for cell in cells.values()
        if cell._style is not None and cell._style.fillId in fills
    )

    last_color_by_row = {}
    red_by_value, green_by_value = defaultdict(deque), defaultdict(deque)
    for (row, _), cell, color in colored:
        last_color_by_row[row] = color
        candidates = red_by_value if color == "red" else green_by_value
        value = None if cell.value == "" else cell.value
        candidates[value].append(cell)

    green_codes, red_codes = set(), []
    column_count = sheet.max_column
    for row, color in last_color_by_row.items():
        nonempty = sum(
            cell is not None and cell.value not in (None, "")
            for cell in (cells.get((row, col)) for col in range(1, column_count + 1))
        )
        if column_count - nonempty >= 12:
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
        green.fill = MATCH_FILL
        changed = True
        reds = red_by_value[code]
        while reds and reds[0].row <= green.row:
            reds.popleft()
        if reds:
            reds.popleft().fill = MATCH_FILL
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
