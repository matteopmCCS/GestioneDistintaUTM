"""Funzioni condivise per la lettura e la gestione delle distinte."""

from pathlib import Path
import re
import shutil
import os
import tempfile
from copy import deepcopy
from functools import lru_cache
from math import ceil

from openpyxl import load_workbook
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, TwoCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils import get_column_letter
from openpyxl.utils.units import pixels_to_EMU
from PIL import ImageFont


WORKBOOK_STEM = "Distinta articoli"
WORKBOOK_NAME = f"{WORKBOOK_STEM}.xlsx"
EXPECTED_COLUMNS = 16
VERSIONED_XLSX = re.compile(r"^(?P<base>.+)_(?P<version>\d+)\.xlsx$", re.IGNORECASE)
_DIGITS = re.compile(r"\D+")
EXCEL_DIGIT_WIDTH = 7  # Pixel per cifre del font standard Calibri 11 (96 dpi).
TEMPLATE_PATH = Path(
    r"Y:\Commesse\Z_TEMPLATE_AUTOGENERAZIONE_DISTINTA\Modello_Distinta_Posizioni_UTM.xlsx"
)


def get_structure_from_xlsx(fname):
    """Restituisce le colonne da A a O e la colonna Kit come stringhe.

    Mantiene il formato storico (lista di liste) usato dai moduli esistenti.
    Il workbook viene letto in modalità streaming e sempre chiuso.
    """
    path = Path(fname).resolve()
    if not path.is_file():
        raise FileNotFoundError(f"File distinta non trovato: {path}")

    stat = path.stat()
    if path.name.casefold() == WORKBOOK_NAME.casefold():
        cached_rows = _read_main_structure_cached(str(path), stat.st_mtime_ns, stat.st_size)
        return [list(row) for row in cached_rows]
    return [list(row) for row in _read_structure(str(path))]


@lru_cache(maxsize=1)
def _read_main_structure_cached(path, modified_ns, file_size):
    return _read_structure(path)


def get_kit_index(header):
    return next(
        (index for index in range(EXPECTED_COLUMNS - 1, len(header))
         if str(header[index]).strip().casefold() == "kit"),
        EXPECTED_COLUMNS - 1,
    )


def _read_structure(path):
    workbook = load_workbook(filename=path, data_only=True, read_only=True)
    try:
        sheet = workbook.worksheets[0]
        header = next(sheet.iter_rows(min_row=3, max_row=3, values_only=True), ())
        kit_column = get_kit_index(header) + 1
        source_workbook = Path(path).name.casefold() == WORKBOOK_NAME.casefold()
        width = max(kit_column, len(header)) if source_workbook else kit_column
        structure = []
        values_by_row = sheet.iter_rows(min_col=1, max_col=width, values_only=True)
        for row_number, values in enumerate(values_by_row, start=1):
            if source_workbook and row_number > 3 and values == header:
                continue
            fields = (*values[:EXPECTED_COLUMNS - 1], values[kit_column - 1])
            row = ["" if value is None else str(value) for value in fields]
            if any(value != "" for value in row):
                structure.append(tuple(row))
        return tuple(structure)
    finally:
        workbook.close()


def index_rows_by_identity(rows, include_kit=False):
    """Indicizza righe per i campi d'identità usati dai confronti storico.

    Mantiene l'ordine originale dei duplicati, così i chiamanti possono
    esaminare gli stessi candidati nello stesso ordine del doppio ciclo.
    """
    indexed = {}
    for row in rows:
        has_kit = row[15] != ""
        if has_kit != include_kit:
            continue
        key = tuple(row[:5]) + ((row[15],) if include_kit else ())
        indexed.setdefault(key, []).append(row)
    return indexed


def is_valid_article_number(value, limit=None):
    """Verifica che il valore contenga cifre, con un limite massimo facoltativo."""
    digits = _DIGITS.sub("", str(value or ""))
    return bool(digits) and (limit is None or int(digits) < limit)


@lru_cache(maxsize=32)
def _column_measurement_font(size, bold, italic):
    calibri_suffix = {(False, False): "", (True, False): "b",
                      (False, True): "i", (True, True): "z"}
    style = ("Bold" if bold else "") + ("Italic" if italic else "") or "Regular"
    for filename in (f"calibri{calibri_suffix[bold, italic]}.ttf", f"LiberationSans-{style}.ttf"):
        try:
            return ImageFont.truetype(filename, size)
        except OSError:
            continue
    return ImageFont.load_default(size=size)


def _widths_under_images(sheet):
    """Riserva lo spazio delle immagini e conserva la loro dimensione fissa."""
    default_width = sheet.sheet_format.defaultColWidth or 8.43

    def column_width(index):
        dimension = sheet.column_dimensions.get(get_column_letter(index))
        return dimension.width if dimension is not None else default_width

    reserved = {}
    for image in sheet._images:
        anchor = image.anchor
        if isinstance(anchor, TwoCellAnchor) and anchor.editAs == "oneCell" and anchor.pic is not None:
            transform = anchor.pic.spPr.xfrm
            if transform is not None and transform.ext is not None:
                size = XDRPositiveSize2D(cx=transform.ext.cx, cy=transform.ext.cy)
                anchor = OneCellAnchor(_from=anchor._from, ext=size, pic=anchor.pic,
                                       clientData=anchor.clientData)
                image.anchor = anchor
        if isinstance(anchor, OneCellAnchor):
            remaining = anchor._from.colOff + anchor.ext.cx
            column = anchor._from.col + 1
            while remaining > 0 and column <= 16384:
                width = column_width(column)
                reserved[column] = width
                remaining -= pixels_to_EMU(max(1, round(width * EXCEL_DIGIT_WIDTH)))
                column += 1
        elif isinstance(anchor, TwoCellAnchor):
            for column in range(anchor._from.col + 1, anchor.to.col + 2):
                reserved[column] = column_width(column)
    return reserved


def _fit_column_widths(sheet):
    widths = _widths_under_images(sheet)
    merged_cells = {(area.min_row, area.min_col) for area in sheet.merged_cells.ranges
                    if area.min_col != area.max_col}
    for row in sheet.iter_rows():
        for cell in row:
            if cell.value is None or (cell.row, cell.column) in merged_cells:
                continue
            if cell.data_type == "f":
                dimension = sheet.column_dimensions.get(cell.column_letter)
                width = dimension.width if dimension is not None else 13
            else:
                font = _column_measurement_font(round((cell.font.sz or 11) * 96 / 72),
                                                bool(cell.font.bold), bool(cell.font.italic))
                lines = str(cell.value).expandtabs().splitlines() or [""]
                pixels = max(map(font.getlength, lines))
                width = ceil((pixels + 10) / EXCEL_DIGIT_WIDTH)
            widths[cell.column] = max(width, widths.get(cell.column, 4))

    grouped = {index for dimension in sheet.column_dimensions.values()
               if dimension.min and dimension.max and dimension.min < dimension.max
               for index in range(dimension.min, dimension.max + 1)}
    for index, width in widths.items():
        if index not in grouped:
            sheet.column_dimensions[get_column_letter(index)].width = min(width, 255)


def save_workbook_atomic(workbook, destination):
    """Salva prima un XLSX temporaneo e pubblica il file solo se completo."""
    path = Path(destination)
    path.parent.mkdir(parents=True, exist_ok=True)
    handle = tempfile.NamedTemporaryFile(
        prefix=f"{path.stem}.", suffix=path.suffix, dir=path.parent, delete=False
    )
    temporary = Path(handle.name)
    handle.close()
    try:
        for sheet in workbook.worksheets:
            _fit_column_widths(sheet)
        workbook.save(temporary)
        os.replace(temporary, path)
    finally:
        if temporary.exists():
            temporary.unlink()


def copy_worksheet_with_images(sheet):
    """Duplica anche le immagini incorporate quando si crea un foglio di storico."""
    duplicate = sheet.parent.copy_worksheet(sheet)
    for image in sheet._images:
        duplicate.add_image(deepcopy(image))
    return duplicate


def get_last_file_version_old(path):
    """Compatibilità con la vecchia funzione; ora restituisce il nome singolo."""
    latest = get_last_file_version(path)
    return [] if latest == "vuoto" else [latest]


def get_last_file_version(path):
    """Trova il file Excel con suffisso numerico di versione più alto.

    Considera solo file che terminano con ``_<numero>.xlsx``. Restituisce il
    nome del file (non il percorso), per compatibilità con i chiamanti storici,
    oppure ``"vuoto"`` quando non esiste una versione valida.
    """
    folder = Path(path)
    if not folder.is_dir():
        return "vuoto"

    candidates = []
    for item in folder.iterdir():
        if not item.is_file():
            continue
        match = VERSIONED_XLSX.match(item.name)
        if match:
            candidates.append((int(match.group("version")), item.name.casefold(), item.name))

    return max(candidates)[2] if candidates else "vuoto"


def removeKit(filename):
    """Crea nella cartella di output la distinta contenente solo righe non kit."""
    rows = get_structure_from_xlsx(filename)
    if len(rows) < 2:
        raise ValueError(f"La distinta {filename} non contiene intestazione e data attese")

    name_commessa_entire = rows[0][5]
    name_commessa = name_commessa_entire.split("_")[0]
    output_dir = Path("COMPOSIZIONE_DISTINTE")
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / f"{name_commessa}_Distinta_Articoli_Posizioni.xlsx"
    if not TEMPLATE_PATH.is_file():
        raise FileNotFoundError(f"Modello Excel aziendale non raggiungibile: {TEMPLATE_PATH}")

    shutil.copyfile(TEMPLATE_PATH, output_path)
    workbook = load_workbook(filename=output_path)
    try:
        sheet = workbook.active
        sheet.cell(row=1, column=6, value=name_commessa)
        sheet.cell(row=2, column=6, value=rows[1][5])

        target_row = 4
        for index, row in enumerate(rows):
            if index > 2 and row[15] == "":
                for column, value in enumerate(row, start=1):
                    sheet.cell(row=target_row, column=column, value=value)
                target_row += 1

        save_workbook_atomic(workbook, output_path)
    finally:
        workbook.close()

