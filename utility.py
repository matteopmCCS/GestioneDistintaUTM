"""Funzioni condivise per la lettura e la gestione delle distinte."""

from pathlib import Path
import re
import shutil
import os
import tempfile
from copy import deepcopy
from contextlib import contextmanager
from functools import lru_cache
from io import BytesIO
from itertools import chain, islice
from math import ceil
from time import sleep

from openpyxl import load_workbook
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, TwoCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils import get_column_letter
from openpyxl.utils.units import pixels_to_EMU
from PIL import ImageFont

from log_distinta import history_log
from template_paths import TEMPLATE_PATH
from workbook_name import WORKBOOK_STEM, composition_stem

DESIGNATION_INDEX = 15
TRAILING_HEADERS = ("Designazione 2", "Designazione 3", "Kit")
EXPECTED_COLUMNS = DESIGNATION_INDEX + len(TRAILING_HEADERS)
KIT_INDEX = EXPECTED_COLUMNS - 1
VERSIONED_XLSX = re.compile(r"^(?P<base>.+)_(?P<version>\d+)\.xlsx$", re.IGNORECASE)
_DIGITS = re.compile(r"\D+")
EXCEL_DIGIT_WIDTH = 7  # Pixel per cifre del font standard Calibri 11 (96 dpi).
_WINDOWS_FILE_LOCK_ERRORS = {32, 33}
_REPLACE_RETRY_DELAYS = (0.25, 0.5, 1, 2, 3, 3)
MACHINE_HISTORY = "STORICO_DISTINTE_MACCHINA"
KIT_HISTORY = "STORICO_DISTINTE_KIT"


def get_structure_from_xlsx(fname, *, source=False):
    """Restituisce le colonne da A a R come stringhe.

    Mantiene il formato storico (lista di liste) usato dai moduli esistenti.
    Il workbook viene letto in modalità streaming e sempre chiuso.
    """
    path = Path(fname).resolve()
    if not path.is_file():
        raise FileNotFoundError(f"File distinta non trovato: {path}")

    if source:
        stat = path.stat()
        cached_rows = _read_main_structure_cached(str(path), stat.st_mtime_ns, stat.st_size)
        return [list(row) for row in cached_rows]
    return [list(row) for row in _read_structure(str(path))]


@lru_cache(maxsize=1)
def _read_main_structure_cached(path, modified_ns, file_size):
    metadata, header, records = _read_source_cached(path, modified_ns, file_size)
    kit_index = get_kit_index(header)
    if not str(metadata[0][5] or "").strip():
        raise ValueError("Nome commessa mancante nella cella F1.")
    return _project_rows(chain(metadata, (header,), (row for row in records if row != header)), kit_index)


def read_source_workbook(fname):
    path = Path(fname).resolve()
    stat = path.stat()
    return _read_source_cached(str(path), stat.st_mtime_ns, stat.st_size)


@lru_cache(maxsize=1)
def _read_source_cached(path, modified_ns, file_size):
    workbook = load_workbook(path, data_only=True, read_only=True)
    try:
        sheet = workbook.worksheets[0]
        values = sheet.iter_rows(max_col=max(sheet.max_column or 0, EXPECTED_COLUMNS), values_only=True)
        metadata = tuple(islice(values, 2))
        header = next(values, ())
        return metadata, header, tuple(values)
    finally:
        workbook.close()


def clear_workbook_caches():
    _read_main_structure_cached.cache_clear()
    _read_source_cached.cache_clear()


@lru_cache(maxsize=2)
def _template_bytes(path, modified_ns, file_size):
    return path.read_bytes()


def load_template(path):
    path = Path(path)
    stat = path.stat()
    return load_workbook(BytesIO(_template_bytes(path, stat.st_mtime_ns, stat.st_size)))


def get_kit_index(header):
    matches = [index for index in range(DESIGNATION_INDEX, len(header))
               if str(header[index]).strip().casefold() == "kit"]
    if len(matches) != 1:
        raise ValueError("Intestazione Kit mancante o duplicata nella riga 3 della distinta.")
    return matches[0]


def _project_rows(rows, kit_index):
    result = []
    # Non comprimere le tre righe iniziali se la data è assente.
    for number, values in enumerate(rows, start=1):
        designations = (*values[DESIGNATION_INDEX:kit_index], None, None)[:2]
        fields = (*values[:DESIGNATION_INDEX], *designations, values[kit_index])
        row = tuple("" if value is None else str(value) for value in fields)
        if number <= 3 or any(row):
            result.append(row)
    return tuple(result)


def _read_structure(path):
    workbook = load_workbook(filename=path, data_only=True, read_only=True)
    try:
        sheet = workbook.worksheets[0]
        header = next(sheet.iter_rows(min_row=3, max_row=3, values_only=True), ())
        kit_index = get_kit_index(header)
        values_by_row = sheet.iter_rows(max_col=kit_index + 1, values_only=True)
        return _project_rows(values_by_row, kit_index)
    finally:
        workbook.close()


def index_rows_by_identity(rows, include_kit=False):
    """Indicizza righe per i campi d'identità usati dai confronti storico.

    Mantiene l'ordine originale dei duplicati, così i chiamanti possono
    esaminare gli stessi candidati nello stesso ordine del doppio ciclo.
    """
    indexed = {}
    for row in rows:
        has_kit = row[KIT_INDEX] != ""
        if has_kit != include_kit:
            continue
        key = tuple(row[:5]) + ((row[KIT_INDEX],) if include_kit else ())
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


@lru_cache(maxsize=16384)
def _measured_column_width(text, size, bold, italic):
    font = _column_measurement_font(size, bold, italic)
    lines = text.expandtabs().splitlines() or [""]
    return ceil((max(map(font.getlength, lines)) + 10) / EXCEL_DIGIT_WIDTH)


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
    font_metrics = {}
    # Le aree formattate e vuote del modello non richiedono nuove celle.
    for coordinates, cell in sheet._cells.items():
        if cell.value is None or coordinates in merged_cells:
            continue
        if cell.data_type == "f":
            dimension = sheet.column_dimensions.get(cell.column_letter)
            width = dimension.width if dimension is not None else 13
        else:
            font_id = cell._style.fontId if cell._style is not None else 0
            metrics = font_metrics.get(font_id)
            if metrics is None:
                font = cell.font
                metrics = round((font.sz or 11) * 96 / 72), bool(font.bold), bool(font.italic)
                font_metrics[font_id] = metrics
            width = _measured_column_width(str(cell.value), *metrics)
        widths[cell.column] = max(width, widths.get(cell.column, 4))

    grouped = {index for dimension in sheet.column_dimensions.values()
               if dimension.min and dimension.max and dimension.min < dimension.max
               for index in range(dimension.min, dimension.max + 1)}
    for index, width in widths.items():
        if index not in grouped:
            sheet.column_dimensions[get_column_letter(index)].width = min(width, 255)


@contextmanager
def temporary_output(path):
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(prefix=f"{path.stem}.", suffix=".tmp", dir=path.parent, delete=False) as handle:
        temporary = Path(handle.name)
    try:
        yield temporary
    finally:
        try:
            temporary.unlink(missing_ok=True)
        except OSError as error:
            print(f"Impossibile rimuovere il file temporaneo {temporary}: {error}", flush=True)


def publish_output(temporary, path, *, replace=True):
    if replace:
        move = os.replace
    else:
        # Con versioni di storico già presenti, la pubblicazione deve fallire.
        move = os.rename if os.name == "nt" else os.link
    for attempt, delay in enumerate((*_REPLACE_RETRY_DELAYS, None), start=1):
        try:
            move(temporary, path)
            return
        except OSError as error:
            if getattr(error, "winerror", None) not in _WINDOWS_FILE_LOCK_ERRORS:
                raise
            if delay is None:
                print(f"Salvataggio interrotto: {path} è ancora bloccato dopo i tentativi automatici.", flush=True)
                raise
            print(f"Salvataggio in attesa per {path} (WinError {error.winerror}). "
                  f"Nuovo tentativo tra {delay:g} s ({attempt}/{len(_REPLACE_RETRY_DELAYS)}).", flush=True)
            sleep(delay)


def save_workbook_atomic(workbook, destination, *, fit_sheets=None):
    """Salva prima un XLSX temporaneo e pubblica il file solo se completo."""
    path = Path(destination)
    with temporary_output(path) as temporary:
        for sheet in workbook.worksheets if fit_sheets is None else fit_sheets:
            _fit_column_widths(sheet)
        workbook.save(temporary)
        publish_output(temporary, path)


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
        if item.name.startswith("~$") or not item.is_file():
            continue
        match = VERSIONED_XLSX.match(item.name)
        if match:
            candidates.append((int(match.group("version")), item.name.casefold(), item.name))

    return max(candidates)[2] if candidates else "vuoto"


def next_history_version(latest):
    """Ricava la versione successiva dal nome del file di storico."""
    match = VERSIONED_XLSX.fullmatch(latest)
    return int(match.group("version")) + 1 if match else 0


def history_directory(parent, name):
    """Adotta il nuovo nome conservando le versioni già presenti."""
    directory = parent / name
    legacy = parent / "STORICO_DISTINTE"
    if legacy.is_dir() and not directory.exists():
        legacy.rename(directory)
    return directory


def save_history_version(directory, workbook_path, content_path, *, version=None, details=()):
    """Archivia la distinta a partire dalla versione 0 e incrementa l'ultima versione."""
    directory = Path(directory)
    previous = get_last_file_version(directory)
    previous_version = next_history_version(previous) - 1
    if version is None:
        version = previous_version + 1
    workbook_path = Path(workbook_path).absolute()
    destination = directory / f"{workbook_path.stem}_{version}{workbook_path.suffix}"
    with history_log(workbook_path, previous_version, version, details if previous_version >= 0 else ()):
        with temporary_output(destination) as temporary:
            shutil.copyfile(content_path, temporary)
            publish_output(temporary, destination, replace=False)
    return destination


def removeKit(filename, *, template_path=TEMPLATE_PATH):
    """Crea nella cartella di output la distinta contenente solo righe non kit."""
    rows = get_structure_from_xlsx(filename, source=True)
    if len(rows) < 2:
        raise ValueError(f"La distinta {filename} non contiene intestazione e data attese")

    name_commessa_entire = rows[0][5]
    name_commessa = name_commessa_entire.split("_")[0]
    output_dir = Path("COMPOSIZIONE_DISTINTE")
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / f"{composition_stem(name_commessa)}.xlsx"
    if not template_path.is_file():
        raise FileNotFoundError(f"Modello Excel aziendale non raggiungibile: {template_path}")

    workbook = load_template(template_path)
    try:
        sheet = workbook.active
        sheet.cell(row=1, column=6, value=name_commessa)
        sheet.cell(row=2, column=6, value=rows[1][5])
        for column, header in enumerate(TRAILING_HEADERS, start=DESIGNATION_INDEX + 1):
            sheet.cell(row=3, column=column, value=header)

        target_row = 4
        for index, row in enumerate(rows):
            if index > 2 and row[KIT_INDEX] == "":
                for column, value in enumerate(row, start=1):
                    sheet.cell(row=target_row, column=column, value=value)
                target_row += 1

        save_workbook_atomic(workbook, output_path)
    finally:
        workbook.close()

