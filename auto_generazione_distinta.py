"""Generazione della distinta standard e aggiornamento delle formule Excel."""

import shutil
from pathlib import Path

from esportazione_distinte import (
    FILE_ERRORI,
    FILE_TUBAZIONI,
    genera_file_per_luogo,
    genera_file_speciali,
    leggi_distinta_sorgente,
)
from utility import get_kit_index, get_structure_from_xlsx, removeKit


def preview(workbook_path):
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    excel_app = None
    excel_book = None
    try:
        excel_app = win32com.client.DispatchEx("Excel.Application")
        excel_app.Visible = False
        excel_book = excel_app.Workbooks.Open(str(Path(workbook_path).resolve()))
        excel_book.Save()
    finally:
        try:
            if excel_book is not None:
                excel_book.Close(SaveChanges=False)
        finally:
            try:
                if excel_app is not None:
                    excel_app.Quit()
            finally:
                pythoncom.CoUninitialize()


def auto_generazione_distinta(workbook_path):
    print("Generazione distinta in corso...")

    rows = get_structure_from_xlsx(workbook_path, source=True)
    commessa = rows[0][5].split("_")[0]
    data_creazione = rows[1][5]
    file_speciali = (
        FILE_ERRORI, FILE_TUBAZIONI, Path(FILE_TUBAZIONI).with_suffix(".pdf").name,
    )

    for directory in (Path("COMPOSIZIONE_DISTINTE"), Path("NAVISION")):
        directory.mkdir(exist_ok=True)
        for file in directory.iterdir():
            if (
                commessa not in file.name and file.is_file()
                and file.name not in file_speciali
            ):
                archive = directory / "OLD"
                archive.mkdir(exist_ok=True)
                shutil.move(file, archive / file.name)
    Path("STORICO_DISTINTE").mkdir(exist_ok=True)

    removeKit(workbook_path)
    header, source_rows = leggi_distinta_sorgente(workbook_path)
    kit_index = get_kit_index(header)
    genera_file_speciali(
        header, source_rows, commessa, data_creazione, Path("COMPOSIZIONE_DISTINTE")
    )
    genera_file_per_luogo(
        header,
        (row for row in source_rows if row != header and row[kit_index] in (None, "")),
        commessa,
        data_creazione,
        Path("."),
        ("um", "qtà"),
    )
    print("\nGenerazione distinta completata!")
