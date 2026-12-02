"""Generazione della distinta standard e aggiornamento delle formule Excel."""

import shutil
from pathlib import Path

from esportazione_distinte import genera_file_per_luogo
from utility import get_structure_from_xlsx, removeKit


def preview():
    import pythoncom
    import win32com.client

    fname = 'CCS_Distinta articoli Posizioni.xlsx'
    pythoncom.CoInitialize()
    excel_app = None
    excel_book = None
    try:
        excel_app = win32com.client.DispatchEx("Excel.Application")
        excel_app.Visible = False
        excel_book = excel_app.Workbooks.Open(str(Path(fname).resolve()))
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


def auto_generazione_distinta():
    print("Generazione distinta in corso...")

    filename = "CCS_Distinta articoli Posizioni.xlsx"
    rows = get_structure_from_xlsx(filename)
    commessa = rows[0][5].split("_")[0]
    data_creazione = rows[1][5]

    for directory in (Path("COMPOSIZIONE_DISTINTE"), Path("NAVISION")):
        directory.mkdir(exist_ok=True)
        for file in directory.iterdir():
            if commessa not in file.name and file.is_file():
                archive = directory / "OLD"
                archive.mkdir(exist_ok=True)
                shutil.move(file, archive / file.name)
    Path("STORICO_DISTINTE").mkdir(exist_ok=True)

    removeKit(filename)
    genera_file_per_luogo(
        (row for row in rows if not row[15]),
        commessa,
        data_creazione,
        Path("."),
        ("um", "qtà"),
    )
    print("\nGenerazione distinta completata!")
