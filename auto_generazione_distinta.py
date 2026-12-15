"""Generazione della distinta standard e aggiornamento delle formule Excel."""

import shutil
from pathlib import Path
from xml.etree.ElementTree import iterparse
from zipfile import ZipFile

from esportazione_distinte import (
    FILE_TUBAZIONI,
    FILE_TUBAZIONI_CSV,
    genera_file_per_luogo,
    genera_file_errori,
    genera_file_tubazioni,
    leggi_distinta_sorgente,
)
from template_paths import TEMPLATE_PATH
from utility import get_kit_index, get_structure_from_xlsx, removeKit


def needs_excel_refresh(workbook_path):
    """Individua formule o collegamenti che possono richiedere l'apertura di Excel."""
    with ZipFile(workbook_path) as workbook:
        names = [name.casefold() for name in workbook.namelist()]
        if any(name == "xl/connections.xml" or name.startswith((
            "xl/externallinks/", "xl/querytables/", "xl/pivotcache/",
        )) for name in names):
            return True
        sheets = [name for name in workbook.namelist()
                  if name.casefold().startswith("xl/worksheets/") and name.casefold().endswith(".xml")]
        tables = [name for name in workbook.namelist()
                  if name.casefold().startswith("xl/tables/") and name.casefold().endswith(".xml")]
        for name in (*sheets, *tables):
            with workbook.open(name) as part:
                for _, element in iterparse(part, events=("end",)):
                    if element.tag.rsplit("}", 1)[-1] in ("f", "calculatedColumnFormula", "totalsRowFormula"):
                        return True
                    element.clear()
        return not sheets


def preview(workbook_path):
    if not needs_excel_refresh(workbook_path):
        return

    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    excel_app = None
    excel_book = None
    try:
        excel_app = win32com.client.DispatchEx("Excel.Application")
        excel_app.Visible = False
        excel_app.ScreenUpdating = False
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


def auto_generazione_distinta(workbook_path, *, template_path=TEMPLATE_PATH):
    print("Generazione distinta in corso...")

    rows = get_structure_from_xlsx(workbook_path, source=True)
    commessa = rows[0][5].split("_")[0]
    data_creazione = rows[1][5]
    file_speciali = (
        FILE_TUBAZIONI, Path(FILE_TUBAZIONI).with_suffix(".pdf").name, FILE_TUBAZIONI_CSV,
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

    removeKit(workbook_path, template_path=template_path)
    header, source_rows = leggi_distinta_sorgente(workbook_path)
    kit_index = get_kit_index(header)
    machine_rows = [row for row in source_rows if row != header and row[kit_index] in (None, "")]
    genera_file_errori(
        header, source_rows, commessa, data_creazione, Path("COMPOSIZIONE_DISTINTE"),
        template_path=template_path,
    )
    genera_file_tubazioni(
        header, machine_rows, commessa, data_creazione, Path("COMPOSIZIONE_DISTINTE"),
        template_path=template_path,
    )
    genera_file_per_luogo(
        header,
        machine_rows,
        commessa,
        data_creazione,
        Path("."),
        ("um", "qtà"),
        template_path=template_path,
    )
    print("\nGenerazione distinta completata!")
