"""Esportazione XLSX, CSV e PDF delle distinte per luogo."""

import csv
import os
import re
from collections import defaultdict

from openpyxl import load_workbook

from create_pdf import create_pdf
from utility import TEMPLATE_PATH, save_workbook_atomic


LUOGO_BASE = re.compile(r'M[^\s<>:"/\\|?*\x00-\x1f]*')


def salva_distinta(rows, commessa, data_creazione, destination):
    workbook = load_workbook(TEMPLATE_PATH)
    try:
        sheet = workbook.active
        sheet.cell(row=1, column=6).value = commessa
        sheet.cell(row=2, column=6).value = data_creazione
        for row_number, row in enumerate(rows, start=4):
            for column, value in enumerate(row, start=1):
                sheet.cell(row=row_number, column=column).value = value
        save_workbook_atomic(workbook, destination)
    finally:
        workbook.close()


def genera_file_per_luogo(rows, commessa, data_creazione, directory, intestazioni_csv):
    righe_per_luogo = defaultdict(list)
    for row in rows:
        luogo = row[3].partition(".")[0]
        if LUOGO_BASE.fullmatch(luogo):
            righe_per_luogo[luogo].append(row)

    composizione = directory / "COMPOSIZIONE_DISTINTE"
    for luogo, luogo_rows in righe_per_luogo.items():
        print(f"  {commessa}, {luogo}: {len(luogo_rows)} righe", flush=True)
        xlsx = composizione / f"{commessa}_Distinta_Articoli_Posizioni_{luogo}.xlsx"
        salva_distinta(luogo_rows, commessa, data_creazione, xlsx)
        create_pdf(str(xlsx))

        destination = directory / "NAVISION" / f"{commessa}_{luogo}.csv"
        temporary = destination.with_suffix(".csv.tmp")
        try:
            with temporary.open("w", newline="") as stream:
                writer = csv.writer(stream, delimiter=";")
                writer.writerow([
                    "Pag", "Codice Articolo", "", "", "Descrizione",
                    *intestazioni_csv, "", "N Ordine",
                ])
                writer.writerows(
                    (row[0], row[4], "", "", row[5], "", row[13], "", row[7])
                    for row in luogo_rows
                )
            os.replace(temporary, destination)
        finally:
            temporary.unlink(missing_ok=True)
