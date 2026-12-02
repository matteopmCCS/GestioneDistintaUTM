"""Esportazione XLSX, CSV e PDF delle distinte per luogo."""

import csv
import os
import re
from collections import defaultdict

from openpyxl import load_workbook

from create_pdf import create_pdf
from utility import TEMPLATE_PATH, is_valid_article_number, is_valid_quantity, save_workbook_atomic


LUOGO_BASE = re.compile(r'(?:[MC][^\s<>:"/\\|?*\x00-\x1f]*|BM)')
INTESTAZIONI = {"Nome progetto", "Data odierna", "Cod. articolo"}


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
    errori = []
    for row in rows:
        if row[4] in INTESTAZIONI:
            continue

        luogo = row[3].partition(".")[0]
        campi_validi = (
            row[2] and row[4] and row[5]
            and not any(" " in row[index] for index in (0, 2, 3, 9, 10))
            and is_valid_article_number(row[0])
            and is_valid_quantity(row[9])
        )
        luogo_valido = LUOGO_BASE.fullmatch(luogo) is not None
        if luogo_valido and campi_validi:
            if row[2] == "PLC" or re.sub(r"[^0-9]", "", row[0]) in row[1]:
                righe_per_luogo[luogo].append(row)

        if (
            not luogo_valido or not campi_validi or row[14] == "X"
            or (row[2] != "PLC" and row[0] not in row[1])
        ):
            errori.append(row)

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

    error_path = composizione / f"{commessa}_Distinta_Articoli_Posizioni_errori.xlsx"
    if errori:
        salva_distinta(errori, commessa, data_creazione, error_path)
    else:
        error_path.unlink(missing_ok=True)
