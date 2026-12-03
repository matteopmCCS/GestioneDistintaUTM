"""Esportazione XLSX, CSV e PDF delle distinte per luogo."""

import csv
import os
import re
from collections import Counter, defaultdict
from decimal import Decimal, InvalidOperation

from openpyxl import load_workbook

from create_pdf import create_pdf
from utility import TEMPLATE_PATH, save_workbook_atomic
from workbook_name import composition_stem


LUOGO_BASE = re.compile(r'M[^\s<>:"/\\|?*\x00-\x1f]*')
FILE_TUBAZIONI = "tubazioni e raccorderia.xlsx"


def salva_distinta(rows, commessa, data_creazione, destination, *, intestazione=None):
    workbook = load_workbook(TEMPLATE_PATH)
    try:
        sheet = workbook.active
        sheet.cell(row=1, column=6).value = commessa
        sheet.cell(row=2, column=6).value = data_creazione
        if intestazione is not None:
            for column, value in enumerate(intestazione, start=1):
                sheet.cell(row=3, column=column).value = value
            for column in range(len(intestazione) + 1, sheet.max_column + 1):
                sheet.cell(row=3, column=column).value = None
        for row_number, row in enumerate(rows, start=4):
            for column, value in enumerate(row, start=1):
                sheet.cell(row=row_number, column=column).value = value
        save_workbook_atomic(workbook, destination)
    finally:
        workbook.close()


def is_tubazione(nome_sef):
    nome = str(nome_sef).upper()
    return "RN" in nome or "XM" in nome


def has_value(value):
    return value is not None and (not isinstance(value, str) or bool(value.strip()))


def is_unit_quantity(value):
    try:
        return Decimal(str(value).strip().replace(",", ".")) == 1
    except InvalidOperation:
        return False


def leggi_distinta_sorgente(source):
    workbook = load_workbook(source, read_only=True, data_only=True)
    try:
        sheet = workbook.worksheets[0]
        source_rows = sheet.iter_rows(
            min_row=3, max_col=max(sheet.max_column or 0, 17), values_only=True
        )
        header = next(source_rows, ())
        rows = [row for row in source_rows if any(has_value(value) for value in row)]
        return header, rows
    finally:
        workbook.close()


def genera_file_speciali(header, rows, commessa, data_creazione, directory):
    q_counts = Counter(row[16] for row in rows if row != header and has_value(row[16]))
    dominant_value, dominant_count = max(q_counts.items(), key=lambda item: item[1], default=(None, 0))
    different_count = sum(q_counts.values()) - dominant_count
    segnala_q = different_count in (1, 2) and dominant_count > different_count

    tubazioni = [row for row in rows if row != header and is_tubazione(row[1])]
    errori = [
        row for row in rows
        if row == header
        or not has_value(row[4]) or not has_value(row[5])
        or not has_value(row[0]) or not has_value(row[1])
        or not str(row[1]).strip().startswith(str(row[0]).strip())
        or not is_unit_quantity(row[9])
        or str(row[14]).strip().upper() == "X"
        or (segnala_q and has_value(row[16]) and row[16] != dominant_value)
    ]
    file_errori = f"{composition_stem(commessa)}_errori.xlsx"
    for filename, records in ((FILE_TUBAZIONI, tubazioni), (file_errori, errori)):
        destination = directory / filename
        if records:
            salva_distinta(records, commessa, data_creazione, destination, intestazione=header)
            if filename == FILE_TUBAZIONI:
                create_pdf(destination)
            print(f"  {filename}: {len(records)} righe", flush=True)
        else:
            destination.unlink(missing_ok=True)
            if filename == FILE_TUBAZIONI:
                destination.with_suffix(".pdf").unlink(missing_ok=True)


def genera_file_per_luogo(header, rows, commessa, data_creazione, directory, intestazioni_csv):
    righe_per_luogo = defaultdict(list)
    for row in rows:
        luogo = str(row[3] or "").partition(".")[0]
        if LUOGO_BASE.fullmatch(luogo):
            luogo_rows = righe_per_luogo[luogo]
            if not is_tubazione(row[1]):
                luogo_rows.append(row)

    composizione = directory / "COMPOSIZIONE_DISTINTE"
    for luogo, luogo_rows in righe_per_luogo.items():
        xlsx = composizione / f"{composition_stem(commessa)}_{luogo}.xlsx"
        destination = directory / "NAVISION" / f"{commessa}_{luogo}.csv"
        if not luogo_rows:
            for output in (xlsx, xlsx.with_suffix(".pdf"), destination):
                output.unlink(missing_ok=True)
            continue

        print(f"  {commessa}, {luogo}: {len(luogo_rows)} righe", flush=True)
        salva_distinta(luogo_rows, commessa, data_creazione, xlsx, intestazione=header)
        create_pdf(xlsx)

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
