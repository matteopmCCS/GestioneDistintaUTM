"""Esportazione XLSX, CSV e PDF delle distinte per luogo."""

import csv
import re
from collections import Counter, defaultdict
from decimal import Decimal, InvalidOperation

from create_pdf import create_pdf
from template_paths import TEMPLATE_PATH
from utility import load_template, publish_output, read_source_workbook, save_workbook_atomic, temporary_output
from workbook_name import composition_stem


LUOGO_BASE = re.compile(r'M[^\s<>:"/\\|?*\x00-\x1f]*')
FILE_TUBAZIONI = "tubazioni e raccorderia.xlsx"
FILE_TUBAZIONI_CSV = "tubazioni e raccorderia.csv"


def salva_distinta(rows, commessa, data_creazione, destination, *, intestazione=None, template_path=TEMPLATE_PATH,
                   with_pdf=False):
    workbook = load_template(template_path)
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
        if with_pdf:
            create_pdf(destination, sheet=sheet)
    finally:
        workbook.close()


def is_tubazione(nome_sef):
    nome = str(nome_sef).upper()
    return "RN" in nome or "XM" in nome


def has_value(value):
    return value is not None and (not isinstance(value, str) or bool(value.strip()))


def is_unit_quantity(value):
    text = str(value).strip().replace(",", ".")
    if "_" in text:  # Decimal accetta separatori Python anche in "1__".
        return False
    try:
        return Decimal(text) == 1
    except InvalidOperation:
        return False


def leggi_distinta_sorgente(source):
    _, header, rows = read_source_workbook(source)
    return header, [row for row in rows if any(has_value(value) for value in row)]


def genera_file_tubazioni(header, rows, commessa, data_creazione, directory, *, template_path=TEMPLATE_PATH):
    tubazioni = [row for row in rows if row != header and is_tubazione(row[1])]
    destination = directory / FILE_TUBAZIONI
    if tubazioni:
        salva_distinta(tubazioni, commessa, data_creazione, destination, intestazione=header,
                       template_path=template_path, with_pdf=True)
        print(f"  {FILE_TUBAZIONI}: {len(tubazioni)} righe", flush=True)
    else:
        destination.unlink(missing_ok=True)
        destination.with_suffix(".pdf").unlink(missing_ok=True)


def genera_file_errori(header, rows, commessa, data_creazione, directory, *, template_path=TEMPLATE_PATH):
    q_counts = Counter(row[16] for row in rows if row != header and has_value(row[16]))
    dominant_value, dominant_count = max(q_counts.items(), key=lambda item: item[1], default=(None, 0))
    different_count = sum(q_counts.values()) - dominant_count
    segnala_q = dominant_count > different_count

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
    destination = directory / f"{composition_stem(commessa)}_errori.xlsx"
    if errori:
        salva_distinta(errori, commessa, data_creazione, destination, intestazione=header, template_path=template_path)
        print(f"  {destination.name}: {len(errori)} righe", flush=True)
    else:
        destination.unlink(missing_ok=True)


def salva_csv_navision(destination, rows, intestazioni_csv):
    if not rows:
        destination.unlink(missing_ok=True)
        return
    with temporary_output(destination) as temporary:
        with temporary.open("w", newline="") as stream:
            writer = csv.writer(stream, delimiter=";")
            writer.writerow([
                "Pag", "Codice Articolo", "", "", "Descrizione",
                *intestazioni_csv, "", "N Ordine",
            ])
            writer.writerows(
                (row[0], row[4], "", "", row[5], "", row[13], "", row[7])
                for row in rows
            )
        publish_output(temporary, destination)


def genera_file_per_luogo(header, rows, commessa, data_creazione, directory, intestazioni_csv, *, template_path=TEMPLATE_PATH):
    righe_per_luogo = defaultdict(list)
    tubazioni = []
    for row in rows:
        tubo = is_tubazione(row[1])
        if tubo:
            tubazioni.append(row)
        else:
            luogo = str(row[3] or "").partition(".")[0]
            if LUOGO_BASE.fullmatch(luogo):
                righe_per_luogo[luogo].append(row)

    composizione = directory / "COMPOSIZIONE_DISTINTE"
    navision = directory / "NAVISION"
    for luogo, luogo_rows in righe_per_luogo.items():
        xlsx = composizione / f"{composition_stem(commessa)}_{luogo}.xlsx"
        destination = navision / f"{commessa}_{luogo}.csv"
        print(f"  {commessa}, {luogo}: {len(luogo_rows)} righe", flush=True)
        salva_distinta(luogo_rows, commessa, data_creazione, xlsx, intestazione=header,
                       template_path=template_path, with_pdf=True)

        salva_csv_navision(destination, luogo_rows, intestazioni_csv)

    salva_csv_navision(navision / FILE_TUBAZIONI_CSV, tubazioni, intestazioni_csv)
    # Un luogo può sparire del tutto quando l'ultima riga viene rimossa o spostata.
    for folder, prefix, extensions in (
        (composizione, f"{composition_stem(commessa)}_", {".xlsx", ".pdf"}),
        (navision, f"{commessa}_", {".csv"}),
    ):
        for output in folder.iterdir():
            if output.suffix not in extensions or not output.stem.startswith(prefix):
                continue
            luogo = output.stem[len(prefix):]
            if luogo not in righe_per_luogo and LUOGO_BASE.fullmatch(luogo) and output.is_file():
                output.unlink()
