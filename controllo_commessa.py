"""Confronto della distinta macchina con l'ultima versione dello storico."""

from functools import partial
from pathlib import Path

from report_modifiche import create_change_report
from template_paths import REPORT_TEMPLATE_PATH
from utility import (
    KIT_INDEX, MACHINE_HISTORY, get_last_file_version, get_structure_from_xlsx,
    history_directory, next_history_version, save_history_version,
)
from workbook_name import composition_stem


def controllo_commessa(workbook_path, *, template_path=REPORT_TEMPLATE_PATH):
    print("\nControllo modifiche distinta in corso...", end="")
    storico = history_directory(Path("."), MACHINE_HISTORY)
    latest = get_last_file_version(storico)
    source = get_structure_from_xlsx(workbook_path, source=True)
    name = source[0][5].split("_")[0]
    composition = Path("COMPOSIZIONE_DISTINTE") / f"{composition_stem(name)}.xlsx"
    if latest == "vuoto":
        save_history_version(storico, workbook_path, composition)
        print(f"Non sono presenti file nella cartella {storico}")
        return

    version = next_history_version(latest)
    previous = get_structure_from_xlsx(storico / latest)[3:]
    current = get_structure_from_xlsx(composition)[3:]
    create_change_report(
        "MODIFICHE_DISTINTA.xlsx", version,
        (row for row in previous if not row[KIT_INDEX]),
        (row for row in current if not row[KIT_INDEX]),
        name, source[1][5], template_path=template_path,
        history=storico,
        archive=partial(save_history_version, storico, workbook_path, composition, version=version),
    )
    print("completato!")
