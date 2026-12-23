"""Confronto delle distinte kit con l'ultima versione dello storico."""

from functools import partial
from auto_generazione_distinta_kit import generated_kit_folders, kit_summary_path
from report_modifiche import create_change_report
from template_paths import REPORT_TEMPLATE_PATH
from utility import (
    KIT_HISTORY, KIT_INDEX, get_last_file_version, get_structure_from_xlsx,
    history_directory, next_history_version, save_history_version,
)


def controllo_commessa_kit(workbook_path, *, template_path=REPORT_TEMPLATE_PATH):
    print()
    for folder in generated_kit_folders():
        kit = folder.name
        print(f"Controllo modifiche kit {kit} in corso...", end="")
        storico = history_directory(folder, KIT_HISTORY)
        summary = kit_summary_path(folder)
        latest = get_last_file_version(storico)
        if latest == "vuoto":
            save_history_version(storico, workbook_path, summary)
            print(f"Non sono presenti file nella cartella {storico}")
            continue

        version = next_history_version(latest)
        previous = get_structure_from_xlsx(storico / latest)[3:]
        current = get_structure_from_xlsx(summary)
        create_change_report(
            folder / f"MODIFICHE_DISTINTA_{kit}.xlsx", version,
            (row for row in previous if row[KIT_INDEX] == kit),
            (row for row in current[3:] if row[KIT_INDEX] == kit),
            kit, current[1][5], template_path=template_path,
            history=storico, kit=kit,
            archive=partial(save_history_version, storico, workbook_path, summary, version=version),
        )
        print("completato!")
