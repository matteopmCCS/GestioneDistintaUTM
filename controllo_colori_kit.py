"""Completa l'evidenziazione dei report dei kit."""

from pathlib import Path

from controllo_colori import aggiorna_colori_file
from utility import KIT_INDEX, get_structure_from_xlsx


def controllo_colori_kit(workbook_path):
    rows = get_structure_from_xlsx(workbook_path, source=True)
    kits = dict.fromkeys(row[KIT_INDEX] for row in rows if row[KIT_INDEX] not in ("", "Kit"))
    for kit in kits:
        aggiorna_colori_file(Path(kit) / f"MODIFICHE_DISTINTA_{kit}.xlsx")
