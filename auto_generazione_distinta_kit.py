"""Generazione delle distinte per kit."""

from pathlib import Path
from shutil import copyfile

from esportazione_distinte import genera_file_per_luogo, salva_distinta
from utility import get_structure_from_xlsx


def auto_generazione_distinta_kit():
    print("\nGenerazione distinta kit in corso...")

    rows = get_structure_from_xlsx("CCS_Distinta articoli Posizioni.xlsx")
    data_creazione = rows[1][5]
    rows_by_kit = {}
    for row in rows:
        kit = row[15]
        if kit not in ("", "Kit"):
            rows_by_kit.setdefault(kit, []).append(row)

    for kit, kit_rows in rows_by_kit.items():
        print(f"\nAnalisi kit: {kit}")
        directory = Path(kit)
        for subdirectory in ("COMPOSIZIONE_DISTINTE", "NAVISION", "STORICO_DISTINTE"):
            (directory / subdirectory).mkdir(parents=True, exist_ok=True)

        riepilogo = directory / f"CCS_Distinta articoli Posizioni_{kit}.xlsx"
        salva_distinta(kit_rows, kit, data_creazione, riepilogo)
        copyfile(
            riepilogo,
            directory / "COMPOSIZIONE_DISTINTE" / f"{kit}_Distinta_Articoli_Posizioni.xlsx",
        )
        genera_file_per_luogo(kit_rows, kit, data_creazione, directory, ("Um", "Qtà"))

    print("\nGenerazione distinta completata!")
