"""Generazione delle distinte per kit."""

from pathlib import Path
from shutil import copyfile

from esportazione_distinte import (
    genera_file_per_luogo, genera_file_tubazioni, leggi_distinta_sorgente, salva_distinta,
)
from template_paths import TEMPLATE_PATH
from utility import WORKBOOK_STEM, get_kit_index, get_structure_from_xlsx
from workbook_name import composition_stem


def kit_summary_path(folder):
    return folder / f"{WORKBOOK_STEM}_{folder.name}.xlsx"


def generated_kit_folders():
    return sorted(
        folder for folder in Path(".").iterdir()
        if folder.is_dir() and not folder.is_symlink() and kit_summary_path(folder).is_file()
        and (folder / "COMPOSIZIONE_DISTINTE").is_dir() and (folder / "NAVISION").is_dir()
    )


def auto_generazione_distinta_kit(workbook_path, *, template_path=TEMPLATE_PATH):
    print("\nGenerazione distinta kit in corso...")

    data_creazione = get_structure_from_xlsx(workbook_path, source=True)[1][5]
    header, rows = leggi_distinta_sorgente(workbook_path)
    kit_index = get_kit_index(header)
    rows_by_kit = {}
    for row in rows:
        kit = row[kit_index]
        if row != header and kit not in (None, "", "Kit"):
            rows_by_kit.setdefault(str(kit), []).append(row)
    for folder in generated_kit_folders():
        rows_by_kit.setdefault(folder.name, [])

    for kit, kit_rows in rows_by_kit.items():
        print(f"\nAnalisi kit: {kit}")
        directory = Path(kit)
        for subdirectory in ("COMPOSIZIONE_DISTINTE", "NAVISION"):
            (directory / subdirectory).mkdir(parents=True, exist_ok=True)

        riepilogo = kit_summary_path(directory)
        salva_distinta(kit_rows, kit, data_creazione, riepilogo, intestazione=header, template_path=template_path)
        copyfile(
            riepilogo,
            directory / "COMPOSIZIONE_DISTINTE" / f"{composition_stem(kit)}.xlsx",
        )
        genera_file_tubazioni(
            header, kit_rows, kit, data_creazione, directory / "COMPOSIZIONE_DISTINTE",
            template_path=template_path,
        )
        genera_file_per_luogo(header, kit_rows, kit, data_creazione, directory, ("Um", "Qtà"),
                             template_path=template_path)

    print("\nGenerazione distinta completata!")
