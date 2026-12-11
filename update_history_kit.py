from pathlib import Path

from utility import KIT_HISTORY, history_directory, save_history_version
from workbook_name import WORKBOOK_STEM, resolve_workbook


def update_history_kit(kit, workbook_path=None):
    workbook = resolve_workbook(workbook_path or Path.cwd())
    directory = workbook.parent / kit
    riepilogo = directory / f"{WORKBOOK_STEM}_{kit}.xlsx"
    save_history_version(history_directory(directory, KIT_HISTORY), workbook, riepilogo)
