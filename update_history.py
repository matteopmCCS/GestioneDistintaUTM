from pathlib import Path

from utility import save_history_version
from workbook_name import resolve_workbook

def update_history(workbook_path=None):
    workbook = resolve_workbook(workbook_path or Path.cwd())
    save_history_version(workbook.parent / "STORICO_DISTINTE", workbook, workbook)
