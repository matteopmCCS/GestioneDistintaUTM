from workbook_name import WORKBOOK_STEM, resolve_workbook
from shutil import copyfile
import os

def update_history(workbook_path=None):
    # creo una copia v_0 in STORICO_DISTINTE
    directory_path = "STORICO_DISTINTE"
    count = 0
    for item in os.listdir(directory_path):
        item_path = os.path.join(directory_path, item)
        if os.path.isfile(item_path):
            count = count + 1

    copyfile(resolve_workbook(workbook_path or os.getcwd()),
             os.path.join(directory_path, f"{WORKBOOK_STEM}_{count}.xlsx"))
