from utility import WORKBOOK_STEM
from shutil import copyfile
import os

def update_history_kit(kit):
    # creo una copia v_0 in STORICO_DISTINTE
    directory_path = os.path.join(kit, "STORICO_DISTINTE")
    count = 0
    for item in os.listdir(directory_path):
        item_path = os.path.join(directory_path, item)
        if os.path.isfile(item_path):
            count = count + 1

    copyfile(os.path.join(kit, f"{WORKBOOK_STEM}_{kit}.xlsx"),
             os.path.join(directory_path, f"{WORKBOOK_STEM}_{kit}_{count}.xlsx"))
