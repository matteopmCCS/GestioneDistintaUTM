from utility import *
from shutil import copyfile
import os

def update_history():
    # creo una copia v_0 in STORICO_DISTINTE
    directory_path = "STORICO_DISTINTE"
    count = 0
    for item in os.listdir(directory_path):
        item_path = os.path.join(directory_path, item)
        if os.path.isfile(item_path):
            count = count + 1

    copyfile('CCS_Distinta articoli Posizioni.xlsx',
             'STORICO_DISTINTE\\CCS_Distinta articoli Posizioni_' + str(count) + '.xlsx')
