from utility import *
from shutil import copyfile
import os

def update_history_kit(kit):
    # creo una copia v_0 in STORICO_DISTINTE
    directory_path = kit+"\\STORICO_DISTINTE"
    count = 0
    for item in os.listdir(directory_path):
        item_path = os.path.join(directory_path, item)
        if os.path.isfile(item_path):
            count = count + 1

    copyfile(kit+'\\CCS_Distinta articoli Posizioni_'+kit+'.xlsx',
             kit+'\\STORICO_DISTINTE\\CCS_Distinta articoli Posizioni_' +kit+"_"+ str(count) + '.xlsx')
