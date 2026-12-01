import os
import shutil
from pathlib import Path

import openpyxl

from utility import *
import json
from shutil import copyfile
from openpyxl import load_workbook
import csv
import re
import create_pdf as pdf

def preview():
    import pythoncom
    import win32com.client

    fname = 'CCS_Distinta articoli Posizioni.xlsx'
    pythoncom.CoInitialize()
    excel_app = None
    excel_book = None
    try:
        excel_app = win32com.client.DispatchEx("Excel.Application")
        excel_app.Visible = False
        excel_book = excel_app.Workbooks.Open(str(Path(fname).resolve()))
        excel_book.Save()
    finally:
        try:
            if excel_book is not None:
                excel_book.Close(SaveChanges=False)
        finally:
            try:
                if excel_app is not None:
                    excel_app.Quit()
            finally:
                pythoncom.CoUninitialize()


def auto_generazione_distinta():
    print("Generazione distinta in corso...")

    RIGA_INIZIALE = 4
    RIGA_INIZIALE_XLSX = 4
    RIGA_INIZIALE_CSV = 2

    fname = 'CCS_Distinta articoli Posizioni.xlsx'
    fname2 = 'CCS_Distinta articoli Posizioni2.xlsx'
    json_tipi_path = '\\\\ccesrv00\\Progettazione Elettrica\\Commesse\\Z_TEMPLATE_AUTOGENERAZIONE_DISTINTA\\luoghi.json'

    excel_structure_commessa = get_structure_from_xlsx(fname)

    name_commessa_entire = excel_structure_commessa[0][5]
    name_commessa = name_commessa_entire.split("_")[0]
    data_creazione = excel_structure_commessa[1][5]

    with open(json_tipi_path) as f:
        json_data = json.load(f)

    move = False
    dir = []
    if not (os.path.exists("COMPOSIZIONE_DISTINTE")):
        os.mkdir("COMPOSIZIONE_DISTINTE")
    else:
        dir = os.listdir("COMPOSIZIONE_DISTINTE")
        if len(dir) != 0:
            for d in dir:
                p = os.path.join("COMPOSIZIONE_DISTINTE\\", d)
                if name_commessa not in d and os.path.isfile(p):
                    move = True
    if move == True:
        if not (os.path.exists("COMPOSIZIONE_DISTINTE\\OLD")):
            os.mkdir("COMPOSIZIONE_DISTINTE\\OLD")
        source = "COMPOSIZIONE_DISTINTE"
        dest = "COMPOSIZIONE_DISTINTE\\OLD"
        for d in dir:
            p = os.path.join("COMPOSIZIONE_DISTINTE\\", d)
            if name_commessa not in d and os.path.isfile(p):
                src_path = os.path.join(source, d)
                dst_path = os.path.join(dest, d)
                shutil.move(src_path, dst_path)

    if not (os.path.exists("NAVISION")):
        os.mkdir("NAVISION")
    else:
        dir = os.listdir("NAVISION")
        if len(dir) != 0:
            for d in dir:
                p = os.path.join("NAVISION\\", d)
                if name_commessa not in d and os.path.isfile(p):
                    move = True
    if move == True:
        if not (os.path.exists("NAVISION\\OLD")):
            os.mkdir("NAVISION\\OLD")
        source = "NAVISION"
        dest = "NAVISION\\OLD"
        for d in dir:
            p = os.path.join("NAVISION\\", d)
            if name_commessa not in d and os.path.isfile(p):
                src_path = os.path.join(source, d)
                dst_path = os.path.join(dest, d)
                shutil.move(src_path, dst_path)

    if not (os.path.exists("STORICO_DISTINTE")):
        os.mkdir("STORICO_DISTINTE")

    removeKit(fname)

    for element in json_data:
        # Contatori riga iniziale
        write_row_pulpito = RIGA_INIZIALE
        write_row_quadro = RIGA_INIZIALE
        write_row_elettromeccanica = RIGA_INIZIALE
        write_row_repitching = RIGA_INIZIALE
        write_row_bordo_moduli = RIGA_INIZIALE
        write_row_error = RIGA_INIZIALE
        flag_elmininazione = 0
        csv_has_rows = False
        print("")
        print("Analisi " + element)

        # Creazione xlsx
        output_name_file = 'COMPOSIZIONE_DISTINTE\\' + name_commessa + '_Distinta_Articoli_Posizioni_' + str(element) + '.xlsx'


        #output_name_file_pdf = name_commessa + '_Distinta_Articoli_Posizioni_' + element + '.xlsx'
        # copyfile('\\\\ccesrv00\\Progettazione Elettrica\\Commesse\\Z_TEMPLATE_AUTOGENERAZIONE_DISTINTA\\Commessa_Distinta_Articoli_Posizioni_Template.xlsx', output_name_file)
        copyfile(
            '\\\\ccesrv00\\Progettazione Elettrica\\Commesse\\Z_TEMPLATE_AUTOGENERAZIONE_DISTINTA\\Modello_Distinta_Posizioni.xlsx',
            str(output_name_file))

        #NEW: con il comando removeKit creo una copia in COMPOSIZIONE DISTINTE della distinta senza kit

        #creo una copia del file distinta in COMPOSIZIONE_DISTINTE
        # copyfile('CCS_Distinta articoli Posizioni.xlsx',
        #          'COMPOSIZIONE_DISTINTE\\' + name_commessa + '_Distinta_Articoli_Posizioni.xlsx')


        luogo = json_data[element]

        wb = load_workbook(filename=output_name_file)
        # Get the current Active Sheet
        ws = wb.active

        ws.cell(row=1, column=6).value = name_commessa
        ws.cell(row=2, column=6).value = data_creazione

        # Creazione csv
        output_name_file_csv_nav = 'NAVISION\\' + name_commessa + '_' + luogo[2] + '_' + element + '.csv'
        # print(output_name_file_csv_nav)
        csv_temporary = output_name_file_csv_nav + '.tmp'
        with open(csv_temporary, 'w', newline='') as file:
            writer = csv.writer(file, delimiter=";")
            writer.writerow(["Pag", "Codice Articolo", "", "", "Descrizione", "um", "qtà", "", "N Ordine"])

            for row_index, row in enumerate(excel_structure_commessa, start=1):
                if row_index == 1 or row_index % 1000 == 0:
                    print(f"  Elaborazione righe {row_index}/{len(excel_structure_commessa)}", flush=True)
                if row[15] == '':
                    if luogo[0] == "M29":
                        if (
                                (row[3] == luogo[0]) and (row[4] != '') and (row[5] != '') and (row[2] != '')
                                and not (' ' in row[0])
                                and not (' ' in row[2])
                                and not (' ' in row[3])
                                and not (' ' in row[9]) and not (' ' in row[10])
                                and ((row[2] == "PLC") or (re.sub("[^0-9]", "", row[0]) in row[1]))
                                and (is_valid_article_number(row[0])) and (is_valid_quantity(row[9])) and (row[15] == '')
                        ):
                            # and ((row[2] == "PLC") or (row[0] in row[1]))

                            ws.cell(row=write_row_pulpito, column=1).value = row[0]
                            ws.cell(row=write_row_pulpito, column=2).value = row[1]
                            ws.cell(row=write_row_pulpito, column=3).value = row[2]
                            ws.cell(row=write_row_pulpito, column=4).value = row[3]
                            ws.cell(row=write_row_pulpito, column=5).value = row[4]
                            ws.cell(row=write_row_pulpito, column=6).value = row[5]
                            ws.cell(row=write_row_pulpito, column=7).value = row[6]
                            ws.cell(row=write_row_pulpito, column=8).value = row[7]
                            ws.cell(row=write_row_pulpito, column=9).value = row[8]
                            ws.cell(row=write_row_pulpito, column=10).value = row[9]
                            ws.cell(row=write_row_pulpito, column=11).value = row[10]
                            ws.cell(row=write_row_pulpito, column=12).value = row[11]
                            ws.cell(row=write_row_pulpito, column=13).value = row[12]
                            ws.cell(row=write_row_pulpito, column=14).value = row[13]
                            ws.cell(row=write_row_pulpito, column=15).value = row[14]
                            ws.cell(row=write_row_pulpito, column=16).value = row[15]

                            write_row_pulpito = write_row_pulpito + 1

                            # Write csv
                            writer.writerow([row[0], row[4], "", "", row[5], "", row[13], "", row[7]])
                            csv_has_rows = True

                            # if row[12] == "PreAssembl":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[9], "", row[7]])
                            # elif row[12] != "PreAssembl" and row[10] == "":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[9], "", row[7]])
                            # elif row[12] != "PreAssembl" and row[10] != "":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[10], "", row[7]])

                    elif luogo[0] == "C":
                        if (
                                (row[3][0:1] == luogo[0]) and (row[4] != '') and (row[5] != '') and (row[2] != '') and not (
                                ' ' in row[0]) and not (' ' in row[2]) and not (' ' in row[3])
                                and not (' ' in row[9]) and not (' ' in row[10])
                                and ((row[2] == "PLC") or (re.sub("[^0-9]", "", row[0]) in row[1]))
                                and (is_valid_article_number(row[0]))
                                and (is_valid_quantity(row[9])) and (row[15] == '')
                        ):
                            # and ((row[2] == "PLC") or (row[0] in row[1]))

                            ws.cell(row=write_row_quadro, column=1).value = row[0]
                            ws.cell(row=write_row_quadro, column=2).value = row[1]
                            ws.cell(row=write_row_quadro, column=3).value = row[2]
                            ws.cell(row=write_row_quadro, column=4).value = row[3]
                            ws.cell(row=write_row_quadro, column=5).value = row[4]
                            ws.cell(row=write_row_quadro, column=6).value = row[5]
                            ws.cell(row=write_row_quadro, column=7).value = row[6]
                            ws.cell(row=write_row_quadro, column=8).value = row[7]
                            ws.cell(row=write_row_quadro, column=9).value = row[8]
                            ws.cell(row=write_row_quadro, column=10).value = row[9]
                            ws.cell(row=write_row_quadro, column=11).value = row[10]
                            ws.cell(row=write_row_quadro, column=12).value = row[11]
                            ws.cell(row=write_row_quadro, column=13).value = row[12]
                            ws.cell(row=write_row_quadro, column=14).value = row[13]
                            ws.cell(row=write_row_quadro, column=15).value = row[14]
                            ws.cell(row=write_row_quadro, column=16).value = row[15]

                            write_row_quadro = write_row_quadro + 1

                            # Write csv

                            writer.writerow([row[0], row[4], "", "", row[5], "", row[13], "", row[7]])
                            csv_has_rows = True

                            # if row[12] == "PreAssembl":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[9], "", row[7]])
                            # elif row[12] != "PreAssembl" and row[10] == "":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[9], "", row[7]])
                            # elif row[12] != "PreAssembl" and row[10] != "":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[10], "", row[7]])
                            # print(row)
                    elif luogo[0] == ".E":
                        if (
                                (row[3][-2:] == luogo[0]) and (row[4] != '') and (row[5] != '') and (row[2] != '')
                                and not (' ' in row[0]) and not (' ' in row[2]) and not (' ' in row[3])
                                and not (' ' in row[9]) and not (' ' in row[10]) and ((row[2] == "PLC") or (re.sub("[^0-9]", "", row[0]) in row[1]))
                                and (is_valid_article_number(row[0])) and (is_valid_quantity(row[9])) and (row[15] == '')
                        ):
                            # and ((row[2] == "PLC") or (row[0] in row[1]))

                            ws.cell(row=write_row_elettromeccanica, column=1).value = row[0]
                            ws.cell(row=write_row_elettromeccanica, column=2).value = row[1]
                            ws.cell(row=write_row_elettromeccanica, column=3).value = row[2]
                            ws.cell(row=write_row_elettromeccanica, column=4).value = row[3]
                            ws.cell(row=write_row_elettromeccanica, column=5).value = row[4]
                            ws.cell(row=write_row_elettromeccanica, column=6).value = row[5]
                            ws.cell(row=write_row_elettromeccanica, column=7).value = row[6]
                            ws.cell(row=write_row_elettromeccanica, column=8).value = row[7]
                            ws.cell(row=write_row_elettromeccanica, column=9).value = row[8]
                            ws.cell(row=write_row_elettromeccanica, column=10).value = row[9]
                            ws.cell(row=write_row_elettromeccanica, column=11).value = row[10]
                            ws.cell(row=write_row_elettromeccanica, column=12).value = row[11]
                            ws.cell(row=write_row_elettromeccanica, column=13).value = row[12]
                            ws.cell(row=write_row_elettromeccanica, column=14).value = row[13]
                            ws.cell(row=write_row_elettromeccanica, column=15).value = row[14]
                            ws.cell(row=write_row_elettromeccanica, column=16).value = row[15]

                            write_row_elettromeccanica = write_row_elettromeccanica + 1

                            # Write csv

                            writer.writerow([row[0], row[4], "", "", row[5], "", row[13], "", row[7]])
                            csv_has_rows = True

                            # if row[12] == "PreAssembl":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[9], "", row[7]])
                            # elif row[12] != "PreAssembl" and row[10] == "":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[9], "", row[7]])
                            # elif row[12] != "PreAssembl" and row[10] != "":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[10], "", row[7]])
                            # print(row)
                    elif luogo[0] == ".R":
                        if (
                                (row[3][-2:] == luogo[0]) and (row[4] != '') and (row[5] != '') and (row[2] != '')
                                and not (' ' in row[0]) and not (' ' in row[2]) and not (' ' in row[3])
                                and not (' ' in row[9]) and not (' ' in row[10]) and ((row[2] == "PLC") or (re.sub("[^0-9]", "", row[0]) in row[1]))
                                and (is_valid_article_number(row[0])) and (is_valid_quantity(row[9])) and (row[15] == '')
                        ):
                            # and ((row[2] == "PLC") or (row[0] in row[1]))

                            ws.cell(row=write_row_repitching, column=1).value = row[0]
                            ws.cell(row=write_row_repitching, column=1).value = row[0]
                            ws.cell(row=write_row_repitching, column=2).value = row[1]
                            ws.cell(row=write_row_repitching, column=3).value = row[2]
                            ws.cell(row=write_row_repitching, column=4).value = row[3]
                            ws.cell(row=write_row_repitching, column=5).value = row[4]
                            ws.cell(row=write_row_repitching, column=6).value = row[5]
                            ws.cell(row=write_row_repitching, column=7).value = row[6]
                            ws.cell(row=write_row_repitching, column=8).value = row[7]
                            ws.cell(row=write_row_repitching, column=9).value = row[8]
                            ws.cell(row=write_row_repitching, column=10).value = row[9]
                            ws.cell(row=write_row_repitching, column=11).value = row[10]
                            ws.cell(row=write_row_repitching, column=12).value = row[11]
                            ws.cell(row=write_row_repitching, column=13).value = row[12]
                            ws.cell(row=write_row_repitching, column=14).value = row[13]
                            ws.cell(row=write_row_repitching, column=15).value = row[14]
                            ws.cell(row=write_row_repitching, column=16).value = row[15]

                            write_row_repitching = write_row_repitching + 1

                            # Write csv

                            writer.writerow([row[0], row[4], "", "", row[5], "", row[13], "", row[7]])
                            csv_has_rows = True

                            # if row[12] == "PreAssembl":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[9], "", row[7]])
                            # elif row[12] != "PreAssembl" and row[10] == "":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[9], "", row[7]])
                            # elif row[12] != "PreAssembl" and row[10] != "":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[10], "", row[7]])
                            # print(row)
                    elif luogo[0] == "BM":
                        # if (
                        #         (row[3] == luogo[0] or (row[3][0:1] == luogo[1] and row[3][-2:] != ".E" and row[3][-2:] != ".R" and row[3] != "M29"))
                        #         and (row[4] != '') and (row[5] != '') and (row[2] != '')
                        #         and not (' ' in row[0])
                        #         and not (' ' in row[2])
                        #         and not (' ' in row[3]) and not (' ' in row[9]) and not (' ' in row[10])
                        #         and ((row[2] == "PLC") or (re.sub("[^0-9]", "", row[0]) in row[1])) and (
                        #         is_valid_article_number(row[0]))
                        #         and (is_valid_quantity(row[9])) and (row[15] == '')
                        # ):
                        if (row[3] == luogo[0] or (
                                row[3][0:1] == luogo[1] and row[3][-2:] != ".E" and row[3][-2:] != ".R" and row[
                            3] != "M29")) and (row[4] != '') and (row[5] != '') and (row[2] != '') \
                                and not (' ' in row[0]) and not (' ' in row[2]) and not (' ' in row[3]) and not (
                                ' ' in row[9]) and not (' ' in row[10]) and (
                                (row[2] == "PLC") or (re.sub("[^0-9]", "", row[0]) in row[1])) and (
                                is_valid_article_number(row[0])) \
                                and (is_valid_quantity(row[9])) :
                            # and ((row[2] == "PLC") or (row[0] in row[1]))

                            ws.cell(row=write_row_bordo_moduli, column=1).value = row[0]
                            ws.cell(row=write_row_bordo_moduli, column=1).value = row[0]
                            ws.cell(row=write_row_bordo_moduli, column=2).value = row[1]
                            ws.cell(row=write_row_bordo_moduli, column=3).value = row[2]
                            ws.cell(row=write_row_bordo_moduli, column=4).value = row[3]
                            ws.cell(row=write_row_bordo_moduli, column=5).value = row[4]
                            ws.cell(row=write_row_bordo_moduli, column=6).value = row[5]
                            ws.cell(row=write_row_bordo_moduli, column=7).value = row[6]
                            ws.cell(row=write_row_bordo_moduli, column=8).value = row[7]
                            ws.cell(row=write_row_bordo_moduli, column=9).value = row[8]
                            ws.cell(row=write_row_bordo_moduli, column=10).value = row[9]
                            ws.cell(row=write_row_bordo_moduli, column=11).value = row[10]
                            ws.cell(row=write_row_bordo_moduli, column=12).value = row[11]
                            ws.cell(row=write_row_bordo_moduli, column=13).value = row[12]
                            ws.cell(row=write_row_bordo_moduli, column=14).value = row[13]
                            ws.cell(row=write_row_bordo_moduli, column=15).value = row[14]
                            ws.cell(row=write_row_bordo_moduli, column=16).value = row[15]

                            write_row_bordo_moduli = write_row_bordo_moduli + 1

                            # Write csv

                            writer.writerow([row[0], row[4], "", "", row[5], "", row[13], "", row[7]])
                            csv_has_rows = True

                            # if row[12] == "PreAssembl":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[9], "", row[7]])
                            # elif row[12] != "PreAssembl" and row[10] == "":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[9], "", row[7]])
                            # elif row[12] != "PreAssembl" and row[10] != "":
                            #     writer.writerow([row[0], row[4], "", "", row[5], "", row[10], "", row[7]])
                            # print(row)
                    elif luogo[0] == "ERROR":
                        if ((row[3] != "M29") and (row[3][0:1] != 'C') and (row[3][-2:] != ".E") and (row[3][-2:] != ".R")\
                            and (row[3] != "BM") and (row[3][0:1] != "M")) \
                                or ((row[3] == "M29") and (row[4] == '' or row[5] == '')) \
                                or ((row[3][0:1] == "C") and (row[4] == '' or row[5] == '')) \
                                or ((row[3][-2:] == ".E") and (row[4] == '' or row[5] == '')) \
                                or ((row[3][-2:] == ".R") and (row[4] == '' or row[5] == '')) \
                                or ((row[3] == "BM") and (row[4] == '' or row[5] == '')) \
                                or ((row[3][0:1] == "M" and row[3][-2:] != ".E" and row[3][-2:] != ".R" and row[
                            3] != "M29") and (row[4] == '' or row[5] == '' or row[2] == '')) \
                                or (row[0] == "") or (row[2] == "") or (row[3] == "") or (row[9] == "") \
                                or not ((row[2] == "PLC") or (row[0] in row[1])) \
                                or (not is_valid_article_number(row[0])) \
                                or (not is_valid_quantity(row[9])) \
                                or (row[14] == "X"):
                                    if(row[15] == ''):
                                        # or not((row[2] == "PLC") or (row[0] in row[1]))\
                                        if (row[4] != "Nome progetto") and (row[4] != "Data odierna") and (row[4] != "Cod. articolo"):
                                            ws.cell(row=write_row_error, column=1).value = row[0]
                                            ws.cell(row=write_row_error, column=2).value = row[1]
                                            ws.cell(row=write_row_error, column=3).value = row[2]
                                            ws.cell(row=write_row_error, column=4).value = row[3]
                                            ws.cell(row=write_row_error, column=5).value = row[4]
                                            ws.cell(row=write_row_error, column=6).value = row[5]
                                            ws.cell(row=write_row_error, column=7).value = row[6]
                                            ws.cell(row=write_row_error, column=8).value = row[7]
                                            ws.cell(row=write_row_error, column=9).value = row[8]
                                            ws.cell(row=write_row_error, column=10).value = row[9]
                                            ws.cell(row=write_row_error, column=11).value = row[10]
                                            ws.cell(row=write_row_error, column=12).value = row[11]
                                            ws.cell(row=write_row_error, column=13).value = row[12]
                                            ws.cell(row=write_row_error, column=14).value = row[13]
                                            ws.cell(row=write_row_error, column=15).value = row[14]
                                            ws.cell(row=write_row_error, column=16).value = row[15]

                                            write_row_error = write_row_error + 1

            save_workbook_atomic(wb, output_name_file)
            wb.close()

            # Eliminazione dei file xslx se sono stati generati vuoti

            if (ws.cell(row=RIGA_INIZIALE_XLSX, column=1).value == None) and \
                    (ws.cell(row=RIGA_INIZIALE_XLSX, column=2).value == None) and \
                    (ws.cell(row=RIGA_INIZIALE_XLSX, column=3).value == None) and \
                    (ws.cell(row=RIGA_INIZIALE_XLSX, column=4).value == None) and \
                    (ws.cell(row=RIGA_INIZIALE_XLSX, column=5).value == None) and \
                    (ws.cell(row=RIGA_INIZIALE_XLSX, column=6).value == None) and \
                    (ws.cell(row=RIGA_INIZIALE_XLSX, column=7).value == None) and \
                    (ws.cell(row=RIGA_INIZIALE_XLSX, column=8).value == None) and \
                    (ws.cell(row=RIGA_INIZIALE_XLSX, column=9).value == None) and \
                    (ws.cell(row=RIGA_INIZIALE_XLSX, column=10).value == None) and \
                    (ws.cell(row=RIGA_INIZIALE_XLSX, column=11).value == None) and \
                    (ws.cell(row=RIGA_INIZIALE_XLSX, column=12).value == None) and \
                    (ws.cell(row=RIGA_INIZIALE_XLSX, column=13).value == None) and \
                    (ws.cell(row=RIGA_INIZIALE_XLSX, column=14).value == None) and \
                    (ws.cell(row=RIGA_INIZIALE_XLSX, column=15).value == None) and \
                    (ws.cell(row=RIGA_INIZIALE_XLSX, column=16).value == None):
                flag_elmininazione = 1

            if flag_elmininazione:
                os.remove(output_name_file)
                print("File .xlsx non generato per assenza di componenti")
            else:
                if element != "errori":
                    pdf.create_pdf(output_name_file)
                    print("Creazione del file .pdf completata")
                print("Creazione del file .xlsx completata")

        if csv_has_rows:
            os.replace(csv_temporary, output_name_file_csv_nav)
            print("Creazione del file .csv completata")
        else:
            os.remove(csv_temporary)
            try:
                os.remove(output_name_file_csv_nav)
            except FileNotFoundError:
                pass
            print("File .csv non generato per assenza di componenti")


    print("\nGenerazione distinta completata!")


    if os.path.isfile('NAVISION\\' + name_commessa + '__errori.csv'):
        os.remove('NAVISION\\' + name_commessa + '__errori.csv')

    # os.remove('NAVISION\\' + name_commessa + '__errori.csv')

    # per ogni file creato controlla se i file generati hanno un valore sulle rispettive celle:
    # - controlla se i file xlsx hanno un valore sulla cella A4
    # - controlla se i file csv hanno un valore sulla cella A2
    # se la cella contiene un valore vuoto cancella il file

    # composizione_distinte = os.listdir("COMPOSIZIONE_DISTINTE")
    #
    # for composizione in composizione_distinte:
    #
    #     wb = load_workbook(filename="COMPOSIZIONE_DISTINTE\\" + composizione)
    #     # Get the current Active Sheet
    #     ws = wb.active
    #
    #     if (ws.cell(row=RIGA_INIZIALE_XLSX, column=1).value == ""):
    #
    #
    #             ws.cell(row=2, column=6).value = data_creazione




