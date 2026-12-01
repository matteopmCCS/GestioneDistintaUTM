from utility import *
import openpyxl as opxl
from openpyxl.styles import Font, PatternFill
import os
import time



def controllo_colori_kit():



    origin_file = 'CCS_Distinta articoli Posizioni.xlsx'
    struct_commessa = get_structure_from_xlsx(origin_file)
    kits = []
    kits_column = [row[15] for row in struct_commessa]
    for x in kits_column:
        if x != '':
            if (x != 'Kit'):
                kits.append(x)

    kits_diff = list(dict.fromkeys(kits))
    print("")
    for k in kits_diff:
        print("Controllo colori distinta kit "+k+" in corso...", end="")
        fname_3 = k+'\\MODIFICHE_DISTINTA_'+k+'.xlsx'

        black_font = Font(color='00000000')
        orange_background = PatternFill(start_color='00FFFF99', end_color='00FFA500', fill_type="solid")

        if os.path.isfile(fname_3):
            wb = opxl.load_workbook(fname_3)

            # prendi l'ultima sheet wb_sheet
            sheet_list = wb.sheetnames
            last_sheet = sheet_list[-1:]
            last_sheet_name = last_sheet[0]

            wb_sheet = wb[last_sheet_name]
            # print(last_sheet_name)
            # wb_sheet = wb["1"]

            excel_structure_green = []
            excel_structure_red = []

            # vengono create le due liste delle righe rosse e verdi

            for row in wb_sheet.iter_rows():
                element = []
                none_element = 0
                color = "bianco"
                for cell in row:
                    #print(cell.fill.fgColor.rgb)
                    if cell.fill.fgColor.rgb == "00FF0000" or cell.fill.fgColor.rgb == "FFFF0000":
                        color = "rosso"
                    elif cell.fill.fgColor.rgb == "008FBC8F" or cell.fill.fgColor.rgb == "FF8FBC8F":
                        color = "verde"
                    element.append(cell.value)
                    if cell.value == None:
                        none_element = none_element +1
                if none_element < 12 and color == "rosso":
                    excel_structure_red.append(element)
                if none_element < 12 and color == "verde":
                    excel_structure_green.append(element)

            # print(excel_structure_red)
            # print(excel_structure_green)

            # seleziono i codici che sono stati modificati da colorare in arancione

            codici_modificati = []
            for i in excel_structure_red:
                for j in excel_structure_green:
                    if i[4] == j[4]:
                        codici_modificati.append(j[4])
                        break

            # seleziono i codici che sono stati modificati da colorare in arancione selezionandone uno solo

            # codici_modificati = []
            # for i in excel_structure_red:
            #     for j in excel_structure_green:
            #         if (i[4] not in codici_modificati) and j[4] == i[4]:
            #             codici_modificati.append(j[4])

            # print(codici_modificati)

            # colora tutti

            # for row in wb_sheet.iter_rows():
            #     for cell in row:
            #         for element in codici_modificati:
            #             if cell.value in codici_modificati:
            #                 cell.fill = orange_background

            # colora solo la prima riga trovata verde e rossa

            for element in codici_modificati:
                first_green = 0
                first_red = 0
                for row in wb_sheet.iter_rows():
                    for cell in row:
                        if cell.value == element and (cell.fill.fgColor.rgb == "008FBC8F" or cell.fill.fgColor.rgb == "FF8FBC8F") and first_green == 0:
                            cell.fill = orange_background
                            first_green = 1
                            break

                        if cell.value == element and (cell.fill.fgColor.rgb == "00FF0000" or cell.fill.fgColor.rgb == "FFFF0000")and first_red == 0 and first_green == 1:
                            cell.fill = orange_background
                            first_red = 1
                            break
                    if first_green == 1 and first_red == 1:
                        break
            save_workbook_atomic(wb, fname_3)

        print("completato!")





