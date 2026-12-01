from utility import *
from shutil import copyfile
import openpyxl as opxl
from openpyxl.styles import Font, PatternFill
import os
import update_history_kit as uhk


def controllo_commessa_kit():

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
    for kit in kits_diff:

        print("Controllo modifiche kit " + kit+" in corso...",end="")
        fname = get_last_file_version(kit + "\\STORICO_DISTINTE")

        # salvo il numero dell'ultima versione
        lastchar = fname.rfind('_')
        substring = fname[lastchar+1:]
        #fname_sub = fname.replace(str(''+kit+'\\CCS_Distinta articoli Posizioni_'+kit+"_"), '')
        num_version_storico = substring.replace('.xlsx', '')
        flag_eliminazione = 0
        RIGA_INIZIALE = 4
        if fname != "vuoto":

            fname_1 = kit + '\\CCS_Distinta articoli Posizioni_' + kit + '.xlsx'

            fname_2 = kit + '\\STORICO_DISTINTE\\' + str(fname)
            fname_3 = kit + '\\MODIFICHE_DISTINTA_' + kit + '.xlsx'
            template_con_prima_sheet = '\\\\ccesrv00\\Progettazione Elettrica\\Commesse\\Z_TEMPLATE_AUTOGENERAZIONE_DISTINTA\\Commessa_Distinta_Articoli_Posizioni_Template.xlsx'
            json_tipi_path = '\\\\ccesrv00\\Progettazione Elettrica\\Commesse\\Z_TEMPLATE_AUTOGENERAZIONE_DISTINTA\\luoghi.json'

            nuova_commessa = get_structure_from_xlsx(fname_1)
            vecchia_commessa = get_structure_from_xlsx(fname_2)
            nome_commessa = nuova_commessa[0][5]
            data_modifica = nuova_commessa[1][5]

            red_font = Font(color='00FF0000', italic=True)
            red_background = PatternFill(start_color='00FF0000', end_color='00FF0000', fill_type="solid")
            green_font = Font(color='008FBC8F', italic=True)
            green_background = PatternFill(start_color='008FBC8F', end_color='008FBC8F', fill_type="solid")
            black_font = Font(color='00000000')
            yellow_background = PatternFill(start_color='00FFFF99', end_color='00FFFF99', fill_type="solid")
            black_font = Font(color='00000000')
            orange_background = PatternFill(start_color='00FF9900', end_color='00FF9900', fill_type="solid")

            if os.path.isfile(fname_3):
                # copia l'ultima sheet
                wb = opxl.load_workbook(fname_3)
                sheet_list = wb.sheetnames
                last_sheet = sheet_list[-1:]
                last_sheet_name = last_sheet[0]

                first_sheet = sheet_list[0]
                first_sheet_name = first_sheet[0]

                target = wb[last_sheet_name]
                target2 = wb[first_sheet_name]

                wb.copy_worksheet(target2)

                sheet_list = wb.sheetnames
                last_sheet = sheet_list[-1:]
                last_sheet_name_2 = last_sheet[0]

                ss_sheet = wb[last_sheet_name_2]
                if (any(c.isalpha() for c in last_sheet_name)):
                    name_to_save = last_sheet_name
                else:
                    name_to_save = str(int(last_sheet_name) + 1)

                ss_sheet.title = name_to_save
                save_workbook_atomic(wb, fname_3)

                # ss_sheet = wb[last_sheet_name_2]
                # name_to_save = str(int(last_sheet_name) + 1)
                # ss_sheet.title = num_version_storico
                # wb.save(fname_3)

                wb = opxl.load_workbook(fname_3)

                # prendi l'ultima sheet wb_sheet
                sheet_list = wb.sheetnames
                last_sheet = sheet_list[-1:]
                last_sheet_name = last_sheet[0]

                wb_sheet = wb[last_sheet_name]
                wb_sheet.cell(row=1, column=6).value = kit
                wb_sheet.cell(row=2, column=6).value = data_modifica

            else:
                # riprendi il file di modifiche, aggiungi una sheet e aggiungi le righe modificate
                # print("Test 2")
                copyfile(
                    '\\\\ccesrv00\\Progettazione Elettrica\\Commesse\\Z_TEMPLATE_AUTOGENERAZIONE_DISTINTA\\Commessa_Distinta_Articoli_Posizioni_Template.xlsx',
                    fname_3)

                # fai i controlli e scrivi le modifiche sulla sheet attiva
                wb = opxl.load_workbook(filename=fname_3)
                # Get the current Active Sheet
                wb_sheet = wb.active
                sheet_list = wb.sheetnames
                last_sheet = sheet_list[-1:]
                last_sheet_name = last_sheet[0]
                ss_sheet = wb[last_sheet_name]
                # if (num_version_storico == '0'):
                #     ss_sheet.title = str(int(num_version_storico) + 1)
                # else:
                #     ss_sheet.title = str(int(num_version_storico))
                ss_sheet.title = num_version_storico
                wb_sheet.cell(row=1, column=6).value = nome_commessa
                wb_sheet.cell(row=2, column=6).value = data_modifica

            if (any(c.isalpha() for c in last_sheet_name)):
                wb.remove(wb[last_sheet_name])
                save_workbook_atomic(wb, fname_3)

            # Indicizza le righe per evitare il confronto completo tra le due distinte.
            old_rows_by_key = index_rows_by_identity(vecchia_commessa, include_kit=True)
            new_rows_by_key = index_rows_by_identity(nuova_commessa, include_kit=True)

            # controlla se la riga è uguale
            for row_nc in nuova_commessa:
                flag_trovato = 0
                if row_nc[15] != '':
                    for row_vc in old_rows_by_key.get(tuple(row_nc[:5]) + (row_nc[15],), ()):
                        if row_vc[15] != '':
                                # modifica sulla quantità/lunghezza or kit
                                if ((row_nc[0] == row_vc[0]) and (row_nc[1] == row_vc[1]) and (row_nc[2] == row_vc[2])
                                        and (row_nc[3] == row_vc[3]) and (row_nc[4] == row_vc[4]) and (
                                                row_nc[15] == row_vc[15])
                                        and ((row_nc[9] != row_vc[9]) or (row_nc[10] != row_vc[10]) or (
                                                row_nc[12] != row_vc[12]))):

                                    # copia la riga nel file delle modifiche
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=1).value = row_nc[0]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=2).value = row_nc[1]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=3).value = row_nc[2]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=4).value = row_nc[3]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=5).value = row_nc[4]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=6).value = row_nc[5]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=7).value = row_nc[6]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=8).value = row_nc[7]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=9).value = row_nc[8]

                                    if row_nc[9] != "" and row_vc[9] != "":
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).value = row_nc[9] + " (" + row_vc[
                                            9] + ")"

                                    if row_nc[9] != "" and row_vc[9] == "":
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).value = row_nc[9]

                                    if row_nc[9] == "" and row_vc[9] != "":
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).value = " (" + row_vc[9] + ")"

                                    if row_nc[9] == "" and row_vc[9] == "":
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).value = ""

                                    ##

                                    if row_nc[10] != "" and row_vc[10] != "":
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).value = row_nc[10] + " (" + row_vc[
                                            10] + ")"

                                    if row_nc[10] != "" and row_vc[10] == "":
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).value = row_nc[10]

                                    if row_nc[10] == "" and row_vc[10] != "":
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).value = " (" + row_vc[10] + ")"

                                    if row_nc[10] == "" and row_vc[10] == "":
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).value = ""

                                    wb_sheet.cell(row=RIGA_INIZIALE, column=12).value = row_nc[11]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=13).value = row_nc[12]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=14).value = row_nc[13]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=15).value = row_nc[14]
                                    wb_sheet.cell(row=RIGA_INIZIALE, column=16).value = row_nc[15]

                                    # controlla quantità e lunghezza, se diverso scrivi e colora
                                    if float(row_nc[9]) > float(row_vc[9]):
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).fill = green_background
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).font = black_font
                                        # wb_sheet.cell(row=RIGA_INIZIALE, column=10).fill = opxl.PatternFill(start_color='FFFF0000', end_color='FFFF0000', fill_type='solid')
                                        # print("cambia colore cella in verde")
                                        # cambia colore alla cella in verde perchè è stata aggiunta una qnt

                                    elif float(row_nc[9]) < float(row_vc[9]):
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).fill = red_background
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).font = black_font
                                        # wb_sheet.cell(row=RIGA_INIZIALE, column=10).fill = opxl.PatternFill(start_color='FFFF0000', end_color='FFFF0000', fill_type='solid')
                                        # print("cambia colore cella in rosso")

                                    if row_nc[12] != row_vc[12]:
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=14).fill = orange_background
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=14).font = black_font

                                    if row_nc[10] == '' or row_vc[10] == '':
                                        # if float(row_nc[10].replace(",", ".")) > float(row_vc[10].replace(",", ".")):
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).fill = yellow_background
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).font = black_font
                                        # wb_sheet.cell(row=RIGA_INIZIALE, column=11).fill = opxl.PatternFill(start_color='FFFF0000', end_color='FFFF0000', fill_type='solid')
                                        # print("cambia colore cella in verde")
                                        # cambia colore alla cella in verde perchè è stata aggiunta una qnt

                                        # elif float(row_nc[10].replace(",", ".")) < float(row_vc[10].replace(",", ".")):
                                        #     wb_sheet.cell(row=RIGA_INIZIALE, column=11).fill = red_background
                                        #     wb_sheet.cell(row=RIGA_INIZIALE, column=11).font = black_font
                                        #     #wb_sheet.cell(row=RIGA_INIZIALE, column=11).fill = opxl.PatternFill(start_color='FFFF0000', end_color='FFFF0000', fill_type='solid')
                                        #     #print("cambia colore cella in rosso")
                                    else:
                                        if float(row_nc[10].replace(",", ".")) > float(row_vc[10].replace(",", ".")):
                                            wb_sheet.cell(row=RIGA_INIZIALE, column=11).fill = green_background
                                            wb_sheet.cell(row=RIGA_INIZIALE, column=11).font = black_font
                                            # wb_sheet.cell(row=RIGA_INIZIALE, column=11).fill = opxl.PatternFill(start_color='FFFF0000', end_color='FFFF0000', fill_type='solid')
                                            # print("cambia colore cella in verde")
                                            # cambia colore alla cella in verde perchè è stata aggiunta una qnt

                                        elif float(row_nc[10].replace(",", ".")) < float(row_vc[10].replace(",", ".")):
                                            wb_sheet.cell(row=RIGA_INIZIALE, column=11).fill = red_background
                                            wb_sheet.cell(row=RIGA_INIZIALE, column=11).font = black_font
                                            # wb_sheet.cell(row=RIGA_INIZIALE, column=11).fill = opxl.PatternFill(start_color='FFFF0000', end_color='FFFF0000', fill_type='solid')
                                            # print("cambia colore cella in rosso")

                                    if row_nc[1] != row_vc[1]:
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=2).fill = yellow_background
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=2).font = black_font

                                    if row_nc[2] != row_vc[2]:
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=3).fill = yellow_background
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=3).font = black_font

                                    if row_nc[3] != row_vc[3]:
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=4).fill = yellow_background
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=4).font = black_font

                                    if row_nc[4] != row_vc[4]:
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=5).fill = yellow_background
                                        wb_sheet.cell(row=RIGA_INIZIALE, column=5).font = black_font

                                    RIGA_INIZIALE = RIGA_INIZIALE + 1
                                    flag_trovato = 1
                                    break
                                elif ((row_nc[0] == row_vc[0]) and (row_nc[1] == row_vc[1]) and (
                                        row_nc[2] == row_vc[2]) and (row_nc[3] == row_vc[3]) and
                                      (row_nc[4] == row_vc[4]) and (row_nc[9] == row_vc[9]) and (
                                              row_nc[10] == row_vc[10]) and (row_nc[15] == row_vc[15])):
                                    flag_trovato = 1
                                    break

                    if not (flag_trovato):
                        # se arrivi qui non hai trovato una corrispondenza allora scrivi la riga e colora verde
                        wb_sheet.cell(row=RIGA_INIZIALE, column=1).value = row_nc[0]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=2).value = row_nc[1]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=3).value = row_nc[2]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=4).value = row_nc[3]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=5).value = row_nc[4]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=6).value = row_nc[5]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=7).value = row_nc[6]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=8).value = row_nc[7]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=9).value = row_nc[8]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).value = row_nc[9]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).value = row_nc[10]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=12).value = row_nc[11]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=13).value = row_nc[12]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=14).value = row_nc[13]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=15).value = row_nc[14]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=16).value = row_nc[15]

                        wb_sheet.cell(row=RIGA_INIZIALE, column=1).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=2).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=3).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=4).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=5).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=6).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=7).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=8).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=9).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=12).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=13).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=14).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=15).fill = green_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=16).fill = green_background

                        wb_sheet.cell(row=RIGA_INIZIALE, column=1).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=2).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=3).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=4).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=5).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=6).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=7).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=8).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=9).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=12).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=13).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=14).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=15).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=16).font = black_font

                        RIGA_INIZIALE = RIGA_INIZIALE + 1
                        # print("cambia colore di tutte le celle in verde")

            flag_trovato = 0

            for row_vc in vecchia_commessa:
                if row_vc[15] != '':
                    for row_nc in new_rows_by_key.get(tuple(row_vc[:5]) + (row_vc[15],), ()):
                        if row_nc[15] != '':
                                if ((row_nc[0] == row_vc[0]) and (row_nc[1] == row_vc[1]) and (
                                        row_nc[2] == row_vc[2]) and
                                        (row_nc[3] == row_vc[3]) and (row_nc[4] == row_vc[4]) and (
                                                row_nc[15] == row_vc[15])):
                                    flag_trovato = 1
                                    break

                    if not (flag_trovato):
                        # se arrivi qui non hai trovato una corrispondenza allora scrivi la riga e colora rosso
                        wb_sheet.cell(row=RIGA_INIZIALE, column=1).value = row_vc[0]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=2).value = row_vc[1]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=3).value = row_vc[2]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=4).value = row_vc[3]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=5).value = row_vc[4]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=6).value = row_vc[5]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=7).value = row_vc[6]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=8).value = row_vc[7]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=9).value = row_vc[8]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).value = row_vc[9]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).value = row_vc[10]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=12).value = row_vc[11]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=13).value = row_vc[12]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=14).value = row_vc[13]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=15).value = row_vc[14]
                        wb_sheet.cell(row=RIGA_INIZIALE, column=16).value = row_vc[15]

                        wb_sheet.cell(row=RIGA_INIZIALE, column=1).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=2).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=3).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=4).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=5).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=6).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=7).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=8).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=9).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=12).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=13).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=14).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=15).fill = red_background
                        wb_sheet.cell(row=RIGA_INIZIALE, column=16).fill = red_background

                        wb_sheet.cell(row=RIGA_INIZIALE, column=1).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=2).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=3).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=4).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=5).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=6).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=7).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=8).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=9).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=10).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=11).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=12).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=13).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=14).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=15).font = black_font
                        wb_sheet.cell(row=RIGA_INIZIALE, column=16).font = black_font

                        RIGA_INIZIALE = RIGA_INIZIALE + 1
                        # print("cambia colore di tutte le celle in rosso")
                flag_trovato = 0

            save_workbook_atomic(wb, fname_3)

            RIGA_INIZIALE = 4
            if (wb_sheet.cell(row=RIGA_INIZIALE, column=1).value == None) and \
                    (wb_sheet.cell(row=RIGA_INIZIALE, column=2).value == None) and \
                    (wb_sheet.cell(row=RIGA_INIZIALE, column=3).value == None) and \
                    (wb_sheet.cell(row=RIGA_INIZIALE, column=4).value == None) and \
                    (wb_sheet.cell(row=RIGA_INIZIALE, column=5).value == None) and \
                    (wb_sheet.cell(row=RIGA_INIZIALE, column=6).value == None) and \
                    (wb_sheet.cell(row=RIGA_INIZIALE, column=7).value == None) and \
                    (wb_sheet.cell(row=RIGA_INIZIALE, column=8).value == None) and \
                    (wb_sheet.cell(row=RIGA_INIZIALE, column=9).value == None) and \
                    (wb_sheet.cell(row=RIGA_INIZIALE, column=10).value == None) and \
                    (wb_sheet.cell(row=RIGA_INIZIALE, column=11).value == None) and \
                    (wb_sheet.cell(row=RIGA_INIZIALE, column=12).value == None) and \
                    (wb_sheet.cell(row=RIGA_INIZIALE, column=13).value == None) and \
                    (wb_sheet.cell(row=RIGA_INIZIALE, column=14).value == None) and \
                    (wb_sheet.cell(row=RIGA_INIZIALE, column=15).value == None) and \
                    (wb_sheet.cell(row=RIGA_INIZIALE, column=16).value == None):
                flag_eliminazione = 1

            if flag_eliminazione == 1:
                sheet_list = wb.sheetnames
                last_sheet = sheet_list[-1:]
                last_sheet_name = last_sheet[0]


                if len(sheet_list) < 2 or (sheet_list[0] == '0' and sheet_list[1] == num_version_storico):
                    os.remove(fname_3)
                else:
                    wb.remove(wb[last_sheet_name])
                    save_workbook_atomic(wb, fname_3)
            if flag_eliminazione == 0:

                copyfile('CCS_Distinta articoli Posizioni.xlsx',
                         kit+'\\STORICO_DISTINTE\\CCS_Distinta articoli Posizioni_' +kit+"_"+str(int(num_version_storico)+1) + '.xlsx')

            print("completato!")
            # wb.create_sheet(str(int(last_sheet)+1))
            # wb.save(fname_3)
            # print(last_sheet)
        else:
            copyfile(kit + '\\CCS_Distinta articoli Posizioni_' + kit + '.xlsx',
                     kit + '\\STORICO_DISTINTE\\CCS_Distinta articoli Posizioni_' + kit + '_1.xlsx')
            print("Non sono presenti file nella cartella STORICO_DISTINTE")



