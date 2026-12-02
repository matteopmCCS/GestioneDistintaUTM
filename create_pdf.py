from utility import *
from fpdf import *


def create_pdf(fname, *, include_rows_without_page=False):

    #fname = 'COMPOSIZIONE_DISTINTE\\N153_Distinta_Articoli_Posizioni_elettrom.xlsx'

    excel_structure_commessa = get_structure_from_xlsx(fname)
    table = excel_structure_commessa
    #header = ['Pag.','Nome (SEF)','Funzione','Luogo','Cod. Articolo','Descrizione','Tipo','N° ordine','Marca',
    #          'Q.tà','Lung.','Motore','Type','Q.tà eff','Obsoleto','Kit']

    header = excel_structure_commessa[:][2]
    pdf = FPDF(orientation='L', format='A3', unit='mm')

    pdf.add_page() #primo foglio

    pdf.set_font('Arial', '', 7)

    epw = pdf.w - 2 * pdf.l_margin #larghezza tabella (senza bordi)

    col_width = epw / 15
    data = excel_structure_commessa

    th = pdf.font_size

    pdf.ln(2 * th)

    pdf.cell(epw, 0.0, 'Nome progetto:' + excel_structure_commessa[0][5], align='C')
    pdf.cell(col_width, 2 * th, '1')

    #pdf.set_margins(left=2.5, top=0.5, right=-0.5)
    count = 0
    #header - prima riga
    for h in header:
        if count == 0:
            col_width = epw / 39  # larghezza colonna Pag
        if count == 1:
            col_width = epw / 20  # colonna Nome
        if count == 2:
            col_width = epw / 34  # colonna Funzione
        if count == 3:
            col_width = epw / 34  # colonna Luogo
        if count == 4:
            col_width = epw / 15  # colonna Cod art
        if count == 5:
            col_width = epw / 4  # colonna Descrizione
        if count == 6:
            col_width = epw / 7  # colonna Tipo
        if count == 7:
            col_width = epw / 8  # colonna N.ordine
        if count == 8:
            col_width = epw / 13  # colonna Marca
        if count == 9:
            col_width = epw / 40  # colonna q.ta
        if count == 10:
            col_width = epw / 27  # colonna lungh
        if count == 11:
            col_width = epw / 26  # colonna Motore
        if count == 12:
            col_width = epw / 26  # colonna Type
        if count == 13:
            col_width = epw / 26  # colonna q.ta eff
        if count == 14:
            col_width = epw / 28  # colonna obsoleto
        if count == 15:
            col_width = epw / 23  # colonna kit
        count +=1
        pdf.cell(col_width, 2 * th, h, border=1)
    pdf.ln(2 * th)
    #fpdf.set_margins(left: float, top: float, right: float = -1)

    count = 0
    count_1 = 0
    count_page = 1
    for row_index, row in enumerate(data):
        count = 0
        if row[0] != '' or (include_rows_without_page and row_index >= 3):
            for datum in row:
                if count == 0:
                    col_width = epw / 39 #larghezza colonna Pag
                if count == 1:
                    col_width = epw / 20 #colonna Nome
                if count == 2:
                    col_width = epw / 34 #colonna Funzione
                if count == 3:
                    col_width = epw / 34 #colonna Luogo
                if count == 4:
                    col_width = epw / 15 #colonna Cod art
                if count == 5:
                    col_width = epw / 5 #colonna Descrizione
                if count == 6:
                    col_width = epw / 8 #colonna Tipo
                if count == 7:
                    col_width = epw / 10 #colonna N.ordine
                if count == 8:
                    col_width = epw / 13 #colonna Marca
                if count == 9:
                    col_width = epw / 40 #colonna q.ta
                if count == 10:
                    col_width = epw / 27 #colonna lungh
                if count == 11:
                    col_width = epw / 26 #colonna Motore
                if count == 12:
                    col_width = epw / 26 #colonna Type
                if count == 13:
                    col_width = epw / 26 #colonna q.ta eff
                if count == 14:
                    col_width = epw / 28 #colonna obsoleto
                if count == 15:
                    col_width = epw / 23 #colonna kit

                pdf.cell(col_width, 2 * th,datum, border=1)
                count = count + 1
            count_1 = count_1 + 1
            if count_1 == 34:
                count_page = count_page + 1
                pdf.add_page()

                pdf.cell(epw, 0.0, 'Nome progetto:' + excel_structure_commessa[0][5], align='C')

                pdf.cell(col_width, 2 * th, str(count_page))

                count_1 = 0
            pdf.ln(2 * th)
    pdf.output(fname[:-4] + 'pdf', 'F')
