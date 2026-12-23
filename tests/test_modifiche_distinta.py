"""Verifiche di regressione su distinte macchina e kit da A a R."""

from contextlib import redirect_stdout
import csv
from io import StringIO
from locale import getencoding
from pathlib import Path
import tempfile
import unittest

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

from main import run_pipeline
from template_paths import REPORT_TEMPLATE_PATH, TEMPLATE_PATH

HEADERS = (
    "Pag.", "Nome (SEF)", "Funzione", "Luogo", "Cod. articolo", "Descrizione",
    "Tipo", "N°Ordine", "Marca", "Qtà", "Lungh.mt", "Motore", "Type",
    "Qtà effettiva", "Obsoleto", "Designazione 2", "Designazione 3", "Kit",
)
NEW_VALUES = (
    "9000", "1000AZ9", "NUOVA", "M99", "74000000", "Descrizione nuova",
    "Tipo nuovo", "Ordine nuovo", "Marca nuova", 3, "2,75", "Motore nuovo",
    "Type nuovo", 2, "X", "Designazione II", "Designazione III", "K2",
)


def make_row(index, kit=None):
    page = str(1000 + index)
    return [
        page, page + "AZ1", "GEN", "M16", str(73000000 + index), "Componente",
        "Tipo", "Ordine", "Marca", 1, "1,5", "Motore", "Type", 1, None,
        "Disegno", "Standard", kit,
    ]


def write_source(path, rows):
    book = Workbook()
    sheet = book.active
    sheet["F1"], sheet["F2"] = "A21", "18/12/2026"
    sheet.append(HEADERS)
    for row in rows:
        sheet.append(row)
    book.save(path)
    book.close()


def read_navision(path):
    data = path.read_bytes()
    try:
        content = data.decode("utf-8")
    except UnicodeDecodeError:
        content = data.decode(getencoding())
    return list(csv.reader(StringIO(content), delimiter=";"))


class DistintaFixture(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        root = Path(temporary.name)
        self.job = root / "A21"
        self.job.mkdir()
        self.source = self.job / "Distinta articoli A21.xlsx"
        self.templates = root / "Modelli"
        self.templates.mkdir()
        book = Workbook()
        book.save(self.templates / TEMPLATE_PATH.name)
        book.active.title = "0"
        book.active["A1"] = "Base"
        book.create_sheet("1")["A1"] = "Modello"
        book.save(self.templates / REPORT_TEMPLATE_PATH.name)
        book.close()

    def process(self, rows):
        write_source(self.source, rows)
        with redirect_stdout(StringIO()):
            run_pipeline(self.source, template_directory=self.templates)

    def report(self, kit=None):
        if kit is None:
            return self.job / "MODIFICHE_DISTINTA.xlsx"
        return self.job / kit / f"MODIFICHE_DISTINTA_{kit}.xlsx"

    def log(self):
        return (self.job / "LogModifiche.log").read_text(encoding="utf-8")


class ModificheDistintaTest(DistintaFixture):
    def test_designazione_maggioranza_assoluta_macchina_e_kit(self):
        errors = self.job / "COMPOSIZIONE_DISTINTE/A21_Distinta articoli_errori.xlsx"
        for standard, altri, attesi in (
            (5, ["A", "A", "B"], 3),
            (5, ["A"] * 4, 4),
            (3, ["A", "A", "B"], 0),
            (3, ["A", "A", "B", "B"], 0),
            (5, ["A", "B"], 2),
            (5, ["A"], 1),
            (5, [], 0),
            (0, [], 0),
        ):
            with self.subTest(standard=standard, altri=altri):
                rows = []
                for i, value in enumerate(["Standard"] * standard + altri + [None, "  "]):
                    row = make_row(i, "K1" if i % 2 else None)
                    row[16] = value
                    rows.append(row)
                self.process(rows)
                if not attesi:
                    self.assertFalse(errors.exists())
                    continue
                book = load_workbook(errors, read_only=True)
                try:
                    actual = list(book.active.iter_rows(min_row=4, max_col=18, values_only=True))
                    self.assertEqual(actual, [tuple(r) for r in rows[standard:standard + attesi]])
                finally:
                    book.close()

    def test_aggiunte_verdi_da_a_a_r(self):
        base = [make_row(1), make_row(2, "BV.36")]
        self.process(base)
        added = [make_row(3), make_row(4, "BV.36")]
        for row in added:
            row[10:13] = [None] * 3
            row[14:17] = [None] * 3
        self.process(base + added)
        for kit in (None, "BV.36"):
            with self.subTest(kit=kit):
                book = load_workbook(self.report(kit))
                try:
                    sheet = book["1"]
                    self.assertIsNone(sheet["K4"].value)
                    self.assertEqual(sheet["R4"].value, kit)
                    for cell in sheet[4][:18]:
                        self.assertEqual(cell.fill.patternType, "solid", cell.coordinate)
                        self.assertEqual(cell.fill.fgColor.rgb[-6:], "8FBC8F", cell.coordinate)
                    self.assertIsNone(sheet["S4"].fill.patternType)
                finally:
                    book.close()

    def test_rimozioni_rosse_da_a_a_r_senza_residui(self):
        rows = [make_row(i, kit) for i, kit in enumerate((None, None, "BV.36", "BV.36"))]
        for row in rows:
            row[1] = row[0] + "RN21"
            row[10:13] = [None] * 3
            row[14:17] = [None] * 3
        self.process(rows)
        # Una rimozione e un cambio di luogo a parità di codice per gruppo.
        remaining = [rows[1], rows[3]]
        for row in remaining:
            row[3] = "M18"
        self.process(remaining)
        for row in remaining:
            row[9] = 0
        self.process(remaining)
        for kit in (None, "BV.36"):
            with self.subTest(kit=kit):
                book = load_workbook(self.report(kit))
                try:
                    first, second = book["1"], book["2"]
                    for cell in first[4][:18]:
                        expected = "FFFF99" if cell.column == 5 else "8FBC8F"
                        self.assertEqual(cell.fill.fgColor.rgb[-6:], expected, cell.coordinate)
                    for number in (5, 6):
                        self.assertIsNone(first[f"K{number}"].value)
                        for cell in first[number][:18]:
                            self.assertEqual(cell.fill.patternType, "solid", cell.coordinate)
                            expected = "FFFF99" if cell.coordinate == "E6" else "FF0000"
                            self.assertEqual(cell.fill.fgColor.rgb[-6:], expected, cell.coordinate)
                        self.assertIsNone(first[f"S{number}"].fill.patternType)
                    for line in second.iter_rows(min_row=4, max_row=6, max_col=18):
                        for cell in line:
                            if cell.coordinate == "J4":
                                self.assertEqual(cell.fill.fgColor.rgb[-6:], "FF0000")
                            else:
                                self.assertIsNone(cell.fill.patternType, cell.coordinate)
                finally:
                    book.close()

    def test_tutte_le_colonne(self):
        old_rows, new_rows = [], []
        for offset, kit in ((0, None), (30, "K1")):
            for column, value in enumerate(NEW_VALUES):
                row = make_row(offset + column, kit)
                old_rows.append(row)
                changed = row.copy()
                changed[column] = "K3" if column == 17 and kit else value
                if column == 1:
                    changed[column] = row[0] + "AZ9"
                new_rows.append(changed)

        self.process(old_rows)
        self.process(new_rows)
        log = self.log()
        for column, header in enumerate(HEADERS):
            with self.subTest(colonna=header):
                self.assertEqual(log.count(f" | {get_column_letter(column + 1)} ({header}):"), 2)
        for group, offset in ((None, 0), ("K1", 30)):
            with self.subTest(kit=group):
                book = load_workbook(self.report(group))
                try:
                    self.assertEqual(book.sheetnames, ["0", "1"])
                    self.assertEqual(book["0"]["A1"].value, "Base")
                    self.assertEqual(book["1"]["A1"].value, "Modello")
                    report_rows = list(book["1"].iter_rows(min_row=4, max_col=18, values_only=True))
                    for column in range(17):
                        changed = new_rows[(18 if group else 0) + column]
                        with self.subTest(colonna=HEADERS[column]):
                            self.assertTrue(any(
                                row[1] == changed[1] and str(changed[column]) in str(row[column])
                                for row in report_rows
                            ), (offset, column, changed[column]))
                finally:
                    book.close()
        self.process(new_rows)
        self.assertIn("Nessuna modifica rilevata", self.log())
        self.assertEqual(len(list((self.job / "STORICO").glob("*.xlsx"))), 2)

    def test_quantita_e_lunghezze_non_numeriche(self):
        rows = [make_row(1), make_row(2, "K1")]
        self.process(rows)
        changed = [row.copy() for row in rows]
        for row in changed:
            row[9] = None
            row[10] = "non numerica"
        self.process(changed)
        log = self.log()
        self.assertEqual(log.count("J (Qtà): 1 → (vuoto)"), 2)
        self.assertEqual(log.count("K (Lungh.mt): '1,5' → 'non numerica'"), 2)
        errors = self.job / "COMPOSIZIONE_DISTINTE/A21_Distinta articoli_errori.xlsx"
        book = load_workbook(errors, read_only=True)
        try:
            self.assertEqual([book.active["B4"].value, book.active["B5"].value], [row[1] for row in rows])
        finally:
            book.close()

    def test_colori_per_aumenti_riduzioni_e_campi_svuotati(self):
        rows = [make_row(number, kit) for kit, number in ((None, 1), (None, 2), ("K1", 3), ("K1", 4))]
        self.process(rows)
        changed = [row.copy() for row in rows]
        for index, row in enumerate(changed):
            row[9], row[10] = (2, "2,5") if index % 2 == 0 else (0, "0,5")
            row[15] = None
        self.process(changed)
        for kit in (None, "K1"):
            book = load_workbook(self.report(kit))
            try:
                sheet = book["1"]
                for column in ("J", "K"):
                    self.assertEqual(sheet[f"{column}4"].fill.fgColor.rgb[-6:], "8FBC8F")
                    self.assertEqual(sheet[f"{column}5"].fill.fgColor.rgb[-6:], "FF0000")
                self.assertEqual(sheet["P4"].value, " (Disegno)")
                self.assertEqual(sheet["P4"].fill.fgColor.rgb[-6:], "FFFF99")
            finally:
                book.close()

    def test_spostamento_tubazioni_tra_macchina_e_kit(self):
        machine, kit = make_row(1), make_row(2, "K1")
        for row in (machine, kit):
            row[1] = row[0] + "RN1"
        self.process([machine, kit])
        moved_machine, moved_kit = machine.copy(), kit.copy()
        moved_machine[17], moved_kit[17] = "K1", "K2"
        self.process([moved_machine, moved_kit])
        for path, expected in ((self.job, None), (self.job / "K1", machine), (self.job / "K2", kit)):
            with self.subTest(cartella=path.name):
                workbook = path / "COMPOSIZIONE_DISTINTE/tubazioni e raccorderia.xlsx"
                csv_path = path / "NAVISION/tubazioni e raccorderia.csv"
                if expected is None:
                    for export in (workbook, csv_path, workbook.with_suffix(".pdf")):
                        self.assertFalse(export.exists())
                else:
                    self.assertTrue(workbook.with_suffix(".pdf").exists())
                    book = load_workbook(workbook, read_only=True)
                    try:
                        self.assertEqual(book.active["B4"].value, expected[1])
                    finally:
                        book.close()
                    self.assertEqual(read_navision(csv_path)[1][1], expected[4])

    def test_righe_con_stessa_posizione_e_riordino(self):
        for kit in (None, "K1"):
            with self.subTest(kit=kit):
                first = make_row(1, kit)
                second = first.copy()
                second[5] = "Descrizione distinta"
                self.process([first, second])
                changed = first.copy()
                changed[5] = "Descrizione modificata"
                self.process([second, changed])
                report = self.report(kit)
                book = load_workbook(report)
                try:
                    sheet = book["1"]
                    self.assertEqual(sheet["F4"].value, "Descrizione modificata (Componente)")
                    self.assertIsNone(sheet["B5"].value)
                finally:
                    book.close()
                previous = report.read_bytes()
                self.process([changed, second])
                self.assertEqual(report.read_bytes(), previous)

    def test_sparizione_luogo_e_ultimo_articolo_kit(self):
        machine = make_row(1)
        kit = make_row(2, "K1")
        self.process([machine, kit])
        self.assertTrue((self.job / "NAVISION" / "A21_M16.csv").exists())
        self.assertTrue((self.job / "K1/NAVISION/K1_M16.csv").exists())
        moved = machine.copy()
        moved[3] = "M18"
        self.process([moved])
        self.assertFalse((self.job / "NAVISION" / "A21_M16.csv").exists())
        self.assertFalse((self.job / "COMPOSIZIONE_DISTINTE/A21_Distinta articoli_M16.pdf").exists())
        self.assertFalse((self.job / "K1/NAVISION/K1_M16.csv").exists())
        self.assertTrue(self.report("K1").exists())
        self.assertTrue((self.job / "K1/STORICO_DISTINTE_KIT/Distinta articoli A21_1.xlsx").exists())
        self.assertIn("RIGA RIMOSSA", self.log())
        self.assertEqual(len(read_navision(self.job / "NAVISION/A21_M18.csv")), 2)
