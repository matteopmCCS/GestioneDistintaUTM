"""Verifiche di recupero con file temporanei e guasti simulati."""
from contextlib import redirect_stdout
from io import StringIO
from unittest.mock import patch

from openpyxl import load_workbook

import test_modifiche_distinta as fixtures
from main import run_pipeline


class RecuperoTest(fixtures.DistintaFixture):
    def edit(self, rows, cell, value):
        fixtures.write_source(self.source, rows)
        book = load_workbook(self.source)
        book.active[cell].value = value
        book.save(self.source)
        book.close()
        with redirect_stdout(StringIO()):
            run_pipeline(self.source, template_directory=self.templates)

    def test_kit_non_riconosciuto(self):
        for value in (None, "Kitt"):
            with self.assertRaisesRegex(ValueError, "Kit"):
                self.edit([fixtures.make_row(1)], "R3", value)
            self.assertFalse((self.job / "Disegno").exists())
            self.assertFalse((self.job / "COMPOSIZIONE_DISTINTE").exists())

    def test_data_assente(self):
        rows = [fixtures.make_row(1), fixtures.make_row(2, "K1")]
        self.process(rows)
        self.edit(rows, "F2", None)
        for kit in (None, "K1"):
            self.assertFalse(self.report(kit).exists())
        self.assertIn("Nessuna modifica rilevata", self.log())

    def test_quantita_malformata(self):
        rows = [fixtures.make_row(i, "K1" if i % 2 else None) for i in range(6)]
        for row, qty in zip(rows, ["1_", "1__", "_1", "1,00", "1.0", 1]):
            row[9] = qty
        self.process(rows)
        path = self.job / "COMPOSIZIONE_DISTINTE/A21_Distinta articoli_errori.xlsx"
        book = load_workbook(path)
        try:
            self.assertEqual([c.value for c in book.active["J"][3:]], ["1_", "1__", "_1"])
        finally:
            book.close()

    def test_giallo_solo_sul_codice(self):
        rows = [fixtures.make_row(1), fixtures.make_row(2, "K1")]
        for row in rows:
            row[4] = row[0]
        self.process(rows)
        for row in rows:
            row[3] = "M18"
        self.process(rows)
        for kit in (None, "K1"):
            book = load_workbook(self.report(kit))
            try:
                yellow = [c.coordinate for line in book.active.iter_rows(min_row=4)
                          for c in line if c.fill.fgColor.rgb[-6:] == "FFFF99"]
                self.assertEqual(yellow, ["E4", "E5"])
            finally:
                book.close()

    def test_duplicati_dopo_modifica(self):
        first = fixtures.make_row(1)
        second = first.copy()
        second[3] = "M18"
        self.process([first, second])
        self.process([second, second])
        self.assertIn("Riga Excel 4 | D (Luogo)", self.log())
        self.process([first, second])
        self.assertEqual(self.log().count("Riga Excel 4 | D (Luogo)"), 2)

    def test_report_cancellato(self):
        template = self.templates / fixtures.REPORT_TEMPLATE_PATH.name
        book = load_workbook(template)
        book["1"]["A4"] = "Dati di esempio"
        book.save(template)
        book.close()
        rows = [fixtures.make_row(1), fixtures.make_row(2, "K1")]
        self.process(rows)
        for version in (1, 2):
            for row in rows:
                row[5] = f"Descrizione {version}"
            self.process(rows)
        for kit in (None, "K1"):
            self.report(kit).unlink()
        self.process(rows)
        for kit in (None, "K1"):
            book = load_workbook(self.report(kit))
            try:
                self.assertEqual(book.sheetnames, ["0", "1", "2"])
                self.assertEqual(book["0"]["A1"].value, "Base")
                self.assertEqual(book["1"]["F4"].value, "Descrizione 1 (Componente)")
                self.assertEqual(book.active["F4"].value, "Descrizione 2 (Descrizione 1)")
            finally:
                book.close()

    def test_storico_bloccato(self):
        rows = [fixtures.make_row(1), fixtures.make_row(2, "K1")]
        self.process(rows)
        for row, module, kit in zip(rows, ["controllo_commessa", "controllo_commessa_kit"], [None, "K1"]):
            row[5] = "Nuova"
            with patch(module + ".save_history_version", side_effect=PermissionError("bloccato")):
                with self.assertRaises(PermissionError):
                    self.process(rows)
            self.process(rows)
            book = load_workbook(self.report(kit))
            try:
                self.assertEqual(book.sheetnames, ["0", "1"])
                self.assertEqual(book.active["F4"].value, "Nuova (Componente)")
            finally:
                book.close()

    def test_report_bloccato_e_nuova_modifica(self):
        rows = [fixtures.make_row(1), fixtures.make_row(2, "K1")]
        self.process(rows)
        for row, kit in zip(rows, [None, "K1"]):
            row[5] = "Intermedia"
            with patch("report_modifiche.save_workbook_atomic", side_effect=PermissionError("bloccato")):
                with self.assertRaises(PermissionError):
                    self.process(rows)
            row[5] = "Ultima"
            self.process(rows)
            book = load_workbook(self.report(kit))
            try:
                self.assertEqual(book.sheetnames, ["0", "1", "2"])
                self.assertEqual(book["1"]["F4"].value, "Intermedia (Componente)")
                self.assertEqual(book.active["F4"].value, "Ultima (Intermedia)")
            finally:
                book.close()

    def test_foglio_precedente_senza_storico(self):
        row = fixtures.make_row(1)
        self.process([row])
        row[5] = "Nuova"
        self.process([row])
        history = self.job / "STORICO_DISTINTE_MACCHINA/Distinta articoli A21_1.xlsx"
        history.unlink()
        row[5] = "Diversa"
        with self.assertRaisesRegex(ValueError, "non corrisponde"):
            self.process([row])
        self.assertFalse(history.exists())
        row[5] = "Nuova"
        self.process([row])
        self.assertTrue(history.exists())

    def test_kit_formato_storico(self):
        rows = [fixtures.make_row(1), fixtures.make_row(2, "K1")]
        for row in rows:
            row[15:] = [row[17]]
        with patch.object(fixtures, "HEADERS", fixtures.HEADERS[:15] + ("Kit",)):
            self.process(rows)
            for row in rows:
                row[5] = "Nuova"
            self.process(rows)
        for kit in (None, "K1"):
            book = load_workbook(self.report(kit))
            try:
                self.assertEqual(book.active["F4"].value, "Nuova (Componente)")
            finally:
                book.close()

    def test_recupero_parziale_e_storico_incompleto(self):
        row = fixtures.make_row(1)
        self.process([row])
        for version in (1, 2, 3):
            row[5] = f"Descrizione {version}"
            self.process([row])
        path = self.report()
        book = load_workbook(path)
        del book["2"]
        book["1"]["A1"] = "Nota manuale"
        book.save(path)
        book.close()
        self.process([row])
        book = load_workbook(path)
        try:
            self.assertEqual(book["1"]["A1"].value, "Nota manuale")
            self.assertEqual(book["2"]["F4"].value, "Descrizione 2 (Descrizione 1)")
            self.assertEqual(book.active.title, "3")
        finally:
            book.close()
        path.unlink()
        (self.job / "STORICO_DISTINTE_MACCHINA/Distinta articoli A21_2.xlsx").unlink()
        with self.assertRaisesRegex(ValueError, "Storico incompleto"):
            self.process([row])
        self.assertFalse(path.exists())
