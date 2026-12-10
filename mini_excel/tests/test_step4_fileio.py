"""Tests automatisés de l'étape 4 : CSV, traduction XLSX et export/import Excel.

Compatible avec pytest et python3 -m unittest.
"""

from __future__ import annotations

from datetime import date
import importlib.util
from pathlib import Path
import tempfile
import unittest

from mini_excel.core.workbook import Workbook
from mini_excel.fileio.csv_handler import (
    CsvOptions,
    detect_csv_delimiter,
    export_sheet_to_csv,
    import_csv_to_workbook,
)
from mini_excel.fileio.export_xlsx import export_workbook_to_xlsx
from mini_excel.fileio.import_xlsx import import_xlsx_to_workbook
from mini_excel.fileio.xlsx_helpers import (
    excel_formula_to_mini,
    excel_numfmt_to_mini,
    mini_formula_to_excel,
    mini_numfmt_to_excel,
)

HAS_OPENPYXL = importlib.util.find_spec("openpyxl") is not None


class TestCsvImportExport(unittest.TestCase):
    def test_detect_delimiter(self) -> None:
        self.assertEqual(detect_csv_delimiter("Nom;Ville;Score\nAlice;Paris;12"), ";")
        self.assertEqual(detect_csv_delimiter("Name,City,Score\nBob,Lyon,15"), ",")
        self.assertEqual(detect_csv_delimiter("A\tB\tC\n1\t2\t3"), "\t")

    def test_csv_roundtrip_quotes_newlines_dates_and_cp1252(self) -> None:
        wb = Workbook("Données")
        wb.set_cell_input(0, 0, "Client")
        wb.set_cell_input(0, 1, "Commentaire")
        wb.set_cell_input(0, 2, "Montant")
        wb.set_cell_input(0, 3, "Date")
        wb.set_cell_input(1, 0, 'Société "Alpha"; Nord')
        wb.set_cell_input(1, 1, "Ligne 1\nLigne 2")
        wb.set_cell_input(1, 2, 125.5)
        wb.set_cell_input(1, 3, "10/12/2026")
        wb.set_cell_input(2, 2, "=C2*2")

        with tempfile.TemporaryDirectory() as tmp_dir:
            csv_path = Path(tmp_dir) / "export_fr.csv"
            opts = CsvOptions(delimiter=";", encoding="cp1252", export_formulas=False)
            export_sheet_to_csv(wb.active_sheet, csv_path, opts)

            reopened, _ = import_csv_to_workbook(csv_path)
            ws = reopened.active_sheet
            self.assertEqual(ws.get_display_text(1, 0), 'Société "Alpha"; Nord')
            self.assertEqual(ws.get_display_text(1, 1), "Ligne 1\nLigne 2")
            self.assertEqual(ws.get_cell(1, 2).raw_value, 125.5)
            self.assertEqual(ws.get_cell(1, 3).raw_value, date(2026, 12, 10))
            self.assertEqual(ws.get_cell(2, 2).raw_value, 251)

            # Export avec formules brutes
            csv_formulas = Path(tmp_dir) / "export_formulas.csv"
            export_sheet_to_csv(
                wb.active_sheet,
                csv_formulas,
                CsvOptions(delimiter=",", encoding="utf-8-sig", export_formulas=True),
            )
            reopened_f, _ = import_csv_to_workbook(csv_formulas)
            self.assertEqual(reopened_f.active_sheet.get_edit_text(2, 2), "=C2*2")
            self.assertEqual(reopened_f.active_sheet.get_cell(2, 2).value, 251)


class TestXlsxTranslationHelpers(unittest.TestCase):
    def test_excel_formula_to_mini_preserves_strings_and_warns_unknown(self) -> None:
        converted, warnings = excel_formula_to_mini(
            '=IF(A2>100,"Paris, France",SUM(B2:B5))'
        )
        self.assertEqual(converted, '=IF(A2>100;"Paris, France";SUM(B2:B5))')
        self.assertEqual(warnings, [])

        conv2, warns2 = excel_formula_to_mini("=_xlfn.CONCAT(A1,B1)")
        self.assertEqual(conv2, "=CONCAT(A1;B1)")
        self.assertEqual(warns2, [])

        _, warns_unsupported = excel_formula_to_mini("=VLOOKUP(A1,B1:C5,2,FALSE)")
        self.assertTrue(any("VLOOKUP" in w for w in warns_unsupported))

    def test_mini_formula_to_excel_translates_functions_and_decimals(self) -> None:
        self.assertEqual(
            mini_formula_to_excel('=SOMME.SI(A2:A20;"Paris";B2:B20)'),
            '=SUMIF(A2:A20,"Paris",B2:B20)',
        )
        self.assertEqual(
            mini_formula_to_excel("=ARRONDI(3,1415; 2)"),
            "=ROUND(3.1415, 2)",
        )
        self.assertEqual(
            mini_formula_to_excel('=SI(A1>0;VRAI;FAUX)'),
            "=IF(A1>0,TRUE,FALSE)",
        )

    def test_number_format_translation(self) -> None:
        self.assertEqual(excel_numfmt_to_mini('#,##0.00 "€"'), "currency_eur")
        self.assertEqual(excel_numfmt_to_mini("0.00%"), "percent_2")
        self.assertEqual(excel_numfmt_to_mini("dd/mm/yyyy"), "date_fr")
        self.assertEqual(mini_numfmt_to_excel("currency_eur"), '#,##0.00 "€"')
        self.assertEqual(mini_numfmt_to_excel("date_iso"), "yyyy-mm-dd")


@unittest.skipUnless(HAS_OPENPYXL, "openpyxl non installé dans cet environnement")
class TestOpenPyxlRoundtrip(unittest.TestCase):
    def test_export_and_import_xlsx_preserves_data_formulas_and_styles(self) -> None:
        wb = Workbook("Ventes")
        wb.set_cell_input(0, 0, "Ville")
        wb.set_cell_input(0, 1, "CA")
        wb.set_cell_input(1, 0, "Paris")
        wb.set_cell_input(1, 1, 1500.75)
        wb.set_cell_input(2, 0, "Lyon")
        wb.set_cell_input(2, 1, 850.25)
        wb.set_cell_input(3, 1, '=SOMME.SI(A2:A3;"Paris";B2:B3)')
        wb.apply_style([(0, 0), (0, 1)], bold=True, bg_color="#1e293b", text_color="#ffffff")
        wb.apply_number_format([(1, 1), (2, 1), (3, 1)], "currency_eur")

        with tempfile.TemporaryDirectory() as tmp_dir:
            xlsx_path = Path(tmp_dir) / "ventes.xlsx"
            out_path, exp_warnings = export_workbook_to_xlsx(wb, xlsx_path)
            self.assertTrue(out_path.exists())
            self.assertEqual(exp_warnings, [])

            reopened, imp_warnings = import_xlsx_to_workbook(out_path)
            ws = reopened.active_sheet
            self.assertEqual(ws.name, "Ventes")
            self.assertEqual(ws.get_display_text(1, 0), "Paris")
            self.assertEqual(ws.get_cell(3, 1).value, 1500.75)
            self.assertTrue(ws.get_cell(0, 0).style.get("bold"))
            self.assertEqual(ws.get_cell(1, 1).number_format, "currency_eur")
            self.assertEqual(imp_warnings, [])


if __name__ == "__main__":
    unittest.main()
