"""Tests automatisés de l'étape 1 (socle métier et format natif .mxl).

Compatible avec pytest et python3 -m unittest.
"""

from __future__ import annotations

from datetime import date
from pathlib import Path
import tempfile
import unittest
import zipfile

from mini_excel.core.cell import CellDataType, parse_input_value
from mini_excel.core.workbook import (
    Workbook,
    cell_ref,
    col_index_to_letter,
    letter_to_col_index,
)
from mini_excel.core.worksheet import Worksheet
from mini_excel.fileio.native_format import (
    NativeFormatError,
    load_workbook,
    save_workbook,
)


class TestCoordinates(unittest.TestCase):
    def test_col_index_and_letter_roundtrip(self) -> None:
        cases = [(0, "A"), (25, "Z"), (26, "AA"), (27, "AB"), (51, "AZ"), (701, "ZZ")]
        for idx, letter in cases:
            self.assertEqual(col_index_to_letter(idx), letter)
            self.assertEqual(letter_to_col_index(letter), idx)

    def test_cell_ref(self) -> None:
        self.assertEqual(cell_ref(0, 0), "A1")
        self.assertEqual(cell_ref(9, 2), "C10")
        self.assertEqual(cell_ref(0, 26), "AA1")


class TestCellParsing(unittest.TestCase):
    def test_parse_empty(self) -> None:
        self.assertEqual(parse_input_value(""), (None, CellDataType.EMPTY))
        self.assertEqual(parse_input_value("   "), (None, CellDataType.EMPTY))
        self.assertEqual(parse_input_value(None), (None, CellDataType.EMPTY))

    def test_parse_numbers(self) -> None:
        self.assertEqual(parse_input_value("42"), (42, CellDataType.NUMBER))
        self.assertEqual(parse_input_value("-7"), (-7, CellDataType.NUMBER))
        self.assertEqual(parse_input_value("3.14"), (3.14, CellDataType.NUMBER))
        self.assertEqual(parse_input_value("12,50"), (12.5, CellDataType.NUMBER))

    def test_parse_booleans(self) -> None:
        self.assertEqual(parse_input_value("VRAI"), (True, CellDataType.BOOLEAN))
        self.assertEqual(parse_input_value("faux"), (False, CellDataType.BOOLEAN))

    def test_parse_dates(self) -> None:
        self.assertEqual(
            parse_input_value("2026-12-10"),
            (date(2026, 12, 10), CellDataType.DATE),
        )
        self.assertEqual(
            parse_input_value("10/12/2026"),
            (date(2026, 12, 10), CellDataType.DATE),
        )

    def test_parse_formula_and_text(self) -> None:
        self.assertEqual(
            parse_input_value("=SOMME(A1:A5)"),
            ("=SOMME(A1:A5)", CellDataType.FORMULA),
        )
        self.assertEqual(
            parse_input_value("Paris"),
            ("Paris", CellDataType.TEXT),
        )


class TestWorksheetOperations(unittest.TestCase):
    def test_set_modify_and_clear_cell(self) -> None:
        ws = Worksheet("Données")
        ws.set_cell_input(0, 0, "100")
        self.assertEqual(ws.get_display_text(0, 0), "100")
        ws.set_cell_input(0, 0, "250.5")
        self.assertEqual(ws.get_display_text(0, 0), "250.5")
        self.assertTrue(ws.clear_cell(0, 0))
        self.assertIsNone(ws.get_cell(0, 0))
        self.assertFalse(ws.clear_cell(0, 0))

    def test_insert_and_delete_row_shifts_cells_and_heights(self) -> None:
        ws = Worksheet("Test")
        ws.set_cell_input(1, 0, "Ligne 2")
        ws.set_cell_input(2, 0, "Ligne 3")
        ws.set_row_height(2, 40)

        ws.insert_row(1)
        self.assertIsNone(ws.get_cell(1, 0))
        self.assertEqual(ws.get_display_text(2, 0), "Ligne 2")
        self.assertEqual(ws.get_display_text(3, 0), "Ligne 3")
        self.assertEqual(ws.row_heights[3], 40)

        ws.delete_row(2)
        self.assertEqual(ws.get_display_text(2, 0), "Ligne 3")
        self.assertEqual(ws.row_heights[2], 40)

    def test_insert_and_delete_col_shifts_cells_and_widths(self) -> None:
        ws = Worksheet("Test")
        ws.set_cell_input(0, 1, "B")
        ws.set_cell_input(0, 2, "C")
        ws.set_col_width(2, 180)

        ws.insert_col(1)
        self.assertIsNone(ws.get_cell(0, 1))
        self.assertEqual(ws.get_display_text(0, 2), "B")
        self.assertEqual(ws.get_display_text(0, 3), "C")
        self.assertEqual(ws.col_widths[3], 180)

        ws.delete_col(2)
        self.assertEqual(ws.get_display_text(0, 2), "C")
        self.assertEqual(ws.col_widths[2], 180)

    def test_large_sparse_table_5000_rows(self) -> None:
        ws = Worksheet("Volume", row_count=6000, col_count=20)
        for r in range(5000):
            ws.set_cell_input(r, 0, r)
            ws.set_cell_input(r, 1, f"Ligne {r}")
        self.assertEqual(len(ws.cells), 10000)
        self.assertEqual(ws.get_display_text(4999, 0), "4999")
        self.assertEqual(ws.used_bounds(), (4999, 1))


class TestWorkbookSheets(unittest.TestCase):
    def test_multi_sheet_lifecycle(self) -> None:
        wb = Workbook()
        self.assertEqual(len(wb.sheets), 1)
        self.assertEqual(wb.active_sheet.name, "Feuille 1")

        s2 = wb.add_sheet("Budget")
        s2.set_cell_input(0, 0, "1500")
        self.assertEqual(wb.active_sheet_index, 1)

        wb.rename_sheet(1, "Budget 2026")
        self.assertEqual(wb.sheets[1].name, "Budget 2026")

        copy = wb.duplicate_sheet(1)
        self.assertEqual(copy.name, "Budget 2026 (copie)")
        self.assertEqual(copy.get_display_text(0, 0), "1500")

        wb.move_sheet(2, 0)
        self.assertEqual([s.name for s in wb.sheets], ["Budget 2026 (copie)", "Feuille 1", "Budget 2026"])

        wb.remove_sheet(0)
        wb.remove_sheet(0)
        self.assertEqual(len(wb.sheets), 1)
        with self.assertRaises(ValueError):
            wb.remove_sheet(0)

    def test_duplicate_sheet_name_rejected(self) -> None:
        wb = Workbook()
        wb.add_sheet("Ventes")
        with self.assertRaises(ValueError):
            wb.add_sheet("ventes")
        with self.assertRaises(ValueError):
            wb.rename_sheet(0, "Ventes")


class TestNativeFormat(unittest.TestCase):
    def test_save_and_reload_roundtrip(self) -> None:
        wb = Workbook("Accueil")
        wb.active_sheet.set_cell_input(0, 0, "Produit")
        wb.active_sheet.set_cell_input(0, 1, "Prix")
        wb.active_sheet.set_cell_input(1, 0, "Cahier")
        wb.active_sheet.set_cell_input(1, 1, "12,75")
        wb.active_sheet.set_cell_input(2, 0, "10/12/2026")
        wb.active_sheet.set_cell_input(2, 1, "VRAI")
        wb.active_sheet.set_cell_input(3, 1, "=SOMME(B2:B2)")
        wb.active_sheet.set_col_width(0, 165)
        wb.active_sheet.set_row_height(1, 34)
        wb.active_sheet.active_cell = (2, 1)

        s2 = wb.add_sheet("Archives")
        s2.set_cell_input(4, 3, -99)
        wb.set_active_sheet(1)

        with tempfile.TemporaryDirectory() as tmp_dir:
            target = Path(tmp_dir) / "mon_classeur.mxl"
            saved_path = save_workbook(wb, target)
            self.assertTrue(saved_path.exists())
            self.assertFalse(wb.modified)

            with zipfile.ZipFile(saved_path, "r") as zf:
                names = set(zf.namelist())
                self.assertIn("manifest.json", names)
                self.assertIn("sheets/sheet_0.json", names)
                self.assertIn("sheets/sheet_1.json", names)

            reopened = load_workbook(saved_path)
            self.assertEqual(len(reopened.sheets), 2)
            self.assertEqual(reopened.active_sheet_index, 1)
            self.assertFalse(reopened.modified)

            s1_loaded = reopened.sheets[0]
            self.assertEqual(s1_loaded.name, "Accueil")
            self.assertEqual(s1_loaded.get_display_text(0, 0), "Produit")
            self.assertEqual(s1_loaded.get_display_text(1, 1), "12.75")
            self.assertEqual(s1_loaded.get_display_text(2, 0), "10/12/2026")
            self.assertEqual(s1_loaded.get_display_text(2, 1), "VRAI")
            self.assertEqual(s1_loaded.get_edit_text(3, 1), "=SOMME(B2:B2)")
            self.assertEqual(s1_loaded.col_widths[0], 165)
            self.assertEqual(s1_loaded.row_heights[1], 34)
            self.assertEqual(s1_loaded.active_cell, (2, 1))

            s2_loaded = reopened.sheets[1]
            self.assertEqual(s2_loaded.name, "Archives")
            self.assertEqual(s2_loaded.get_cell(4, 3).raw_value, -99)

    def test_corrupted_file_raises_native_format_error(self) -> None:
        with tempfile.TemporaryDirectory() as tmp_dir:
            bad_file = Path(tmp_dir) / "corrompu.mxl"
            bad_file.write_bytes(b"not a zip")
            with self.assertRaises(NativeFormatError):
                load_workbook(bad_file)


if __name__ == "__main__":
    unittest.main()
