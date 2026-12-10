"""Tests automatisés de l'étape 3 : mise en forme, formats et persistance .mxl.

Compatible avec pytest et python3 -m unittest.
"""

from __future__ import annotations

from datetime import date
from pathlib import Path
import tempfile
import unittest

from mini_excel.core.style import CellStyle, format_cell_value
from mini_excel.core.workbook import Workbook
from mini_excel.fileio.native_format import load_workbook, save_workbook


class TestNumberAndDateFormatting(unittest.TestCase):
    def test_builtin_number_currency_and_percent_formats(self) -> None:
        self.assertEqual(format_cell_value(1234.567, "number_0"), "1 235")
        self.assertEqual(format_cell_value(1234.5, "number_2"), "1 234,50")
        self.assertEqual(format_cell_value(-1234.5, "currency_eur"), "-1 234,50 €")
        self.assertEqual(format_cell_value(1234.5, "currency_usd"), "$1 234,50")
        self.assertEqual(format_cell_value(0.25, "percent_0"), "25 %")
        self.assertEqual(format_cell_value(0.254, "percent_2"), "25,40 %")

    def test_date_and_custom_formats(self) -> None:
        d = date(2026, 12, 10)
        self.assertEqual(format_cell_value(d, "date_fr"), "10/12/2026")
        self.assertEqual(format_cell_value(d, "date_iso"), "2026-12-10")
        self.assertEqual(format_cell_value(d, "date_short"), "10/12/26")
        self.assertEqual(format_cell_value(d, "date_text"), "10 déc. 2026")
        self.assertEqual(format_cell_value(1500.25, '#,##0.0 "kg"'), "1 500,2 kg")
        self.assertEqual(format_cell_value(0.125, "0.0%"), "12,5%")

    def test_formula_error_ignores_number_format(self) -> None:
        wb = Workbook()
        wb.set_cell_input(0, 0, "=1/0")
        wb.apply_number_format([(0, 0)], "currency_eur")
        self.assertEqual(wb.active_sheet.get_display_text(0, 0), "#DIV/0!")


class TestCellStylesAndBorders(unittest.TestCase):
    def test_style_serialization_roundtrip(self) -> None:
        style = CellStyle(
            font_family="Liberation Sans",
            font_size=12,
            bold=True,
            italic=True,
            underline=True,
            text_color="#1d4ed8",
            bg_color="#fef08a",
            h_align="center",
            v_align="middle",
            borders={"bottom": {"style": "medium", "color": "#0f172a"}},
        )
        raw = style.to_dict()
        restored = CellStyle.from_dict(raw)
        self.assertEqual(restored, style)

    def test_border_presets_and_clear_formatting(self) -> None:
        wb = Workbook()
        coords = [(0, 0), (0, 1), (1, 0), (1, 1)]
        wb.apply_border_preset(coords, "outline", color="#0f172a", line_style="medium")

        ws = wb.active_sheet
        self.assertIn("top", ws.get_cell(0, 0).style["borders"])
        self.assertIn("left", ws.get_cell(0, 0).style["borders"])
        self.assertNotIn("bottom", ws.get_cell(0, 0).style["borders"])
        self.assertIn("bottom", ws.get_cell(1, 1).style["borders"])
        self.assertIn("right", ws.get_cell(1, 1).style["borders"])

        # Effacer le contenu conserve la mise en forme
        wb.set_cell_input(0, 0, 100)
        wb.apply_style([(0, 0)], bold=True, bg_color="#dcfce7")
        wb.clear_cells([(0, 0)])
        cell = ws.get_cell(0, 0)
        self.assertIsNotNone(cell)
        self.assertTrue(cell.style["bold"])

        # Effacer la mise en forme d'une cellule vide la retire du dictionnaire
        wb.clear_formatting([(0, 0)])
        self.assertIsNone(ws.get_cell(0, 0))

    def test_mxl_roundtrip_preserves_formatting_and_formats(self) -> None:
        wb = Workbook("Facture")
        wb.set_cell_input(0, 0, "Total TTC")
        wb.set_cell_input(0, 1, 1250.5)
        wb.set_cell_input(1, 1, "=B1*0.2")
        wb.apply_style(
            [(0, 0), (0, 1)],
            font_family="DejaVu Sans",
            font_size=11,
            bold=True,
            text_color="#ffffff",
            bg_color="#1e293b",
            h_align="center",
        )
        wb.apply_number_format([(0, 1), (1, 1)], "currency_eur")
        wb.apply_border_preset([(0, 0), (0, 1)], "all", color="#334155")

        # Cellule vide mais stylée
        wb.apply_style([(3, 0)], bg_color="#fef9c3")

        with tempfile.TemporaryDirectory() as tmp_dir:
            path = Path(tmp_dir) / "facture_style.mxl"
            save_workbook(wb, path)
            reopened = load_workbook(path)
            ws = reopened.active_sheet

            c_title = ws.get_cell(0, 0)
            c_total = ws.get_cell(0, 1)
            c_tva = ws.get_cell(1, 1)
            c_empty_styled = ws.get_cell(3, 0)

            self.assertEqual(c_title.style["font_family"], "DejaVu Sans")
            self.assertEqual(c_title.style["font_size"], 11)
            self.assertTrue(c_title.style["bold"])
            self.assertEqual(c_title.style["bg_color"], "#1e293b")
            self.assertIn("top", c_title.style["borders"])

            self.assertEqual(c_total.number_format, "currency_eur")
            self.assertEqual(c_total.display_text(), "1 250,50 €")
            self.assertEqual(c_tva.display_text(), "250,10 €")
            self.assertIsNotNone(c_empty_styled)
            self.assertEqual(c_empty_styled.style["bg_color"], "#fef9c3")


if __name__ == "__main__":
    unittest.main()
