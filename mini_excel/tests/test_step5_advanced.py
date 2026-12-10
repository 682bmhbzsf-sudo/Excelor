"""Tests automatisés de l'étape 5 : tri, filtres, recherche, doublons, MFC et graphiques.

Compatible avec pytest et python3 -m unittest.
"""

from __future__ import annotations

import importlib.util
from pathlib import Path
import tempfile
import unittest

from mini_excel.charts.chart_manager import (
    ChartSpec,
    build_chart_spec_from_selection,
    extract_chart_data,
    render_chart_on_figure,
    resolve_chart_selection,
)
from mini_excel.core.conditional_format import (
    ConditionalRule,
    evaluate_conditional_overrides,
)
from mini_excel.core.data_tools import (
    apply_column_filter,
    clear_all_filters,
    distinct_column_values,
    find_cells,
    remove_duplicate_rows,
    sort_worksheet_rows,
)
from mini_excel.core.workbook import Workbook
from mini_excel.fileio.native_format import load_workbook, save_workbook

HAS_MATPLOTLIB = importlib.util.find_spec("matplotlib") is not None


class TestSortAndCoherence(unittest.TestCase):
    def test_sort_preserves_row_coherence_and_rewrites_same_row_formulas(self) -> None:
        wb = Workbook("Ventes")
        ws = wb.active_sheet
        # En-tête (ligne 0) + TVA globale en D1 ($D$1 = 0.2)
        wb.set_cell_input(0, 0, "Produit")
        wb.set_cell_input(0, 1, "Qté")
        wb.set_cell_input(0, 2, "PU")
        wb.set_cell_input(0, 3, 0.2)

        # Données lignes 1..3 + ligne 4 vide sur clé
        wb.set_cell_input(1, 0, "Clavier")
        wb.set_cell_input(1, 1, 2)
        wb.set_cell_input(1, 2, 50)
        wb.set_cell_input(1, 3, "=B2*C2*(1+$D$1)")  # 120

        wb.set_cell_input(2, 0, "Écran")
        wb.set_cell_input(2, 1, 1)
        wb.set_cell_input(2, 2, 300)
        wb.set_cell_input(2, 3, "=B3*C3*(1+$D$1)")  # 360

        wb.set_cell_input(3, 0, "Souris")
        wb.set_cell_input(3, 1, 5)
        wb.set_cell_input(3, 2, 20)
        wb.set_cell_input(3, 3, "=B4*C4*(1+$D$1)")  # 120

        # Tri décroissant sur PU (colonne 2), hors en-tête (start_row=1)
        moved = sort_worksheet_rows(
            ws,
            key_col=2,
            ascending=False,
            start_row=1,
            end_row=3,
            mode="numeric",
        )
        self.assertGreater(moved, 0)
        wb.recalculate_all()

        # Ordre attendu : Écran (300), Clavier (50), Souris (20)
        self.assertEqual(ws.get_display_text(1, 0), "Écran")
        self.assertEqual(ws.get_cell(1, 2).value, 300)
        self.assertEqual(ws.get_edit_text(1, 3), "=B2*C2*(1+$D$1)")
        self.assertAlmostEqual(float(ws.get_cell(1, 3).value), 360.0)

        self.assertEqual(ws.get_display_text(2, 0), "Clavier")
        self.assertEqual(ws.get_cell(2, 2).value, 50)
        self.assertEqual(ws.get_edit_text(2, 3), "=B3*C3*(1+$D$1)")
        self.assertAlmostEqual(float(ws.get_cell(2, 3).value), 120.0)

        self.assertEqual(ws.get_display_text(3, 0), "Souris")
        self.assertEqual(ws.get_cell(3, 2).value, 20)
        self.assertEqual(ws.get_edit_text(3, 3), "=B4*C4*(1+$D$1)")
        self.assertAlmostEqual(float(ws.get_cell(3, 3).value), 120.0)

    def test_sort_alphabetic_and_empty_cells_last(self) -> None:
        wb = Workbook("Noms")
        ws = wb.active_sheet
        wb.set_cell_input(0, 0, "Nom")
        wb.set_cell_input(1, 0, "Zoe")
        wb.set_cell_input(2, 0, "")
        wb.set_cell_input(2, 1, "note_vide")
        wb.set_cell_input(3, 0, "alice")
        wb.set_cell_input(4, 0, "Marc")

        sort_worksheet_rows(ws, key_col=0, ascending=True, start_row=1, mode="alpha")
        self.assertEqual(ws.get_display_text(1, 0), "alice")
        self.assertEqual(ws.get_display_text(2, 0), "Marc")
        self.assertEqual(ws.get_display_text(3, 0), "Zoe")
        self.assertEqual(ws.get_display_text(4, 0), "")
        self.assertEqual(ws.get_display_text(4, 1), "note_vide")


class TestFiltersSearchAndDuplicates(unittest.TestCase):
    def test_column_filters_combine_and_clear(self) -> None:
        wb = Workbook("Clients")
        ws = wb.active_sheet
        rows = [
            ("Ville", "Segment"),
            ("Paris", "Pro"),
            ("Lyon", "Particulier"),
            ("Paris", "Particulier"),
            ("Marseille", "Pro"),
        ]
        for r, (v, seg) in enumerate(rows):
            wb.set_cell_input(r, 0, v)
            wb.set_cell_input(r, 1, seg)

        self.assertEqual(
            distinct_column_values(ws, 0, start_row=1),
            ["Lyon", "Marseille", "Paris"],
        )

        hidden = apply_column_filter(ws, 0, allowed_values={"Paris"}, header_row=0)
        self.assertEqual(hidden, {2, 4})

        # Second filtre cumulatif sur la colonne Segment
        hidden2 = apply_column_filter(ws, 1, contains_text="pro", header_row=0)
        self.assertEqual(hidden2, {2, 3, 4})

        clear_all_filters(ws)
        self.assertEqual(ws.column_filters, {})
        self.assertEqual(ws.hidden_rows, set())

    def test_find_cells_active_sheet_and_workbook(self) -> None:
        wb = Workbook("Feuille1")
        wb.add_sheet("Feuille2", activate=False)
        wb.set_cell_input(0, 0, "Paris Nord")
        wb.set_cell_input(1, 1, 10)
        wb.set_cell_input(2, 1, "=SOMME(B2)")

        wb.active_sheet_index = 1
        wb.set_cell_input(0, 0, "paris")
        wb.set_cell_input(1, 0, "Paris")
        wb.active_sheet_index = 0

        # Recherche sur feuille active uniquement (insensible à la casse)
        res_active = find_cells(wb, "paris", search_all_sheets=False)
        self.assertEqual(res_active, [(0, 0, 0)])

        # Recherche dans tout le classeur avec cellule entière sensible à la casse
        res_exact = find_cells(
            wb,
            "Paris",
            case_sensitive=True,
            match_entire_cell=True,
            search_all_sheets=True,
        )
        self.assertEqual(res_exact, [(1, 1, 0)])

        # Recherche dans le texte brut d'une formule
        res_formula = find_cells(wb, "SOMME", search_all_sheets=False)
        self.assertEqual(res_formula, [(0, 2, 1)])

    def test_remove_duplicate_rows(self) -> None:
        wb = Workbook("Dédoublonnage")
        ws = wb.active_sheet
        data = [
            ("Nom", "Ville", "Score"),
            ("Alice", "Paris", 10),
            ("Bob", "Lyon", 20),
            ("Alice", "Paris", 99),  # doublon sur (Nom, Ville)
            ("Alice", "Nice", 15),   # même nom, ville différente -> conservé
            ("Bob", "Lyon", 25),     # doublon sur (Nom, Ville)
        ]
        for r, row in enumerate(data):
            for c, val in enumerate(row):
                wb.set_cell_input(r, c, val)

        removed = remove_duplicate_rows(ws, key_cols=[0, 1], start_row=1)
        self.assertEqual(removed, 2)
        self.assertEqual(ws.get_display_text(1, 0), "Alice")
        self.assertEqual(ws.get_cell(1, 2).value, 10)
        self.assertEqual(ws.get_display_text(2, 0), "Bob")
        self.assertEqual(ws.get_display_text(3, 0), "Alice")
        self.assertEqual(ws.get_display_text(3, 1), "Nice")
        self.assertEqual(ws.get_display_text(4, 0), "")


class TestConditionalFormattingAndCharts(unittest.TestCase):
    def test_conditional_rules_and_overrides(self) -> None:
        rules = [
            ConditionalRule(
                r1=1, c1=1, r2=5, c2=1,
                operator="gt", value1="100",
                bg_color="#dcfce7", text_color="#166534", bold=True,
            ),
            ConditionalRule(
                r1=1, c1=1, r2=5, c2=1,
                operator="between", value1="10", value2="50",
                bg_color="#fef08a", text_color="#854d0e", italic=True,
            ),
            ConditionalRule(
                r1=1, c1=0, r2=5, c2=0,
                operator="contains", value1="urg",
                bg_color="#fee2e2", text_color="#991b1b",
            ),
        ]

        ov_high = evaluate_conditional_overrides(rules, 2, 1, 150)
        self.assertEqual(ov_high["bg_color"], "#dcfce7")
        self.assertTrue(ov_high["bold"])

        ov_mid = evaluate_conditional_overrides(rules, 3, 1, 25)
        self.assertEqual(ov_mid["bg_color"], "#fef08a")
        self.assertTrue(ov_mid["italic"])

        ov_none = evaluate_conditional_overrides(rules, 4, 1, 75)
        self.assertEqual(ov_none, {})

        ov_txt = evaluate_conditional_overrides(rules, 1, 0, "Commande URGENTE")
        self.assertEqual(ov_txt["bg_color"], "#fee2e2")

    def test_chart_spec_extraction_and_mxl_roundtrip(self) -> None:
        wb = Workbook("Stats")
        ws = wb.active_sheet
        table = [
            ("Mois", "Ventes", "Coûts"),
            ("Jan", 120, 80),
            ("Fév", 150, 90),
            ("Mar", 180, 95),
        ]
        for r, row in enumerate(table):
            for c, val in enumerate(row):
                wb.set_cell_input(r, c, val)

        spec = build_chart_spec_from_selection(
            ws, 0, 0, 3, 2, chart_type="column", title="Suivi T1"
        )
        self.assertEqual(spec.categories_range, "A2:A4")
        self.assertEqual(
            spec.series,
            [
                {"name": "Ventes", "range": "B2:B4"},
                {"name": "Coûts", "range": "C2:C4"},
            ],
        )
        cats, series_data = extract_chart_data(ws, spec)
        self.assertEqual(cats, ["Jan", "Fév", "Mar"])
        self.assertEqual(series_data[0], ("Ventes", [120.0, 150.0, 180.0]))
        self.assertEqual(series_data[1], ("Coûts", [80.0, 90.0, 95.0]))

        ws.charts.append(spec)
        ws.conditional_formats.append(
            ConditionalRule(
                r1=1, c1=1, r2=3, c2=1,
                operator="gte", value1="150",
                bg_color="#dcfce7", text_color="#166534", bold=True,
            )
        )
        apply_column_filter(ws, 0, allowed_values={"Jan", "Mar"}, header_row=0)

        with tempfile.TemporaryDirectory() as tmp_dir:
            mxl_path = Path(tmp_dir) / "rapport.mxl"
            save_workbook(wb, mxl_path)
            reopened = load_workbook(mxl_path)
            r_ws = reopened.active_sheet

            self.assertEqual(len(r_ws.charts), 1)
            self.assertEqual(r_ws.charts[0].title, "Suivi T1")
            self.assertEqual(r_ws.charts[0].chart_type, "column")
            self.assertEqual(len(r_ws.conditional_formats), 1)
            self.assertEqual(r_ws.conditional_formats[0].operator, "gte")
            self.assertEqual(r_ws.hidden_rows, {2})

    @unittest.skipUnless(HAS_MATPLOTLIB, "matplotlib non installé dans cet environnement")
    def test_matplotlib_rendering_all_types(self) -> None:
        from matplotlib.figure import Figure

        wb = Workbook("Graph")
        ws = wb.active_sheet
        wb.set_cell_input(0, 0, "Cat")
        wb.set_cell_input(0, 1, "Val")
        wb.set_cell_input(1, 0, "A")
        wb.set_cell_input(1, 1, 10)
        wb.set_cell_input(2, 0, "B")
        wb.set_cell_input(2, 1, 25)

        for ctype in ("column", "bar", "line", "pie"):
            spec = ChartSpec(
                chart_type=ctype,
                title=f"Test {ctype}",
                categories_range="A2:A3",
                series=[{"name": "Val", "range": "B2:B3"}],
            )
            fig = Figure(figsize=(4, 3))
            render_chart_on_figure(ws, spec, fig, selected=(0, 1))
            self.assertEqual(len(fig.axes), 1)

    def test_resolve_chart_selection_highlights_cells_and_series(self) -> None:
        wb = Workbook("GraphSelect")
        ws = wb.active_sheet
        ws.set_cell_input(0, 0, "Jan")
        ws.set_cell_input(1, 0, "Fév")
        ws.set_cell_input(2, 0, "Mar")
        ws.set_cell_input(0, 1, 10)
        ws.set_cell_input(1, 1, 20)
        # C2 (index 1 de Série 2) volontairement vide pour vérifier le cas 0
        ws.set_cell_input(0, 2, 15)
        ws.set_cell_input(2, 2, 30)

        spec = ChartSpec(
            chart_type="column",
            title="Comparatif",
            categories_range="A1:A3",
            series=[
                {"name": "Série 1", "range": "B1:B3"},
                {"name": "Série 2", "range": "C1:C3"},
            ],
        )

        bar_info = resolve_chart_selection(ws, spec, series_index=1, point_index=1)
        assert bar_info is not None
        self.assertEqual(
            bar_info.highlight_ranges,
            [(1, 2, 1, 2), (0, 2, 2, 2), (1, 0, 1, 0)],
        )
        self.assertEqual(bar_info.focus_coord, (1, 2))
        self.assertIn("C2", bar_info.summary)

        series_info = resolve_chart_selection(ws, spec, series_index=0, point_index=None)
        assert series_info is not None
        self.assertEqual(series_info.highlight_ranges, [(0, 1, 2, 1)])
        self.assertEqual(series_info.focus_coord, (0, 1))

        self.assertIsNone(resolve_chart_selection(ws, spec, series_index=9, point_index=0))


if __name__ == "__main__":
    unittest.main()
