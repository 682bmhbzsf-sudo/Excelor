"""Tests automatisés du système de gestion et d'enregistrement des macros.

Compatible avec pytest et python3 -m unittest.
"""

from __future__ import annotations

import os
from pathlib import Path
import tempfile
import unittest

from mini_excel.core.history import HistoryManager
from mini_excel.core.macro_runner import MacroRecorder, execute_macro
from mini_excel.core.macros import (
    MacroDefinition,
    MacroError,
    MacroStep,
    PersonalMacroLibrary,
    default_macro_library_path,
    export_macro_to_json,
    import_macro_from_json,
)
from mini_excel.core.workbook import Workbook
from mini_excel.fileio.native_format import load_workbook, save_workbook


class TestMacroExecutionAndRecording(unittest.TestCase):
    def test_execute_absolute_macro_formats_formulas_and_selection(self) -> None:
        wb = Workbook("Ventes")
        wb.set_cell_input(0, 0, "Article")
        wb.set_cell_input(0, 1, "Prix")
        wb.set_cell_input(1, 0, "Clavier")
        wb.set_cell_input(1, 1, 50)
        wb.set_cell_input(2, 0, "Souris")
        wb.set_cell_input(2, 1, 30)

        macro = MacroDefinition(
            name="MiseEnFormeTableau",
            steps=[
                MacroStep("set_cell", {"target": "B4", "value": "=SOMME(B2:B3)"}),
                MacroStep(
                    "apply_style",
                    {"target": "A1:B1", "bold": True, "bg_color": "#dbeafe"},
                ),
                MacroStep(
                    "apply_number_format",
                    {"target": "SELECTION", "number_format": "currency_eur"},
                ),
                MacroStep("apply_border", {"target": "A1:B4", "preset": "outline"}),
            ],
        )

        res = execute_macro(
            wb,
            macro,
            active_cell=(1, 1),
            selection_bbox=(1, 1, 3, 1),
        )
        self.assertEqual(res.steps_executed, 4)
        self.assertEqual(wb.active_sheet.get_cell(3, 1).value, 80)
        self.assertTrue(wb.active_sheet.get_cell(0, 0).style.get("bold"))
        self.assertEqual(wb.active_sheet.get_cell(0, 1).style.get("bg_color"), "#dbeafe")
        self.assertEqual(wb.active_sheet.get_cell(1, 1).number_format, "currency_eur")
        self.assertEqual(wb.active_sheet.get_cell(3, 1).number_format, "currency_eur")
        self.assertIn("top", wb.active_sheet.get_cell(0, 0).style.get("borders", {}))
        self.assertIn("bottom", wb.active_sheet.get_cell(3, 1).style.get("borders", {}))

    def test_record_and_replay_relative_macro_at_different_origin(self) -> None:
        wb = Workbook("Relatif")
        rec = MacroRecorder()
        rec.start(
            name="EnteteBloc",
            scope="workbook",
            relative_mode=True,
            anchor=(1, 0),  # A2
        )
        rec.record_set_cell(1, 0, "1")  # Δ(0, 0)
        rec.record_set_cell(1, 1, "=10*2")  # Δ(0, +1)
        rec.record_autofill(1, 0, 1, 0, 1, 0, 3, 0)  # rows_down=2
        rec.record_range_action("apply_style", [(1, 0), (1, 1)], {"bold": True})
        macro = rec.stop()

        # Rejouer sur une autre zone vierge à partir de D5 (row=4, col=3)
        wb2 = Workbook("Destination")
        execute_macro(wb2, macro, active_cell=(4, 3), selection_bbox=(4, 3, 4, 3))
        self.assertEqual(wb2.active_sheet.get_cell(4, 3).value, 1)
        self.assertEqual(wb2.active_sheet.get_cell(4, 4).value, 20)
        self.assertEqual(wb2.active_sheet.get_cell(5, 3).value, 2)
        self.assertEqual(wb2.active_sheet.get_cell(6, 3).value, 3)
        self.assertTrue(wb2.active_sheet.get_cell(4, 4).style.get("bold"))

    def test_macro_repeat_sort_sheet_and_error_guards(self) -> None:
        wb = Workbook("Données")
        wb.set_cell_input(0, 0, "Nom")
        wb.set_cell_input(1, 0, "Zoe")
        wb.set_cell_input(2, 0, "Alice")

        macro = MacroDefinition(
            name="TriEtFeuille",
            steps=[
                MacroStep("sort", {"key_col": 0, "ascending": True, "start_row": 1}),
                MacroStep("add_sheet", {"name": "Synthèse"}),
                MacroStep("set_cell", {"target": "A1", "value": "OK"}),
                MacroStep("select_sheet", {"name": "Données"}),
            ],
        )
        res = execute_macro(wb, macro)
        self.assertTrue(res.sheets_changed)
        self.assertEqual(wb.active_sheet.name, "Données")
        self.assertEqual(wb.active_sheet.get_display_text(1, 0), "Alice")
        self.assertEqual(wb.sheets[1].get_display_text(0, 0), "OK")

        # Répétition bornée : incrémenter curseur vers le bas
        wb_rep = Workbook("Rep")
        step_macro = MacroDefinition(
            name="RemplirLigne",
            steps=[
                MacroStep("set_cell", {"relative": True, "row_offset": 0, "col_offset": 0, "value": "X"}),
                MacroStep("move_cursor", {"relative": True, "row_offset": 1, "col_offset": 0}),
            ],
        )
        execute_macro(wb_rep, step_macro, active_cell=(0, 0), repeat_count=3)
        self.assertEqual(
            [wb_rep.active_sheet.get_display_text(r, 0) for r in range(3)],
            ["X", "X", "X"],
        )

        # Erreurs propres
        with self.assertRaises(MacroError):
            execute_macro(wb, MacroDefinition(name="Vide", steps=[]))
        with self.assertRaises(MacroError):
            execute_macro(wb, step_macro, repeat_count=0)
        with self.assertRaises(MacroError):
            execute_macro(
                wb,
                MacroDefinition(
                    name="HorsLimites",
                    steps=[MacroStep("set_cell", {"target": "A999999", "value": "1"})],
                ),
            )


class TestMacroPersistenceAndHistory(unittest.TestCase):
    def test_mxl_roundtrip_and_undo_preserve_workbook_macros(self) -> None:
        wb = Workbook("ClasseurMacro")
        macro = MacroDefinition(
            name="TotalRapide",
            description="Met en gras A1",
            shortcut="Ctrl+Shift+1",
            scope="workbook",
            steps=[MacroStep("apply_style", {"target": "A1", "bold": True})],
        )
        history = HistoryManager(max_steps=10)
        history.record(wb, "Ajouter macro")
        wb.upsert_macro(macro)
        self.assertEqual(len(wb.macros), 1)

        with tempfile.TemporaryDirectory() as tmp_dir:
            mxl_path = Path(tmp_dir) / "avec_macros.mxl"
            save_workbook(wb, mxl_path)
            reopened = load_workbook(mxl_path)
            self.assertEqual(len(reopened.macros), 1)
            loaded_m = reopened.find_macro("totalrapide")
            self.assertIsNotNone(loaded_m)
            assert loaded_m is not None
            self.assertEqual(loaded_m.shortcut, "Ctrl+Shift+1")
            self.assertEqual(loaded_m.steps[0].kind, "apply_style")

        # Undo supprime la macro ajoutée après le snapshot
        history.undo(wb)
        self.assertEqual(len(wb.macros), 0)
        history.redo(wb)
        self.assertEqual(len(wb.macros), 1)

    def test_personal_macro_library_and_json_export_import(self) -> None:
        with tempfile.TemporaryDirectory() as tmp_dir:
            lib_path = Path(tmp_dir) / "macros.json"
            lib = PersonalMacroLibrary(library_path=lib_path)

            macro = MacroDefinition(
                name="FormaterEuro",
                scope="global",
                shortcut="Ctrl+Shift+2",
                steps=[
                    MacroStep("apply_number_format", {"target": "SELECTION", "number_format": "currency_eur"})
                ],
            )
            saved = lib.upsert_macro(macro)
            reloaded = PersonalMacroLibrary(library_path=lib_path).load_macros()
            self.assertEqual(len(reloaded), 1)
            self.assertEqual(reloaded[0].name, "FormaterEuro")
            self.assertEqual(reloaded[0].scope, "global")

            json_file = Path(tmp_dir) / "export_macro.json"
            export_macro_to_json(saved, json_file)
            imported = import_macro_from_json(json_file)
            self.assertEqual(imported.name, "FormaterEuro")
            self.assertEqual(len(imported.steps), 1)

            self.assertTrue(lib.delete_macro(saved.macro_id))
            self.assertEqual(lib.load_macros(), [])

    def test_default_macro_library_path_uses_xdg(self) -> None:
        old_xdg = os.environ.get("XDG_DATA_HOME")
        try:
            os.environ["XDG_DATA_HOME"] = "/tmp/mini_excel_macro_xdg"
            self.assertEqual(
                default_macro_library_path(),
                Path("/tmp/mini_excel_macro_xdg/Mini-Excel/macros.json"),
            )
        finally:
            if old_xdg is None:
                os.environ.pop("XDG_DATA_HOME", None)
            else:
                os.environ["XDG_DATA_HOME"] = old_xdg


if __name__ == "__main__":
    unittest.main()
