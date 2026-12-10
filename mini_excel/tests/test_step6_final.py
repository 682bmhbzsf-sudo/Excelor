"""Tests automatisés de l'étape 6 : Undo/Redo, Copier/Couper/Coller, Fusions et Autosave.

Compatible avec pytest et python3 -m unittest.
"""

from __future__ import annotations

from datetime import date
import json
import os
from pathlib import Path
import tempfile
import unittest

from mini_excel.core.clipboard import (
    autofill_range,
    copy_range,
    cut_range,
    move_range,
    paste_clipboard,
    paste_tsv_text,
    preview_autofill_last_value,
)
from mini_excel.core.command_log import CommandHistoryStore, default_history_db_path
from mini_excel.core.formula_parser import shift_formula_by_offset
from mini_excel.core.history import HistoryManager
from mini_excel.core.workbook import Workbook
from mini_excel.fileio.autosave import AutosaveManager
from mini_excel.fileio.native_format import load_workbook, save_workbook


class TestHistoryUndoRedo(unittest.TestCase):
    def test_undo_redo_with_formula_recalculation_and_redo_reset(self) -> None:
        wb = Workbook("Budget")
        history = HistoryManager(max_steps=3)

        wb.set_cell_input(0, 0, 10)
        wb.set_cell_input(1, 0, "=A1*2")
        self.assertEqual(wb.active_sheet.get_cell(1, 0).value, 20)

        history.record(wb, "Modifier A1")
        wb.set_cell_input(0, 0, 25)
        self.assertEqual(wb.active_sheet.get_cell(1, 0).value, 50)

        history.record(wb, "Ajouter feuille")
        wb.add_sheet("Annexe")
        self.assertEqual(len(wb.sheets), 2)

        desc1 = history.undo(wb)
        self.assertEqual(desc1, "Ajouter feuille")
        self.assertEqual(len(wb.sheets), 1)
        self.assertEqual(wb.active_sheet.get_cell(1, 0).value, 50)

        desc2 = history.undo(wb)
        self.assertEqual(desc2, "Modifier A1")
        self.assertEqual(wb.active_sheet.get_cell(0, 0).value, 10)
        self.assertEqual(wb.active_sheet.get_cell(1, 0).value, 20)

        self.assertTrue(history.can_redo)
        self.assertEqual(history.redo(wb), "Modifier A1")
        self.assertEqual(wb.active_sheet.get_cell(0, 0).value, 25)
        self.assertEqual(wb.active_sheet.get_cell(1, 0).value, 50)

        # Une nouvelle modification efface la pile Rétablir
        history.record(wb, "Nouvelle saisie")
        wb.set_cell_input(0, 0, 100)
        self.assertFalse(history.can_redo)

    def test_history_respects_max_steps(self) -> None:
        wb = Workbook("Pile")
        history = HistoryManager(max_steps=2)
        for i in range(4):
            history.record(wb, f"Étape {i}")
            wb.set_cell_input(0, 0, i + 1)

        self.assertEqual(history.undo(wb), "Étape 3")
        self.assertEqual(history.undo(wb), "Étape 2")
        self.assertIsNone(history.undo(wb))


class TestClipboardAndFormulaShifting(unittest.TestCase):
    def test_shift_formula_by_offset_respects_absolute_mixed_and_ref_errors(self) -> None:
        self.assertEqual(
            shift_formula_by_offset("=A1+$B$1+C$1+$D1", row_delta=2, col_delta=1),
            "=B3+$B$1+D$1+$D3",
        )
        self.assertEqual(
            shift_formula_by_offset("=A1+5", row_delta=-1, col_delta=0),
            "=#REF!+5",
        )

    def test_copy_paste_fill_cut_and_move_range(self) -> None:
        wb = Workbook("Calculs")
        wb.set_cell_input(0, 0, 10)
        wb.set_cell_input(0, 1, 100)
        wb.set_cell_input(1, 0, 20)
        wb.set_cell_input(2, 0, 30)
        wb.set_cell_input(0, 2, "=A1+$B$1")
        wb.apply_style([(0, 2)], bold=True, bg_color="#dcfce7")
        wb.apply_number_format([(0, 2)], "currency_eur")

        # Copier C1 et coller sur la sélection C2:C3 (remplissage avec décalage)
        buf = copy_range(wb, 0, 2, 0, 2)
        paste_clipboard(wb, buf, 1, 2, 2, 2)

        self.assertEqual(wb.active_sheet.get_edit_text(1, 2), "=A2+$B$1")
        self.assertEqual(wb.active_sheet.get_cell(1, 2).value, 120)
        self.assertEqual(wb.active_sheet.get_edit_text(2, 2), "=A3+$B$1")
        self.assertEqual(wb.active_sheet.get_cell(2, 2).value, 130)
        self.assertTrue(wb.active_sheet.get_cell(2, 2).style.get("bold"))
        self.assertEqual(wb.active_sheet.get_cell(2, 2).number_format, "currency_eur")

        # Couper C1:C3 et coller en D1
        cut_buf = cut_range(wb, 0, 2, 2, 2)
        paste_clipboard(wb, cut_buf, 0, 3)
        self.assertIsNone(wb.active_sheet.get_cell(0, 2))
        self.assertEqual(wb.active_sheet.get_cell(0, 3).value, 110)
        self.assertEqual(wb.active_sheet.get_cell(2, 3).value, 130)

        # Déplacement (glisser-déposer) D1:D3 -> E2
        move_range(wb, 0, 3, 2, 3, 1, 4)
        self.assertIsNone(wb.active_sheet.get_cell(0, 3))
        self.assertEqual(wb.active_sheet.get_cell(1, 4).value, 110)
        self.assertEqual(wb.active_sheet.get_cell(3, 4).value, 130)

        # Collage TSV externe
        paste_tsv_text(wb, "Paris\t42\nLyon\t58", 5, 0)
        self.assertEqual(wb.active_sheet.get_display_text(5, 0), "Paris")
        self.assertEqual(wb.active_sheet.get_cell(5, 1).value, 42)
        self.assertEqual(wb.active_sheet.get_cell(6, 1).value, 58)


class TestMergedCellsAndAutosave(unittest.TestCase):
    def test_merge_unmerge_shift_and_mxl_roundtrip(self) -> None:
        wb = Workbook("Rapport")
        ws = wb.active_sheet
        wb.set_cell_input(0, 1, "Titre principal")
        self.assertTrue(ws.merge_cells(0, 0, 0, 3))
        # La valeur de B1 est déplacée en haut à gauche (A1)
        self.assertEqual(ws.get_display_text(0, 0), "Titre principal")
        self.assertEqual(ws.merged_range_at(0, 2), (0, 0, 0, 3))

        # Insertion d'une ligne au-dessus -> décale la fusion vers la ligne 1
        ws.insert_row(0)
        self.assertEqual(ws.merged_ranges, [(1, 0, 1, 3)])

        with tempfile.TemporaryDirectory() as tmp_dir:
            path = Path(tmp_dir) / "merged.mxl"
            save_workbook(wb, path)
            reopened = load_workbook(path)
            self.assertEqual(reopened.active_sheet.merged_ranges, [(1, 0, 1, 3)])
            self.assertEqual(
                reopened.active_sheet.unmerge_cells(1, 1, 1, 1),
                1,
            )
            self.assertEqual(reopened.active_sheet.merged_ranges, [])

    def test_autosave_crash_recovery_lifecycle(self) -> None:
        with tempfile.TemporaryDirectory() as tmp_dir:
            rec_dir = Path(tmp_dir) / "recovery"
            # Simule une session qui plante (ne nettoie pas ses fichiers)
            crashed_mgr = AutosaveManager(recovery_dir=rec_dir, session_id="crashed_sess")
            wb = Workbook("Urgent")
            wb.file_path = Path(tmp_dir) / "mon_fichier.mxl"
            wb.set_cell_input(0, 0, "Donnée critique")
            wb.set_cell_input(0, 1, "=10+5")
            wb.modified = True

            crashed_mgr.save_recovery(wb)
            # save_recovery ne doit ni altérer file_path ni effacer modified
            self.assertEqual(wb.file_path, Path(tmp_dir) / "mon_fichier.mxl")
            self.assertTrue(wb.modified)

            # Force un PID inexistant dans les métadonnées pour simuler un crash
            meta = json.loads(crashed_mgr.meta_path.read_text(encoding="utf-8"))
            meta["pid"] = 999999
            crashed_mgr.meta_path.write_text(json.dumps(meta), encoding="utf-8")

            # Nouvelle session au redémarrage
            new_mgr = AutosaveManager(recovery_dir=rec_dir, session_id=f"{os.getpid()}_live")
            orphans = new_mgr.list_orphaned_recoveries(ignore_live_pids=True)
            self.assertEqual(len(orphans), 1)
            restored = new_mgr.restore_recovery(orphans[0])
            self.assertEqual(restored.active_sheet.get_display_text(0, 0), "Donnée critique")
            self.assertEqual(restored.active_sheet.get_cell(0, 1).value, 15)
            self.assertEqual(restored.file_path, Path(tmp_dir) / "mon_fichier.mxl")
            self.assertTrue(restored.modified)

            new_mgr.discard_recovery(orphans[0])
            self.assertEqual(new_mgr.list_orphaned_recoveries(), [])

            # Fermeture propre supprime le fichier de session courante
            new_mgr.save_recovery(restored)
            self.assertTrue(new_mgr.recovery_path.exists())
            new_mgr.clear_recovery()
            self.assertFalse(new_mgr.recovery_path.exists())
            self.assertFalse(new_mgr.meta_path.exists())


class TestAutofillSeries(unittest.TestCase):
    def test_autofill_single_number_down_increments_by_one(self) -> None:
        wb = Workbook("Série")
        wb.set_cell_input(1, 0, 1)  # A2 = 1
        wb.apply_style([(1, 0)], bold=True)

        self.assertEqual(
            preview_autofill_last_value(wb.active_sheet, 1, 0, 1, 0, 1, 0, 7, 0),
            "7",
        )
        touched = autofill_range(wb, 1, 0, 1, 0, 1, 0, 7, 0)
        self.assertEqual(touched, [(2, 0), (3, 0), (4, 0), (5, 0), (6, 0), (7, 0)])
        values = [wb.active_sheet.get_cell(r, 0).value for r in range(1, 8)]
        self.assertEqual(values, [1, 2, 3, 4, 5, 6, 7])
        self.assertTrue(wb.active_sheet.get_cell(7, 0).style.get("bold"))

    def test_autofill_copy_only_and_multi_cell_step(self) -> None:
        wb = Workbook("Pas")
        wb.set_cell_input(0, 0, 5)
        autofill_range(wb, 0, 0, 0, 0, 0, 0, 3, 0, copy_only=True)
        self.assertEqual([wb.active_sheet.get_cell(r, 0).value for r in range(4)], [5, 5, 5, 5])

        wb.set_cell_input(0, 1, 2)
        wb.set_cell_input(1, 1, 4)
        autofill_range(wb, 0, 1, 1, 1, 0, 1, 4, 1)
        self.assertEqual([wb.active_sheet.get_cell(r, 1).value for r in range(5)], [2, 4, 6, 8, 10])

    def test_autofill_dates_text_formulas_and_directions(self) -> None:
        wb = Workbook("Types")
        wb.set_cell_input(0, 0, "2026-01-01")
        autofill_range(wb, 0, 0, 0, 0, 0, 0, 2, 0)
        self.assertEqual(
            [wb.active_sheet.get_cell(r, 0).value for r in range(3)],
            [date(2026, 1, 1), date(2026, 1, 2), date(2026, 1, 3)],
        )

        wb.set_cell_input(0, 1, "Ligne 1")
        autofill_range(wb, 0, 1, 0, 1, 0, 1, 0, 3)  # vers la droite
        self.assertEqual(
            [wb.active_sheet.get_display_text(0, c) for c in range(1, 4)],
            ["Ligne 1", "Ligne 2", "Ligne 3"],
        )

        wb.set_cell_input(0, 4, 10)
        wb.set_cell_input(1, 4, 20)
        wb.set_cell_input(0, 5, "=E1*2")
        autofill_range(wb, 0, 5, 0, 5, 0, 5, 1, 5)
        self.assertEqual(wb.active_sheet.get_edit_text(1, 5), "=E2*2")
        self.assertEqual(wb.active_sheet.get_cell(1, 5).value, 40)


class TestCommandHistoryStore(unittest.TestCase):
    def test_preference_persistence_and_query_lifecycle(self) -> None:
        with tempfile.TemporaryDirectory() as tmp_dir:
            db_path = Path(tmp_dir) / "history" / "command_history.sqlite3"
            store = CommandHistoryStore(db_path=db_path)

            self.assertIsNone(store.get_keep_history_preference())
            store.set_keep_history_preference(True)
            self.assertTrue(store.get_keep_history_preference())

            store.append(
                workbook_name="budget.mxl",
                sheet_name="Feuil1",
                category="Saisie",
                action="Saisie cellule",
                target="B2",
                command_text="120",
                previous_text="",
            )
            store.append(
                workbook_name="budget.mxl",
                sheet_name="Feuil1",
                category="Formule",
                action="Formule saisie",
                target="C2",
                command_text="=SOMME(B2:B10)",
                previous_text="",
            )
            store.append(
                workbook_name="autre.mxl",
                sheet_name="Données",
                category="Données",
                action="Trier",
                target="Colonne A",
                command_text="Croissant",
            )

            # Nouvelle instance sur le même fichier SQLite : persistance complète
            reopened = CommandHistoryStore(db_path=db_path)
            self.assertTrue(reopened.get_keep_history_preference())
            self.assertEqual(reopened.count(), 3)
            self.assertEqual(reopened.list_categories(), ["Données", "Formule", "Saisie"])

            all_entries = reopened.query()
            self.assertEqual(
                [e.action for e in all_entries],
                ["Trier", "Formule saisie", "Saisie cellule"],
            )

            formula_hits = reopened.query(search="SOMME", category="Formule")
            self.assertEqual(len(formula_hits), 1)
            self.assertEqual(formula_hits[0].command_text, "=SOMME(B2:B10)")
            self.assertEqual(formula_hits[0].target, "C2")

            wb_hits = reopened.query(workbook_name="budget.mxl")
            self.assertEqual(len(wb_hits), 2)

            reopened.set_keep_history_preference(False)
            self.assertFalse(CommandHistoryStore(db_path=db_path).get_keep_history_preference())

            deleted = reopened.clear_all()
            self.assertEqual(deleted, 3)
            self.assertEqual(reopened.count(), 0)

    def test_default_history_db_path_uses_xdg_data_home(self) -> None:
        old_xdg = os.environ.get("XDG_DATA_HOME")
        try:
            os.environ["XDG_DATA_HOME"] = "/tmp/mini_excel_xdg_test"
            self.assertEqual(
                default_history_db_path(),
                Path("/tmp/mini_excel_xdg_test/Mini-Excel/command_history.sqlite3"),
            )
        finally:
            if old_xdg is None:
                os.environ.pop("XDG_DATA_HOME", None)
            else:
                os.environ["XDG_DATA_HOME"] = old_xdg


if __name__ == "__main__":
    unittest.main()
