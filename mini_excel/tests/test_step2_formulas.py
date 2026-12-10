"""Tests automatisés de l'étape 2 : parseur, moteur de formules et graphe de dépendances.

Compatible avec pytest et python3 -m unittest.
"""

from __future__ import annotations

from datetime import date
from pathlib import Path
import tempfile
import unittest

from mini_excel.core.cell import FormulaError
from mini_excel.core.formula_engine import (
    FormulaEngine,
    FunctionRegistry,
    analyze_formula_cursor,
    create_default_registry,
)
from mini_excel.core.formula_parser import (
    extract_formula_references,
    shift_formula_references,
)
from mini_excel.core.workbook import Workbook
from mini_excel.fileio.native_format import load_workbook, save_workbook


class TestArithmeticAndComparisons(unittest.TestCase):
    def setUp(self) -> None:
        self.wb = Workbook()

    def _eval(self, row: int, col: int, formula: str):
        self.wb.set_cell_input(row, col, formula)
        cell = self.wb.active_sheet.get_cell(row, col)
        assert cell is not None
        return cell.value

    def test_operator_precedence_and_parentheses(self) -> None:
        self.assertEqual(self._eval(0, 0, "=2+3*4"), 14)
        self.assertEqual(self._eval(0, 1, "=(2+3)*4"), 20)
        self.assertEqual(self._eval(0, 2, "=2^3^2"), 512)
        self.assertEqual(self._eval(0, 3, "=-5+12/3"), -1)
        self.assertAlmostEqual(self._eval(0, 4, "=3,5+1.25"), 4.75)

    def test_comparisons_and_concat_operator(self) -> None:
        self.assertIs(self._eval(1, 0, "=10>5"), True)
        self.assertIs(self._eval(1, 1, "=10<=5"), False)
        self.assertIs(self._eval(1, 2, "=10<>5"), True)
        self.assertIs(self._eval(1, 3, '="Paris"="paris"'), True)
        self.assertEqual(self._eval(1, 4, '="Prix : " & 42'), "Prix : 42")


class TestBuiltinFunctions(unittest.TestCase):
    def setUp(self) -> None:
        self.wb = Workbook()
        # B2:B5 = 10, 20, 30, 40 ; A2:A5 = Paris, Lyon, Paris, Marseille
        cities = ["Paris", "Lyon", "Paris", "Marseille"]
        amounts = [10, 20, 30, 40]
        for idx, (city, val) in enumerate(zip(cities, amounts), start=1):
            self.wb.set_cell_input(idx, 0, city)
            self.wb.set_cell_input(idx, 1, val)
        self.wb.set_cell_input(5, 1, "texte")  # B6 texte pour tester NB vs NBVAL
        self.wb.set_cell_input(6, 1, True)     # B7 booléen

    def test_aggregations_and_counts(self) -> None:
        self.wb.set_cell_input(0, 2, "=SOMME(B2:B5)")
        self.wb.set_cell_input(1, 2, "=MOYENNE(B2:B5)")
        self.wb.set_cell_input(2, 2, "=MIN(B2:B5)")
        self.wb.set_cell_input(3, 2, "=MAX(B2:B5)")
        self.wb.set_cell_input(4, 2, "=NB(B2:B7)")
        self.wb.set_cell_input(5, 2, "=NBVAL(B2:B8)")

        ws = self.wb.active_sheet
        self.assertEqual(ws.get_cell(0, 2).value, 100)
        self.assertEqual(ws.get_cell(1, 2).value, 25)
        self.assertEqual(ws.get_cell(2, 2).value, 10)
        self.assertEqual(ws.get_cell(3, 2).value, 40)
        self.assertEqual(ws.get_cell(4, 2).value, 4)  # B2:B5 uniquement numériques
        self.assertEqual(ws.get_cell(5, 2).value, 6)  # B2:B7 non vides, B8 vide

    def test_logical_and_lazy_if(self) -> None:
        self.wb.set_cell_input(0, 3, '=SI(B2>100;"Oui";"Non")')
        self.wb.set_cell_input(1, 3, "=SI(B2=10; 100; 1/0)")  # ne doit pas diviser par 0
        self.wb.set_cell_input(2, 3, "=ET(B2=10; B3=20)")
        self.wb.set_cell_input(3, 3, "=OU(B2=99; B3=20)")

        ws = self.wb.active_sheet
        self.assertEqual(ws.get_cell(0, 3).value, "Non")
        self.assertEqual(ws.get_cell(1, 3).value, 100)
        self.assertIs(ws.get_cell(2, 3).value, True)
        self.assertIs(ws.get_cell(3, 3).value, True)

    def test_conditional_sum_and_count(self) -> None:
        self.wb.set_cell_input(0, 4, '=SOMME.SI(A2:A5;"Paris";B2:B5)')
        self.wb.set_cell_input(1, 4, '=SOMME.SI(B2:B5;">20")')
        self.wb.set_cell_input(2, 4, '=NB.SI(A2:A5;"Paris")')
        self.wb.set_cell_input(3, 4, '=NB.SI(B2:B5;">=20")')

        ws = self.wb.active_sheet
        self.assertEqual(ws.get_cell(0, 4).value, 40)
        self.assertEqual(ws.get_cell(1, 4).value, 70)
        self.assertEqual(ws.get_cell(2, 4).value, 2)
        self.assertEqual(ws.get_cell(3, 4).value, 3)

    def test_round_today_and_concat(self) -> None:
        self.wb.set_cell_input(0, 5, "=ARRONDI(3,14159; 2)")
        self.wb.set_cell_input(1, 5, "=AUJOURDHUI()")
        self.wb.set_cell_input(2, 5, '=CONCAT(A2;" : ";B2;" €")')

        ws = self.wb.active_sheet
        self.assertEqual(ws.get_cell(0, 5).value, 3.14)
        self.assertEqual(ws.get_cell(1, 5).value, date.today())
        self.assertEqual(ws.get_cell(2, 5).value, "Paris : 10 €")


class TestDependenciesAndReferences(unittest.TestCase):
    def test_incremental_recalculation_only_touches_dependents(self) -> None:
        wb = Workbook()
        wb.set_cell_input(0, 0, 10)          # A1
        wb.set_cell_input(1, 0, "=A1*2")     # A2 -> dépend de A1
        wb.set_cell_input(2, 0, "=A2+5")     # A3 -> dépend de A2
        wb.set_cell_input(0, 1, 99)          # B1 indépendant
        wb.set_cell_input(1, 1, "=B1+1")     # B2 -> dépend uniquement de B1

        updated = wb.set_cell_input(0, 0, 20)
        updated_set = set(updated)
        self.assertEqual(updated_set, {("Feuille 1", 1, 0), ("Feuille 1", 2, 0)})
        self.assertEqual(wb.active_sheet.get_cell(1, 0).value, 40)
        self.assertEqual(wb.active_sheet.get_cell(2, 0).value, 45)
        self.assertEqual(wb.active_sheet.get_cell(1, 1).value, 100)

    def test_cross_sheet_and_absolute_references(self) -> None:
        wb = Workbook("Synthèse")
        s2 = wb.add_sheet("Données 2026", activate=False)
        s2.set_cell_input(0, 0, 50)
        s2.set_cell_input(1, 0, 75)

        wb.set_cell_input(0, 0, "='Données 2026'!$A$1 + 'Données 2026'!A$2")
        self.assertEqual(wb.sheets[0].get_cell(0, 0).value, 125)

        # Modification dans la feuille 2 -> met à jour la feuille 1
        updated = wb.set_cell_input(0, 0, 100, sheet_index=1)
        self.assertIn(("Synthèse", 0, 0), updated)
        self.assertEqual(wb.sheets[0].get_cell(0, 0).value, 175)

    def test_shift_references_on_row_and_col_operations(self) -> None:
        self.assertEqual(
            shift_formula_references("=A2+$A$2+$B2+B$2", "row", 1, 1),
            "=A3+$A$2+$B3+B$2",
        )
        self.assertEqual(
            shift_formula_references("=B1+$B1+B$1", "col", 1, 1),
            "=C1+$B1+C$1",
        )
        self.assertEqual(
            shift_formula_references("=A2+B2", "row", 1, -1),
            "=#REF!+#REF!",
        )

    def test_error_handling_and_circular_recovery(self) -> None:
        wb = Workbook()
        wb.set_cell_input(0, 0, "=10/0")
        wb.set_cell_input(0, 1, "=INCONNUE(1)")
        wb.set_cell_input(0, 2, '=1+"abc"')
        wb.set_cell_input(0, 3, "=SOMME(1; ")
        wb.set_cell_input(0, 4, "=FeuilleInexistante!A1")

        ws = wb.active_sheet
        self.assertEqual(ws.get_cell(0, 0).value.code, "#DIV/0!")
        self.assertEqual(ws.get_cell(0, 1).value.code, "#NOM?")
        self.assertEqual(ws.get_cell(0, 2).value.code, "#VALEUR!")
        self.assertEqual(ws.get_cell(0, 3).value.code, "#SYNTAXE!")
        self.assertEqual(ws.get_cell(0, 4).value.code, "#REF!")

        # Cycle B2 <-> C2 puis résolution
        wb.set_cell_input(1, 1, "=C2+1")
        wb.set_cell_input(1, 2, "=B2+1")
        self.assertIsInstance(ws.get_cell(1, 1).value, FormulaError)
        self.assertEqual(ws.get_cell(1, 1).value.code, "#CIRC!")
        self.assertEqual(ws.get_cell(1, 2).value.code, "#CIRC!")

        # Suppression du cycle
        wb.set_cell_input(1, 1, 10)
        self.assertEqual(ws.get_cell(1, 2).value, 11)

    def test_extensible_function_registry(self) -> None:
        registry: FunctionRegistry = create_default_registry()
        registry.register("CARRE", lambda x: x * x)
        engine = FormulaEngine(registry=registry)
        wb = Workbook()
        wb.calculation_engine.formula_engine = engine
        wb.set_cell_input(0, 0, "=CARRE(7)")
        self.assertEqual(wb.active_sheet.get_cell(0, 0).value, 49)

    def test_native_mxl_roundtrip_recalculates_formulas(self) -> None:
        wb = Workbook()
        wb.set_cell_input(0, 0, 15)
        wb.set_cell_input(1, 0, 25)
        wb.set_cell_input(2, 0, "=SOMME(A1:A2)")
        wb.set_cell_input(3, 0, '=SI(A3>30;"OK";"KO")')

        with tempfile.TemporaryDirectory() as tmp_dir:
            path = Path(tmp_dir) / "formules.mxl"
            save_workbook(wb, path)
            reopened = load_workbook(path)
            ws = reopened.active_sheet
            self.assertEqual(ws.get_edit_text(2, 0), "=SOMME(A1:A2)")
            self.assertEqual(ws.get_cell(2, 0).value, 40)
            self.assertEqual(ws.get_cell(3, 0).value, "OK")


class TestFunctionCatalogAndCursorHelper(unittest.TestCase):
    def test_all_builtin_functions_are_documented_and_searchable(self) -> None:
        reg = create_default_registry()
        docs = reg.list_docs()
        self.assertEqual(len(docs), 14)

        doc_sum = reg.find_doc("sum")
        self.assertIsNotNone(doc_sum)
        assert doc_sum is not None
        self.assertEqual(doc_sum.name, "SOMME")
        self.assertIn("SUM", doc_sum.aliases)

        cond_docs = reg.search_docs(category="Conditionnel")
        self.assertEqual({d.name for d in cond_docs}, {"NB.SI", "SOMME.SI"})

        if_docs = reg.search_docs(query="IF")
        self.assertTrue(any(d.name == "SI" for d in if_docs))

    def test_analyze_formula_cursor_prefix_call_and_nested_args(self) -> None:
        reg = create_default_registry()

        # Non-formule
        plain = analyze_formula_cursor("Bonjour", 3, reg)
        self.assertFalse(plain["is_formula"])

        # Saisie d'un préfixe de fonction
        pref = analyze_formula_cursor("=som", 4, reg)
        self.assertEqual(pref["mode"], "prefix")
        self.assertEqual(pref["prefix"], "SOM")
        self.assertEqual(pref["token_start"], 1)
        self.assertEqual([d.name for d in pref["suggestions"]], ["SOMME", "SOMME.SI"])

        # Référence de cellule (ex: A1) ne doit pas déclencher d'autocomplétion de fonction
        cell_only = analyze_formula_cursor("=A1", 3, reg)
        self.assertEqual(cell_only["suggestions"], [])

        # Détection de la fonction active et de l'index d'argument (en ignorant ';' dans guillemets)
        in_if = analyze_formula_cursor('=SI(A1>10; "Oui;Bien"; ', None, reg)
        self.assertEqual(in_if["mode"], "call")
        self.assertIsNotNone(in_if["active_doc"])
        assert in_if["active_doc"] is not None
        self.assertEqual(in_if["active_doc"].name, "SI")
        self.assertEqual(in_if["arg_index"], 2)

        # Appel imbriqué : curseur à l'intérieur de SOMME(...)
        nested = analyze_formula_cursor("=SI(SOMME(B1:B5", None, reg)
        assert nested["active_doc"] is not None
        self.assertEqual(nested["active_doc"].name, "SOMME")
        self.assertEqual(nested["arg_index"], 0)


class TestFormulaReferenceExtraction(unittest.TestCase):
    def test_extract_single_and_range_references(self) -> None:
        spans = extract_formula_references("=ARRONDI(B2*1,2; 2)")
        self.assertEqual(len(spans), 1)
        self.assertEqual(spans[0].label, "B2")
        self.assertEqual((spans[0].r1, spans[0].c1, spans[0].r2, spans[0].c2), (1, 1, 1, 1))

        sum_if = extract_formula_references('=SOMME.SI(A2:A20; "Paris"; B2:B20)')
        self.assertEqual([s.label for s in sum_if], ["A2:A20", "B2:B20"])
        self.assertEqual((sum_if[0].r1, sum_if[0].c1, sum_if[0].r2, sum_if[0].c2), (1, 0, 19, 0))
        self.assertEqual((sum_if[1].r1, sum_if[1].c1, sum_if[1].r2, sum_if[1].c2), (1, 1, 19, 1))

    def test_deduplication_cross_sheet_and_non_formula(self) -> None:
        self.assertEqual(extract_formula_references("Bonjour"), [])
        self.assertEqual(extract_formula_references("=AUJOURDHUI()"), [])

        dup = extract_formula_references("=SI(A1>0; A1*2; B3+Feuille2!C4:D5)")
        self.assertEqual([s.label for s in dup], ["A1", "B3", "Feuille2!C4:D5"])
        self.assertIsNone(dup[0].sheet_name)
        self.assertEqual(dup[2].sheet_name, "Feuille2")

    def test_partial_formula_during_typing(self) -> None:
        partial_paren = extract_formula_references("=SOMME(B2:B10; C1")
        self.assertEqual([s.label for s in partial_paren], ["B2:B10", "C1"])

        partial_quote = extract_formula_references('=SI(A2="Paris; B2:B5')
        self.assertEqual([s.label for s in partial_quote], ["A2"])

    def test_all_catalog_examples_extract_cleanly(self) -> None:
        reg = create_default_registry()
        for doc in reg.list_docs():
            spans = extract_formula_references(doc.example)
            if doc.name == "AUJOURDHUI":
                self.assertEqual(spans, [])
            else:
                self.assertGreater(len(spans), 0, msg=f"Exemple sans référence pour {doc.name}")


if __name__ == "__main__":
    unittest.main()
