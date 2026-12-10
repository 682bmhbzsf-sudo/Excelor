"""Graphe de dépendances et moteur de recalcul ciblé pour Mini-Excel."""

from __future__ import annotations

from collections import defaultdict, deque
from typing import TYPE_CHECKING

from mini_excel.core.cell import CellDataType, CellScalar, FormulaError
from mini_excel.core.formula_engine import CellValueResolver, FormulaEngine
from mini_excel.core.formula_parser import (
    ASTNode,
    FormulaSyntaxError,
    extract_dependencies,
    parse_formula,
)

if TYPE_CHECKING:
    from mini_excel.core.workbook import Workbook
    from mini_excel.core.worksheet import Worksheet

CellCoord = tuple[str, int, int]
RangeBounds = tuple[str, int, int, int, int]


class _WorkbookResolver(CellValueResolver):
    """Adaptateur exposant les valeurs d'un Workbook au FormulaEngine."""

    def __init__(self, workbook: Workbook) -> None:
        self._workbook = workbook

    def _find_sheet(self, sheet_name: str) -> Worksheet | None:
        target = sheet_name.casefold()
        for sheet in self._workbook.sheets:
            if sheet.name.casefold() == target:
                return sheet
        return None

    def sheet_exists(self, sheet_name: str) -> bool:
        return self._find_sheet(sheet_name) is not None

    def is_valid_coord(self, sheet_name: str, row: int, col: int) -> bool:
        sheet = self._find_sheet(sheet_name)
        if sheet is None:
            return False
        return row >= 0 and col >= 0

    def get_cell_value(self, sheet_name: str, row: int, col: int) -> CellScalar:
        sheet = self._find_sheet(sheet_name)
        if sheet is None:
            return FormulaError("#REF!", f"Feuille introuvable : {sheet_name!r}")
        cell = sheet.get_cell(row, col)
        return cell.value if cell is not None else None

    def get_range_values(
        self,
        sheet_name: str,
        r1: int,
        c1: int,
        r2: int,
        c2: int,
    ) -> list[list[CellScalar]]:
        sheet = self._find_sheet(sheet_name)
        if sheet is None:
            return []
        rows: list[list[CellScalar]] = []
        cells = sheet.cells
        for r in range(r1, r2 + 1):
            row_vals: list[CellScalar] = []
            for c in range(c1, c2 + 1):
                cell = cells.get((r, c))
                row_vals.append(cell.value if cell is not None else None)
            rows.append(row_vals)
        return rows


class CalculationEngine:
    """Gère le graphe de dépendances et ne recalcule que les cellules impactées."""

    def __init__(
        self,
        workbook: Workbook,
        formula_engine: FormulaEngine | None = None,
    ) -> None:
        self.workbook = workbook
        self.formula_engine = formula_engine or FormulaEngine()
        self.resolver = _WorkbookResolver(workbook)

        self._formula_cells: set[CellCoord] = set()
        self._ast_cache: dict[CellCoord, ASTNode] = {}
        self._direct_deps: dict[CellCoord, set[CellCoord]] = {}
        self._reverse_direct: dict[CellCoord, set[CellCoord]] = defaultdict(set)
        self._range_deps: dict[CellCoord, list[RangeBounds]] = {}
        self._ranges_by_sheet: dict[str, list[tuple[CellCoord, int, int, int, int]]] = defaultdict(list)

    def _canonical_sheet_name(self, sheet_name: str) -> str:
        target = sheet_name.casefold()
        for sheet in self.workbook.sheets:
            if sheet.name.casefold() == target:
                return sheet.name
        return sheet_name

    def _get_sheet(self, sheet_name: str) -> Worksheet | None:
        target = sheet_name.casefold()
        for sheet in self.workbook.sheets:
            if sheet.name.casefold() == target:
                return sheet
        return None

    def _unregister_formula(self, coord: CellCoord) -> None:
        self._formula_cells.discard(coord)
        self._ast_cache.pop(coord, None)

        old_direct = self._direct_deps.pop(coord, set())
        for dep in old_direct:
            rev = self._reverse_direct.get(dep)
            if rev is not None:
                rev.discard(coord)
                if not rev:
                    del self._reverse_direct[dep]

        old_ranges = self._range_deps.pop(coord, [])
        for target_sheet, *_ in old_ranges:
            entries = self._ranges_by_sheet.get(target_sheet)
            if entries is not None:
                self._ranges_by_sheet[target_sheet] = [
                    item for item in entries if item[0] != coord
                ]
                if not self._ranges_by_sheet[target_sheet]:
                    del self._ranges_by_sheet[target_sheet]

    def _register_or_update_cell(self, coord: CellCoord) -> bool:
        """Met à jour l'AST et les dépendances de coord. Retourne True si formule valide."""
        sheet_name, row, col = coord
        self._unregister_formula(coord)

        sheet = self._get_sheet(sheet_name)
        if sheet is None:
            return False
        cell = sheet.get_cell(row, col)
        if cell is None or cell.data_type != CellDataType.FORMULA:
            return False

        self._formula_cells.add(coord)
        try:
            ast = parse_formula(str(cell.raw_value))
        except FormulaSyntaxError as exc:
            cell.value = FormulaError("#SYNTAXE!", str(exc))
            return False

        self._ast_cache[coord] = ast
        direct_raw, ranges_raw = extract_dependencies(ast, sheet.name)

        direct_canon = {
            (self._canonical_sheet_name(s), r, c) for s, r, c in direct_raw
        }
        ranges_canon = [
            (self._canonical_sheet_name(s), r1, c1, r2, c2)
            for s, r1, c1, r2, c2 in ranges_raw
        ]

        self._direct_deps[coord] = direct_canon
        for dep in direct_canon:
            self._reverse_direct[dep].add(coord)

        if ranges_canon:
            self._range_deps[coord] = ranges_canon
            for s, r1, c1, r2, c2 in ranges_canon:
                self._ranges_by_sheet[s].append((coord, r1, c1, r2, c2))

        return True

    def _direct_dependents_of(self, coord: CellCoord) -> set[CellCoord]:
        sheet_name, row, col = coord
        dependents = set(self._reverse_direct.get(coord, set()))
        for formula_coord, r1, c1, r2, c2 in self._ranges_by_sheet.get(sheet_name, []):
            if r1 <= row <= r2 and c1 <= col <= c2:
                dependents.add(formula_coord)
        return dependents

    def rebuild_and_recalculate_all(self) -> list[CellCoord]:
        """Reconstruit tout le graphe de dépendances et recalcule chaque formule."""
        self._formula_cells.clear()
        self._ast_cache.clear()
        self._direct_deps.clear()
        self._reverse_direct.clear()
        self._range_deps.clear()
        self._ranges_by_sheet.clear()

        all_coords: list[CellCoord] = []
        for sheet in self.workbook.sheets:
            for (r, c), cell in sheet.cells.items():
                if cell.data_type == CellDataType.FORMULA:
                    coord = (sheet.name, r, c)
                    self._register_or_update_cell(coord)
                    all_coords.append(coord)

        return self._evaluate_subgraph(set(self._ast_cache.keys()))

    def recalculate_from(self, changed_coords: list[CellCoord]) -> list[CellCoord]:
        """Recalcule uniquement les cellules affectées par les coordonnées modifiées."""
        if not changed_coords:
            return []

        affected: set[CellCoord] = set()
        queue: deque[CellCoord] = deque()

        for raw_coord in changed_coords:
            coord = (self._canonical_sheet_name(raw_coord[0]), raw_coord[1], raw_coord[2])
            if self._register_or_update_cell(coord):
                if coord not in affected:
                    affected.add(coord)
                    queue.append(coord)
            else:
                # Même si la cellule modifiée n'est plus une formule (ou a une erreur syntaxique),
                # ses dépendants doivent être recalculés.
                for dep in self._direct_dependents_of(coord):
                    if dep not in affected and dep in self._ast_cache:
                        affected.add(dep)
                        queue.append(dep)

        while queue:
            cur = queue.popleft()
            for dep in self._direct_dependents_of(cur):
                if dep not in affected and dep in self._ast_cache:
                    affected.add(dep)
                    queue.append(dep)

        return self._evaluate_subgraph(affected)

    def _evaluate_subgraph(self, affected: set[CellCoord]) -> list[CellCoord]:
        if not affected:
            return []

        # Construit le sous-graphe orienté dépendance -> dépendant dans `affected`
        in_degree: dict[CellCoord, int] = {node: 0 for node in affected}
        adj: dict[CellCoord, list[CellCoord]] = defaultdict(list)

        for node in affected:
            deps_in_affected: set[CellCoord] = set()
            for d in self._direct_deps.get(node, set()):
                if d in affected:
                    deps_in_affected.add(d)
            for s, r1, c1, r2, c2 in self._range_deps.get(node, []):
                for cand in affected:
                    if cand[0] == s and r1 <= cand[1] <= r2 and c1 <= cand[2] <= c2:
                        deps_in_affected.add(cand)

            in_degree[node] = len(deps_in_affected)
            for dep in deps_in_affected:
                adj[dep].append(node)

        ready: deque[CellCoord] = deque(
            node for node, deg in in_degree.items() if deg == 0
        )
        evaluated: set[CellCoord] = set()
        updated: list[CellCoord] = []

        while ready:
            node = ready.popleft()
            evaluated.add(node)
            sheet_name, row, col = node
            sheet = self._get_sheet(sheet_name)
            ast = self._ast_cache.get(node)
            if sheet is not None and ast is not None:
                cell = sheet.get_cell(row, col)
                if cell is not None and cell.data_type == CellDataType.FORMULA:
                    new_val = self.formula_engine.evaluate_ast(
                        ast, self.resolver, sheet.name
                    )
                    if cell.value != new_val or type(cell.value) is not type(new_val):
                        cell.value = new_val
                    updated.append(node)

            for dependent in adj.get(node, []):
                in_degree[dependent] -= 1
                if in_degree[dependent] == 0:
                    ready.append(dependent)

        # Tout nœud non évalué appartient à un cycle ou dépend d'un cycle
        for node in affected - evaluated:
            sheet_name, row, col = node
            sheet = self._get_sheet(sheet_name)
            if sheet is not None:
                cell = sheet.get_cell(row, col)
                if cell is not None and cell.data_type == CellDataType.FORMULA:
                    cell.value = FormulaError(
                        "#CIRC!",
                        "Référence circulaire détectée dans la formule.",
                    )
                    updated.append(node)

        return updated
