"""Feuille de calcul clairsemée (sparse) optimisée pour les grands tableaux."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

from .cell import Cell, CellDataType
from .conditional_format import ConditionalRule
from .formula_parser import shift_formula_references

if TYPE_CHECKING:
    from mini_excel.charts.chart_manager import ChartSpec


class Worksheet:
    """Représente une feuille de calcul individuelle."""

    DEFAULT_ROW_COUNT = 1000
    DEFAULT_COL_COUNT = 100
    DEFAULT_COL_WIDTH = 100
    DEFAULT_ROW_HEIGHT = 24

    def __init__(
        self,
        name: str,
        row_count: int = DEFAULT_ROW_COUNT,
        col_count: int = DEFAULT_COL_COUNT,
    ) -> None:
        if not name or not name.strip():
            raise ValueError("Le nom d'une feuille ne peut pas être vide.")
        if row_count < 1 or col_count < 1:
            raise ValueError("Les dimensions de la feuille doivent être positives.")

        self.name: str = name.strip()
        self.row_count: int = row_count
        self.col_count: int = col_count
        self.cells: dict[tuple[int, int], Cell] = {}
        self.col_widths: dict[int, int] = {}
        self.row_heights: dict[int, int] = {}
        self.active_cell: tuple[int, int] = (0, 0)
        self.charts: list[ChartSpec] = []
        self.conditional_formats: list[ConditionalRule] = []
        self.column_filters: dict[int, dict[str, Any]] = {}
        self.hidden_rows: set[int] = set()
        self.merged_ranges: list[tuple[int, int, int, int]] = []

    def _validate_coords(self, row: int, col: int) -> None:
        if row < 0 or col < 0:
            raise IndexError(f"Coordonnées négatives invalides : ({row}, {col})")

    def ensure_capacity(self, row: int, col: int) -> None:
        """Agrandit automatiquement les dimensions virtuelles si nécessaire."""
        self._validate_coords(row, col)
        if row >= self.row_count:
            self.row_count = row + 1
        if col >= self.col_count:
            self.col_count = col + 1

    def get_cell(self, row: int, col: int) -> Cell | None:
        """Retourne la cellule à (row, col) ou None si elle est vide."""
        self._validate_coords(row, col)
        return self.cells.get((row, col))

    def get_display_text(self, row: int, col: int) -> str:
        """Retourne le texte formaté pour l'affichage en grille."""
        cell = self.get_cell(row, col)
        return cell.display_text() if cell is not None else ""

    def get_edit_text(self, row: int, col: int) -> str:
        """Retourne le texte brut pour l'édition et la barre de formule."""
        cell = self.get_cell(row, col)
        return cell.edit_text() if cell is not None else ""

    def set_cell_input(self, row: int, col: int, raw_input: Any) -> Cell | None:
        """Analyse une saisie et met à jour ou supprime la cellule."""
        self.ensure_capacity(row, col)
        existing = self.cells.get((row, col))
        new_cell = Cell.from_input(raw_input)

        if existing is not None:
            new_cell.number_format = existing.number_format
            new_cell.style = dict(existing.style)

        if new_cell.is_empty():
            self.cells.pop((row, col), None)
            return None

        self.cells[(row, col)] = new_cell
        return new_cell

    def set_cell(self, row: int, col: int, cell: Cell | None) -> None:
        """Assigne directement un objet Cell (ou efface si vide/None)."""
        self.ensure_capacity(row, col)
        if cell is None or cell.is_empty():
            self.cells.pop((row, col), None)
        else:
            self.cells[(row, col)] = cell

    def clear_cell(self, row: int, col: int) -> bool:
        """Efface le contenu d'une cellule. Retourne True si la feuille a changé."""
        self._validate_coords(row, col)
        existing = self.cells.get((row, col))
        if existing is None:
            return False
        if not existing.style and existing.number_format is None:
            del self.cells[(row, col)]
            return True
        cleared = Cell(number_format=existing.number_format, style=dict(existing.style))
        if cleared.is_empty():
            del self.cells[(row, col)]
        else:
            self.cells[(row, col)] = cleared
        return True

    def clear_cells(self, coords: list[tuple[int, int]]) -> bool:
        """Efface un ensemble de cellules. Retourne True si au moins une a changé."""
        changed = False
        for row, col in coords:
            if self.clear_cell(row, col):
                changed = True
        return changed

    def _get_or_create_cell(self, row: int, col: int) -> Cell:
        self.ensure_capacity(row, col)
        existing = self.cells.get((row, col))
        if existing is None:
            existing = Cell()
            self.cells[(row, col)] = existing
        return existing

    def update_cell_style(self, row: int, col: int, **kwargs: Any) -> None:
        """Met à jour des propriétés de style sur une cellule (même vide)."""
        from .style import CellStyle

        cell = self._get_or_create_cell(row, col)
        style_obj = CellStyle.from_dict(cell.style)
        for key, value in kwargs.items():
            if hasattr(style_obj, key):
                setattr(style_obj, key, value)
        cell.style = style_obj.to_dict()
        if cell.is_empty():
            self.cells.pop((row, col), None)

    def set_cell_borders(
        self,
        row: int,
        col: int,
        borders: dict[str, dict[str, str]],
    ) -> None:
        """Définit les bordures d'une cellule."""
        self.update_cell_style(row, col, borders=borders)

    def set_cell_number_format(self, row: int, col: int, number_format: str | None) -> None:
        """Définit le format numérique/monétaire/date d'une cellule."""
        cell = self._get_or_create_cell(row, col)
        cell.number_format = None if number_format in (None, "", "general") else number_format
        if cell.is_empty():
            self.cells.pop((row, col), None)

    def clear_formatting(self, coords: list[tuple[int, int]]) -> bool:
        """Supprime uniquement la mise en forme et le format numérique des cellules."""
        changed = False
        for row, col in coords:
            self._validate_coords(row, col)
            cell = self.cells.get((row, col))
            if cell is None:
                continue
            if cell.style or cell.number_format is not None:
                cell.style = {}
                cell.number_format = None
                changed = True
                if cell.is_empty():
                    del self.cells[(row, col)]
        return changed

    def merged_range_at(self, row: int, col: int) -> tuple[int, int, int, int] | None:
        """Retourne la plage fusionnée (r1, c1, r2, c2) contenant (row, col), ou None."""
        for r1, c1, r2, c2 in self.merged_ranges:
            if r1 <= row <= r2 and c1 <= col <= c2:
                return (r1, c1, r2, c2)
        return None

    def merge_cells(self, r1: int, c1: int, r2: int, c2: int) -> bool:
        """Fusionne la plage rectangulaire (r1, c1, r2, c2)."""
        r1, r2 = min(r1, r2), max(r1, r2)
        c1, c2 = min(c1, c2), max(c1, c2)
        self._validate_coords(r1, c1)
        if r1 == r2 and c1 == c2:
            return False
        self.ensure_capacity(r2, c2)

        # Supprime les éventuelles fusions qui chevauchent la nouvelle plage
        self.unmerge_cells(r1, c1, r2, c2)

        # Si la cellule haut-gauche est vide, conserve la première valeur non vide de la plage
        top_left = self.get_cell(r1, c1)
        if top_left is None or top_left.is_empty():
            for r in range(r1, r2 + 1):
                found = False
                for c in range(c1, c2 + 1):
                    cand = self.get_cell(r, c)
                    if cand is not None and not cand.is_empty():
                        self.set_cell(r1, c1, cand.clone())
                        self.clear_cell(r, c)
                        found = True
                        break
                if found:
                    break

        self.merged_ranges.append((r1, c1, r2, c2))
        return True

    def unmerge_cells(self, r1: int, c1: int, r2: int, c2: int) -> int:
        """Scinde toutes les fusions intersectant (r1, c1, r2, c2)."""
        r1, r2 = min(r1, r2), max(r1, r2)
        c1, c2 = min(c1, c2), max(c1, c2)
        kept: list[tuple[int, int, int, int]] = []
        removed = 0
        for mr1, mc1, mr2, mc2 in self.merged_ranges:
            overlaps = not (mr2 < r1 or mr1 > r2 or mc2 < c1 or mc1 > c2)
            if overlaps:
                removed += 1
            else:
                kept.append((mr1, mc1, mr2, mc2))
        self.merged_ranges = kept
        return removed

    def insert_row(self, row_idx: int) -> None:
        """Insère une ligne vide à row_idx et décale les lignes suivantes vers le bas."""
        if row_idx < 0:
            raise IndexError("L'indice de ligne doit être positif ou nul.")

        new_cells: dict[tuple[int, int], Cell] = {}
        for (r, c), cell in self.cells.items():
            new_r = r + 1 if r >= row_idx else r
            if cell.data_type == CellDataType.FORMULA and isinstance(cell.raw_value, str):
                cell.raw_value = shift_formula_references(cell.raw_value, "row", row_idx, 1)
            new_cells[(new_r, c)] = cell
        self.cells = new_cells

        new_heights: dict[int, int] = {}
        for r, h in self.row_heights.items():
            new_r = r + 1 if r >= row_idx else r
            new_heights[new_r] = h
        self.row_heights = new_heights
        self.merged_ranges = [
            (
                mr1 + 1 if mr1 >= row_idx else mr1,
                mc1,
                mr2 + 1 if mr2 >= row_idx else mr2,
                mc2,
            )
            for mr1, mc1, mr2, mc2 in self.merged_ranges
        ]
        self.row_count += 1

    def delete_row(self, row_idx: int) -> None:
        """Supprime la ligne row_idx et remonte les lignes suivantes."""
        if row_idx < 0 or row_idx >= self.row_count:
            raise IndexError(f"Indice de ligne hors limites : {row_idx}")

        new_cells: dict[tuple[int, int], Cell] = {}
        for (r, c), cell in self.cells.items():
            if r == row_idx:
                continue
            new_r = r - 1 if r > row_idx else r
            if cell.data_type == CellDataType.FORMULA and isinstance(cell.raw_value, str):
                cell.raw_value = shift_formula_references(cell.raw_value, "row", row_idx, -1)
            new_cells[(new_r, c)] = cell
        self.cells = new_cells

        new_heights: dict[int, int] = {}
        for r, h in self.row_heights.items():
            if r == row_idx:
                continue
            new_r = r - 1 if r > row_idx else r
            new_heights[new_r] = h
        self.row_heights = new_heights

        if self.row_count > 1:
            self.row_count -= 1
        updated_merges: list[tuple[int, int, int, int]] = []
        for mr1, mc1, mr2, mc2 in self.merged_ranges:
            if mr1 == row_idx and mr2 == row_idx:
                continue
            nr1 = mr1 - 1 if mr1 > row_idx else mr1
            nr2 = mr2 - 1 if mr2 >= row_idx else mr2
            if nr2 >= nr1 and (nr2 > nr1 or mc2 > mc1):
                updated_merges.append((nr1, mc1, nr2, mc2))
        self.merged_ranges = updated_merges
        active_r, active_c = self.active_cell
        self.active_cell = (min(active_r, self.row_count - 1), active_c)

    def insert_col(self, col_idx: int) -> None:
        """Insère une colonne vide à col_idx et décale les colonnes suivantes à droite."""
        if col_idx < 0:
            raise IndexError("L'indice de colonne doit être positif ou nul.")

        new_cells: dict[tuple[int, int], Cell] = {}
        for (r, c), cell in self.cells.items():
            new_c = c + 1 if c >= col_idx else c
            if cell.data_type == CellDataType.FORMULA and isinstance(cell.raw_value, str):
                cell.raw_value = shift_formula_references(cell.raw_value, "col", col_idx, 1)
            new_cells[(r, new_c)] = cell
        self.cells = new_cells

        new_widths: dict[int, int] = {}
        for c, w in self.col_widths.items():
            new_c = c + 1 if c >= col_idx else c
            new_widths[new_c] = w
        self.col_widths = new_widths
        self.merged_ranges = [
            (
                mr1,
                mc1 + 1 if mc1 >= col_idx else mc1,
                mr2,
                mc2 + 1 if mc2 >= col_idx else mc2,
            )
            for mr1, mc1, mr2, mc2 in self.merged_ranges
        ]
        self.col_count += 1

    def delete_col(self, col_idx: int) -> None:
        """Supprime la colonne col_idx et décale les colonnes suivantes à gauche."""
        if col_idx < 0 or col_idx >= self.col_count:
            raise IndexError(f"Indice de colonne hors limites : {col_idx}")

        new_cells: dict[tuple[int, int], Cell] = {}
        for (r, c), cell in self.cells.items():
            if c == col_idx:
                continue
            new_c = c - 1 if c > col_idx else c
            if cell.data_type == CellDataType.FORMULA and isinstance(cell.raw_value, str):
                cell.raw_value = shift_formula_references(cell.raw_value, "col", col_idx, -1)
            new_cells[(r, new_c)] = cell
        self.cells = new_cells

        new_widths: dict[int, int] = {}
        for c, w in self.col_widths.items():
            if c == col_idx:
                continue
            new_c = c - 1 if c > col_idx else c
            new_widths[new_c] = w
        self.col_widths = new_widths

        if self.col_count > 1:
            self.col_count -= 1
        updated_merges_c: list[tuple[int, int, int, int]] = []
        for mr1, mc1, mr2, mc2 in self.merged_ranges:
            if mc1 == col_idx and mc2 == col_idx:
                continue
            nc1 = mc1 - 1 if mc1 > col_idx else mc1
            nc2 = mc2 - 1 if mc2 >= col_idx else mc2
            if nc2 >= nc1 and (mr2 > mr1 or nc2 > nc1):
                updated_merges_c.append((mr1, nc1, mr2, nc2))
        self.merged_ranges = updated_merges_c
        active_r, active_c = self.active_cell
        self.active_cell = (active_r, min(active_c, self.col_count - 1))

    def set_col_width(self, col_idx: int, width: int) -> None:
        """Enregistre la largeur d'une colonne en pixels."""
        if col_idx >= 0 and width > 0:
            self.col_widths[col_idx] = width

    def set_row_height(self, row_idx: int, height: int) -> None:
        """Enregistre la hauteur d'une ligne en pixels."""
        if row_idx >= 0 and height > 0:
            self.row_heights[row_idx] = height

    def used_bounds(self) -> tuple[int, int]:
        """Retourne (max_row, max_col) des cellules renseignées, ou (-1, -1) si vide."""
        if not self.cells:
            return (-1, -1)
        max_row = max(r for r, _ in self.cells)
        max_col = max(c for _, c in self.cells)
        return (max_row, max_col)

    def clone(self, new_name: str) -> Worksheet:
        """Duplique la feuille avec toutes ses cellules et dimensions."""
        copied = Worksheet(
            name=new_name,
            row_count=self.row_count,
            col_count=self.col_count,
        )
        copied.cells = {coord: cell.clone() for coord, cell in self.cells.items()}
        copied.col_widths = dict(self.col_widths)
        copied.row_heights = dict(self.row_heights)
        copied.active_cell = self.active_cell
        from mini_excel.charts.chart_manager import ChartSpec

        copied.charts = [ChartSpec.from_dict(ch.to_dict()) for ch in self.charts]
        copied.conditional_formats = [
            ConditionalRule.from_dict(r.to_dict()) for r in self.conditional_formats
        ]
        copied.column_filters = {
            k: dict(v) for k, v in self.column_filters.items()
        }
        copied.hidden_rows = set(self.hidden_rows)
        copied.merged_ranges = list(self.merged_ranges)
        return copied
