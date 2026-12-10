"""Modèle de classeur (Workbook), coordonnées et intégration du moteur de calcul."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from .calculation import CalculationEngine, CellCoord
from .macros import MacroDefinition
from .worksheet import Worksheet


def col_index_to_letter(col_idx: int) -> str:
    """Convertit un indice de colonne 0-indexé en lettre Excel (0 -> A, 26 -> AA)."""
    if col_idx < 0:
        raise ValueError("L'indice de colonne doit être >= 0.")
    result: list[str] = []
    n = col_idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        result.append(chr(ord("A") + rem))
    return "".join(reversed(result))


def letter_to_col_index(letters: str) -> int:
    """Convertit une lettre de colonne Excel en indice 0-indexé (A -> 0, AA -> 26)."""
    clean = letters.strip().upper()
    if not clean or not clean.isalpha():
        raise ValueError(f"Référence de colonne invalide : {letters!r}")
    index = 0
    for ch in clean:
        index = index * 26 + (ord(ch) - ord("A") + 1)
    return index - 1


def cell_ref(row: int, col: int) -> str:
    """Retourne l'adresse Excel d'une cellule 0-indexée (ex. (0, 0) -> 'A1')."""
    if row < 0 or col < 0:
        raise ValueError(f"Coordonnées invalides : ({row}, {col})")
    return f"{col_index_to_letter(col)}{row + 1}"


class Workbook:
    """Représente un classeur Mini-Excel contenant une ou plusieurs feuilles."""

    def __init__(self, initial_sheet_name: str = "Feuille 1") -> None:
        self.sheets: list[Worksheet] = [Worksheet(initial_sheet_name)]
        self.active_sheet_index: int = 0
        self.file_path: Path | None = None
        self.modified: bool = False
        self.macros: list[MacroDefinition] = []
        self.calculation_engine = CalculationEngine(self)

    @property
    def active_sheet(self) -> Worksheet:
        """Retourne la feuille actuellement active."""
        return self.sheets[self.active_sheet_index]

    def set_active_sheet(self, index: int) -> Worksheet:
        """Sélectionne la feuille active par son indice."""
        if not 0 <= index < len(self.sheets):
            raise IndexError(f"Indice de feuille invalide : {index}")
        self.active_sheet_index = index
        return self.sheets[index]

    def set_cell_input(
        self,
        row: int,
        col: int,
        raw_input: Any,
        sheet_index: int | None = None,
    ) -> list[CellCoord]:
        """Met à jour une cellule et recalcule uniquement ses dépendants."""
        target_sheet = (
            self.active_sheet if sheet_index is None else self.sheets[sheet_index]
        )
        target_sheet.set_cell_input(row, col, raw_input)
        self.modified = True
        return self.calculation_engine.recalculate_from([(target_sheet.name, row, col)])

    def clear_cells(
        self,
        coords: list[tuple[int, int]],
        sheet_index: int | None = None,
    ) -> list[CellCoord]:
        """Efface un ensemble de cellules et recalcule les formules impactées."""
        target_sheet = (
            self.active_sheet if sheet_index is None else self.sheets[sheet_index]
        )
        if not target_sheet.clear_cells(coords):
            return []
        self.modified = True
        return self.calculation_engine.recalculate_from(
            [(target_sheet.name, r, c) for r, c in coords]
        )

    def recalculate_all(self) -> list[CellCoord]:
        """Reconstruit le graphe et recalcule toutes les formules du classeur."""
        return self.calculation_engine.rebuild_and_recalculate_all()

    def apply_style(
        self,
        coords: list[tuple[int, int]],
        sheet_index: int | None = None,
        **style_updates: Any,
    ) -> None:
        """Applique des attributs de style à une sélection de cellules."""
        if not coords:
            return
        target = self.active_sheet if sheet_index is None else self.sheets[sheet_index]
        for row, col in coords:
            target.update_cell_style(row, col, **style_updates)
        self.modified = True

    def apply_number_format(
        self,
        coords: list[tuple[int, int]],
        number_format: str | None,
        sheet_index: int | None = None,
    ) -> None:
        """Applique un format numérique/date/monétaire à une sélection."""
        if not coords:
            return
        target = self.active_sheet if sheet_index is None else self.sheets[sheet_index]
        for row, col in coords:
            target.set_cell_number_format(row, col, number_format)
        self.modified = True

    def apply_border_preset(
        self,
        coords: list[tuple[int, int]],
        preset: str,
        color: str = "#1e293b",
        line_style: str = "thin",
        sheet_index: int | None = None,
    ) -> None:
        """Applique un préréglage de bordures ('all', 'outline', 'bottom', 'none')."""
        if not coords:
            return
        target = self.active_sheet if sheet_index is None else self.sheets[sheet_index]
        spec = {"style": line_style, "color": color}
        min_r = min(r for r, _ in coords)
        max_r = max(r for r, _ in coords)
        min_c = min(c for _, c in coords)
        max_c = max(c for _, c in coords)

        for r, c in coords:
            existing = target.get_cell(r, c)
            borders = dict(existing.style.get("borders", {})) if existing else {}
            if preset == "none":
                borders = {}
            elif preset == "all":
                borders = {
                    "top": dict(spec),
                    "bottom": dict(spec),
                    "left": dict(spec),
                    "right": dict(spec),
                }
            elif preset == "bottom":
                borders["bottom"] = dict(spec)
            elif preset == "outline":
                if r == min_r:
                    borders["top"] = dict(spec)
                if r == max_r:
                    borders["bottom"] = dict(spec)
                if c == min_c:
                    borders["left"] = dict(spec)
                if c == max_c:
                    borders["right"] = dict(spec)
            target.set_cell_borders(r, c, borders)
        self.modified = True

    def clear_formatting(
        self,
        coords: list[tuple[int, int]],
        sheet_index: int | None = None,
    ) -> bool:
        """Efface la mise en forme des cellules sélectionnées."""
        target = self.active_sheet if sheet_index is None else self.sheets[sheet_index]
        changed = target.clear_formatting(coords)
        if changed:
            self.modified = True
        return changed

    def _generate_unique_sheet_name(self, base: str = "Feuille") -> str:
        existing = {s.name.casefold() for s in self.sheets}
        counter = len(self.sheets) + 1
        candidate = f"{base} {counter}"
        while candidate.casefold() in existing:
            counter += 1
            candidate = f"{base} {counter}"
        return candidate

    def add_sheet(self, name: str | None = None, activate: bool = True) -> Worksheet:
        """Ajoute une nouvelle feuille au classeur."""
        if name is None:
            final_name = self._generate_unique_sheet_name()
        else:
            final_name = name.strip()
            if not final_name:
                raise ValueError("Le nom de la feuille ne peut pas être vide.")
            if any(s.name.casefold() == final_name.casefold() for s in self.sheets):
                raise ValueError(f"Une feuille nommée '{final_name}' existe déjà.")

        sheet = Worksheet(final_name)
        self.sheets.append(sheet)
        if activate:
            self.active_sheet_index = len(self.sheets) - 1
        self.modified = True
        self.recalculate_all()
        return sheet

    def rename_sheet(self, index: int, new_name: str) -> None:
        """Renomme la feuille située à l'indice donné."""
        if not 0 <= index < len(self.sheets):
            raise IndexError(f"Indice de feuille invalide : {index}")
        clean = new_name.strip()
        if not clean:
            raise ValueError("Le nom de la feuille ne peut pas être vide.")
        for i, sheet in enumerate(self.sheets):
            if i != index and sheet.name.casefold() == clean.casefold():
                raise ValueError(f"Une feuille nommée '{clean}' existe déjà.")
        if self.sheets[index].name != clean:
            self.sheets[index].name = clean
            self.modified = True
            self.recalculate_all()

    def duplicate_sheet(self, index: int) -> Worksheet:
        """Duplique la feuille à l'indice donné et l'insère juste après."""
        if not 0 <= index < len(self.sheets):
            raise IndexError(f"Indice de feuille invalide : {index}")
        source = self.sheets[index]
        existing = {s.name.casefold() for s in self.sheets}
        candidate = f"{source.name} (copie)"
        suffix = 2
        while candidate.casefold() in existing:
            candidate = f"{source.name} (copie {suffix})"
            suffix += 1

        copied = source.clone(candidate)
        insert_pos = index + 1
        self.sheets.insert(insert_pos, copied)
        self.active_sheet_index = insert_pos
        self.modified = True
        self.recalculate_all()
        return copied

    def remove_sheet(self, index: int) -> None:
        """Supprime une feuille (impossible s'il n'en reste qu'une)."""
        if not 0 <= index < len(self.sheets):
            raise IndexError(f"Indice de feuille invalide : {index}")
        if len(self.sheets) <= 1:
            raise ValueError("Un classeur doit contenir au moins une feuille.")

        self.sheets.pop(index)
        if self.active_sheet_index >= len(self.sheets):
            self.active_sheet_index = len(self.sheets) - 1
        elif index < self.active_sheet_index:
            self.active_sheet_index -= 1
        self.modified = True
        self.recalculate_all()

    def move_sheet(self, from_index: int, to_index: int) -> None:
        """Déplace une feuille d'une position à une autre."""
        if not 0 <= from_index < len(self.sheets) or not 0 <= to_index < len(self.sheets):
            raise IndexError("Indice de déplacement de feuille invalide.")
        if from_index == to_index:
            return

        active_sheet = self.sheets[self.active_sheet_index]
        sheet = self.sheets.pop(from_index)
        self.sheets.insert(to_index, sheet)
        self.active_sheet_index = self.sheets.index(active_sheet)
        self.modified = True

    def upsert_macro(self, macro: MacroDefinition) -> MacroDefinition:
        """Ajoute ou met à jour une macro attachée à ce classeur."""
        stored = macro.clone(new_scope="workbook")
        for idx, existing in enumerate(self.macros):
            if (
                existing.macro_id == stored.macro_id
                or existing.name.casefold() == stored.name.casefold()
            ):
                stored.macro_id = existing.macro_id
                self.macros[idx] = stored
                self.modified = True
                return stored
        self.macros.append(stored)
        self.modified = True
        return stored

    def remove_macro(self, macro_id: str) -> bool:
        """Supprime une macro du classeur par son identifiant."""
        before = len(self.macros)
        self.macros = [m for m in self.macros if m.macro_id != macro_id]
        if len(self.macros) != before:
            self.modified = True
            return True
        return False

    def find_macro(self, name: str) -> MacroDefinition | None:
        """Recherche une macro du classeur par son nom (insensible à la casse)."""
        target = name.strip().casefold()
        for macro in self.macros:
            if macro.name.casefold() == target:
                return macro
        return None
