"""Modèle de classeur (Workbook) et utilitaires de coordonnées."""

from __future__ import annotations

from pathlib import Path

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
