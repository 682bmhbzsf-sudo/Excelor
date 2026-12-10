"""Gestionnaire d'historique Annuler / Rétablir (Undo / Redo) pour Mini-Excel."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from mini_excel.core.macros import MacroDefinition
    from mini_excel.core.workbook import Workbook
    from mini_excel.core.worksheet import Worksheet


@dataclass(slots=True)
class WorkbookSnapshot:
    """Instantané complet d'un classeur avant ou après une modification."""

    sheets: list[Worksheet]
    active_sheet_index: int
    description: str
    macros: list[MacroDefinition] = field(default_factory=list)


def _capture_snapshot(workbook: Workbook, description: str) -> WorkbookSnapshot:
    return WorkbookSnapshot(
        sheets=[sheet.clone(sheet.name) for sheet in workbook.sheets],
        active_sheet_index=workbook.active_sheet_index,
        description=description,
        macros=[m.clone() for m in getattr(workbook, "macros", [])],
    )


def _restore_snapshot(workbook: Workbook, snap: WorkbookSnapshot) -> None:
    workbook.sheets = [sheet.clone(sheet.name) for sheet in snap.sheets]
    workbook.active_sheet_index = max(
        0, min(snap.active_sheet_index, len(workbook.sheets) - 1)
    )
    workbook.macros = [m.clone() for m in snap.macros]
    workbook.recalculate_all()
    workbook.modified = True


class HistoryManager:
    """Pile bornée d'annulation et de rétablissement indépendante de Qt."""

    def __init__(self, max_steps: int = 50) -> None:
        self.max_steps = max(1, max_steps)
        self._undo_stack: list[WorkbookSnapshot] = []
        self._redo_stack: list[WorkbookSnapshot] = []

    @property
    def can_undo(self) -> bool:
        return bool(self._undo_stack)

    @property
    def can_redo(self) -> bool:
        return bool(self._redo_stack)

    @property
    def undo_description(self) -> str:
        return self._undo_stack[-1].description if self._undo_stack else ""

    @property
    def redo_description(self) -> str:
        return self._redo_stack[-1].description if self._redo_stack else ""

    def clear(self) -> None:
        """Réinitialise tout l'historique (par ex. lors de l'ouverture d'un fichier)."""
        self._undo_stack.clear()
        self._redo_stack.clear()

    def record(self, workbook: Workbook, description: str = "Modification") -> None:
        """Enregistre l'état courant du classeur avant une opération modificatrice."""
        self._undo_stack.append(_capture_snapshot(workbook, description))
        if len(self._undo_stack) > self.max_steps:
            del self._undo_stack[0]
        self._redo_stack.clear()

    def undo(self, workbook: Workbook) -> str | None:
        """Annule la dernière opération et retourne sa description (ou None)."""
        if not self._undo_stack:
            return None
        prev_snap = self._undo_stack.pop()
        self._redo_stack.append(_capture_snapshot(workbook, prev_snap.description))
        if len(self._redo_stack) > self.max_steps:
            del self._redo_stack[0]
        _restore_snapshot(workbook, prev_snap)
        return prev_snap.description

    def redo(self, workbook: Workbook) -> str | None:
        """Rétablit la dernière opération annulée et retourne sa description (ou None)."""
        if not self._redo_stack:
            return None
        next_snap = self._redo_stack.pop()
        self._undo_stack.append(_capture_snapshot(workbook, next_snap.description))
        if len(self._undo_stack) > self.max_steps:
            del self._undo_stack[0]
        _restore_snapshot(workbook, next_snap)
        return next_snap.description
