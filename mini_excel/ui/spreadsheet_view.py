"""Vue grille du tableur basée sur QTableView."""

from __future__ import annotations

from typing import Any

from PySide6.QtCore import QItemSelection, Qt, Signal
from PySide6.QtGui import QContextMenuEvent, QKeyEvent, QMouseEvent
from PySide6.QtWidgets import QAbstractItemView, QHeaderView, QMenu, QTableView

from mini_excel.core.worksheet import Worksheet
from mini_excel.ui.cell_delegate import CellBorderDelegate
from mini_excel.ui.spreadsheet_model import SpreadsheetModel


class SpreadsheetView(QTableView):
    """Grille principale de Mini-Excel avec redimensionnement, fusions et raccourcis."""

    activeCellChanged = Signal(int, int)
    geometryModified = Signal()
    copyRequested = Signal()
    cutRequested = Signal()
    pasteRequested = Signal()
    mergeRequested = Signal()
    unmergeRequested = Signal()
    formatRequested = Signal()
    insertRowRequested = Signal()
    deleteRowRequested = Signal()
    insertColRequested = Signal()
    deleteColRequested = Signal()
    rangeMoveRequested = Signal(int, int, int, int, int, int)

    def __init__(self, model: SpreadsheetModel, parent: Any = None) -> None:
        super().__init__(parent)
        self._syncing_headers = False
        self._drag_source_box: tuple[int, int, int, int] | None = None

        self.setModel(model)
        self.setItemDelegate(CellBorderDelegate(self))
        self.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)
        self.setEditTriggers(
            QAbstractItemView.EditTrigger.DoubleClicked
            | QAbstractItemView.EditTrigger.EditKeyPressed
            | QAbstractItemView.EditTrigger.AnyKeyPressed
        )
        self.setAlternatingRowColors(False)
        self.setShowGrid(True)
        self.setWordWrap(False)
        self.setCornerButtonEnabled(True)

        h_header = self.horizontalHeader()
        h_header.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        h_header.setDefaultSectionSize(Worksheet.DEFAULT_COL_WIDTH)
        h_header.setMinimumSectionSize(32)
        h_header.setHighlightSections(True)
        h_header.sectionResized.connect(self._on_column_resized)

        v_header = self.verticalHeader()
        v_header.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        v_header.setDefaultSectionSize(Worksheet.DEFAULT_ROW_HEIGHT)
        v_header.setMinimumSectionSize(18)
        v_header.setDefaultAlignment(Qt.AlignmentFlag.AlignCenter)
        v_header.setHighlightSections(True)
        v_header.sectionResized.connect(self._on_row_resized)

        if self.selectionModel() is not None:
            self.selectionModel().currentChanged.connect(self._on_current_changed)
            self.selectionModel().selectionChanged.connect(self._on_selection_changed)

    def apply_sheet_dimensions(self, worksheet: Worksheet) -> None:
        """Applique les largeurs de colonnes et hauteurs de lignes enregistrées."""
        self._syncing_headers = True
        try:
            h_header = self.horizontalHeader()
            for col in range(worksheet.col_count):
                width = worksheet.col_widths.get(col, Worksheet.DEFAULT_COL_WIDTH)
                if h_header.sectionSize(col) != width:
                    h_header.resizeSection(col, width)

            v_header = self.verticalHeader()
            for row in range(worksheet.row_count):
                height = worksheet.row_heights.get(row, Worksheet.DEFAULT_ROW_HEIGHT)
                if v_header.sectionSize(row) != height:
                    v_header.resizeSection(row, height)

            r, c = worksheet.active_cell
            model = self.model()
            if model is not None:
                idx = model.index(
                    max(0, min(r, model.rowCount() - 1)),
                    max(0, min(c, model.columnCount() - 1)),
                )
                self.setCurrentIndex(idx)
                self.scrollTo(idx)
        finally:
            self._syncing_headers = False

    def _on_column_resized(self, logical_index: int, _old_size: int, new_size: int) -> None:
        if self._syncing_headers:
            return
        model = self.model()
        if isinstance(model, SpreadsheetModel):
            model.worksheet.set_col_width(logical_index, new_size)
            self.geometryModified.emit()

    def _on_row_resized(self, logical_index: int, _old_size: int, new_size: int) -> None:
        if self._syncing_headers:
            return
        model = self.model()
        if isinstance(model, SpreadsheetModel):
            model.worksheet.set_row_height(logical_index, new_size)
            self.geometryModified.emit()

    def _on_current_changed(self, current: Any, _previous: Any) -> None:
        if current.isValid():
            model = self.model()
            if isinstance(model, SpreadsheetModel):
                model.worksheet.active_cell = (current.row(), current.column())
            self.activeCellChanged.emit(current.row(), current.column())

    def _on_selection_changed(
        self,
        _selected: QItemSelection,
        _deselected: QItemSelection,
    ) -> None:
        current = self.currentIndex()
        if current.isValid():
            self.activeCellChanged.emit(current.row(), current.column())

    def edit_current_cell(self) -> None:
        """Passe la cellule active en mode édition (F2)."""
        current = self.currentIndex()
        if current.isValid():
            self.edit(current)

    def selected_coords(self) -> list[tuple[int, int]]:
        """Retourne la liste dédupliquée des coordonnées (row, col) sélectionnées."""
        if self.selectionModel() is not None:
            indexes = self.selectionModel().selectedIndexes()
            if indexes:
                seen: dict[tuple[int, int], None] = {}
                for idx in indexes:
                    if idx.isValid():
                        seen[(idx.row(), idx.column())] = None
                return list(seen.keys())
        current = self.currentIndex()
        if current.isValid():
            return [(current.row(), current.column())]
        return []

    def selected_bounding_box(self) -> tuple[int, int, int, int]:
        """Retourne (r1, c1, r2, c2) englobant la sélection courante."""
        coords = self.selected_coords()
        if not coords:
            return (0, 0, 0, 0)
        return (
            min(r for r, _ in coords),
            min(c for _, c in coords),
            max(r for r, _ in coords),
            max(c for _, c in coords),
        )

    def sync_hidden_rows(self, worksheet: Worksheet) -> None:
        """Synchronise le masquage des lignes filtrées sur QTableView."""
        max_row, _ = worksheet.used_bounds()
        limit = max(max_row + 1, worksheet.row_count)
        for r in range(limit):
            self.setRowHidden(r, r in worksheet.hidden_rows)

    def sync_merged_cells(self, worksheet: Worksheet) -> None:
        """Synchronise les plages fusionnées sur la vue QTableView."""
        self.clearSpans()
        for r1, c1, r2, c2 in worksheet.merged_ranges:
            row_span = max(1, r2 - r1 + 1)
            col_span = max(1, c2 - c1 + 1)
            if row_span > 1 or col_span > 1:
                self.setSpan(r1, c1, row_span, col_span)

    def clear_selection(self) -> bool:
        """Efface le contenu des cellules sélectionnées."""
        model = self.model()
        if not isinstance(model, SpreadsheetModel) or self.selectionModel() is None:
            return False
        indexes = self.selectionModel().selectedIndexes()
        if not indexes:
            current = self.currentIndex()
            if current.isValid():
                indexes = [current]
        return model.clear_indexes(indexes)

    def mousePressEvent(self, event: QMouseEvent) -> None:  # noqa: N802
        if (
            event.button() == Qt.MouseButton.LeftButton
            and (event.modifiers() & Qt.KeyboardModifier.AltModifier)
            and self.state() != QAbstractItemView.State.EditingState
        ):
            idx = self.indexAt(event.position().toPoint())
            if idx.isValid():
                box = self.selected_bounding_box()
                r1, c1, r2, c2 = box
                if r1 <= idx.row() <= r2 and c1 <= idx.column() <= c2:
                    self._drag_source_box = box
                else:
                    self._drag_source_box = (idx.row(), idx.column(), idx.row(), idx.column())
                self.setCursor(Qt.CursorShape.ClosedHandCursor)
                event.accept()
                return
        super().mousePressEvent(event)

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:  # noqa: N802
        if self._drag_source_box is not None:
            src_r1, src_c1, src_r2, src_c2 = self._drag_source_box
            self._drag_source_box = None
            self.unsetCursor()
            dst_idx = self.indexAt(event.position().toPoint())
            if dst_idx.isValid() and (dst_idx.row() != src_r1 or dst_idx.column() != src_c1):
                self.rangeMoveRequested.emit(
                    src_r1,
                    src_c1,
                    src_r2,
                    src_c2,
                    dst_idx.row(),
                    dst_idx.column(),
                )
            event.accept()
            return
        super().mouseReleaseEvent(event)

    def contextMenuEvent(self, event: QContextMenuEvent) -> None:  # noqa: N802
        menu = QMenu(self)
        act_cut = menu.addAction("Couper\tCtrl+X")
        act_copy = menu.addAction("Copier\tCtrl+C")
        act_paste = menu.addAction("Coller\tCtrl+V")
        menu.addSeparator()
        act_clear = menu.addAction("Effacer le contenu\tSuppr")
        act_fmt = menu.addAction("Format de cellule...\tCtrl+1")
        menu.addSeparator()
        act_merge = menu.addAction("Fusionner les cellules")
        act_unmerge = menu.addAction("Scinder les cellules")
        menu.addSeparator()
        act_ins_r = menu.addAction("Insérer une ligne")
        act_del_r = menu.addAction("Supprimer la ligne")
        act_ins_c = menu.addAction("Insérer une colonne")
        act_del_c = menu.addAction("Supprimer la colonne")

        chosen = menu.exec(event.globalPos())
        if chosen == act_cut:
            self.cutRequested.emit()
        elif chosen == act_copy:
            self.copyRequested.emit()
        elif chosen == act_paste:
            self.pasteRequested.emit()
        elif chosen == act_clear:
            self.clear_selection()
        elif chosen == act_fmt:
            self.formatRequested.emit()
        elif chosen == act_merge:
            self.mergeRequested.emit()
        elif chosen == act_unmerge:
            self.unmergeRequested.emit()
        elif chosen == act_ins_r:
            self.insertRowRequested.emit()
        elif chosen == act_del_r:
            self.deleteRowRequested.emit()
        elif chosen == act_ins_c:
            self.insertColRequested.emit()
        elif chosen == act_del_c:
            self.deleteColRequested.emit()

    def keyPressEvent(self, event: QKeyEvent) -> None:  # noqa: N802
        if self.state() != QAbstractItemView.State.EditingState:
            if event.key() in (Qt.Key.Key_Delete, Qt.Key.Key_Backspace):
                self.clear_selection()
                event.accept()
                return
            if event.key() == Qt.Key.Key_F2:
                self.edit_current_cell()
                event.accept()
                return
        super().keyPressEvent(event)
