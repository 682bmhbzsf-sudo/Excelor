"""Vue grille du tableur basée sur QTableView."""

from __future__ import annotations

from typing import Any

from PySide6.QtCore import QItemSelection, QPoint, QRect, Qt, Signal
from PySide6.QtGui import (
    QColor,
    QContextMenuEvent,
    QKeyEvent,
    QMouseEvent,
    QPainter,
    QPaintEvent,
    QPen,
)
from PySide6.QtWidgets import QAbstractItemView, QHeaderView, QMenu, QTableView, QToolTip

from mini_excel.core.clipboard import preview_autofill_last_value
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
    fillRangeRequested = Signal(int, int, int, int, int, int, int, int, bool)
    fillDownRequested = Signal()

    def __init__(self, model: SpreadsheetModel, parent: Any = None) -> None:
        super().__init__(parent)
        self._syncing_headers = False
        self._drag_source_box: tuple[int, int, int, int] | None = None
        self._fill_source_box: tuple[int, int, int, int] | None = None
        self._fill_target_box: tuple[int, int, int, int] | None = None
        self._fill_copy_only: bool = False

        self.setModel(model)
        self.setItemDelegate(CellBorderDelegate(self))
        self.setMouseTracking(True)
        self.viewport().setMouseTracking(True)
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
        self.viewport().update()

    def _on_selection_changed(
        self,
        _selected: QItemSelection,
        _deselected: QItemSelection,
    ) -> None:
        current = self.currentIndex()
        if current.isValid():
            self.activeCellChanged.emit(current.row(), current.column())
        self.viewport().update()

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

    def _selection_viewport_rect(self, box: tuple[int, int, int, int]) -> QRect:
        model = self.model()
        if model is None:
            return QRect()
        r1, c1, r2, c2 = box
        tl = self.visualRect(model.index(r1, c1))
        br = self.visualRect(model.index(r2, c2))
        if not tl.isValid() or not br.isValid():
            return QRect()
        return tl.united(br)

    def _fill_handle_rect(self) -> QRect:
        if self.state() == QAbstractItemView.State.EditingState:
            return QRect()
        rect = self._selection_viewport_rect(self.selected_bounding_box())
        if not rect.isValid() or rect.isEmpty():
            return QRect()
        vp = self.viewport().rect()
        cx = min(rect.right(), vp.right() - 4)
        cy = min(rect.bottom(), vp.bottom() - 4)
        return QRect(cx - 4, cy - 4, 8, 8)

    def _is_over_fill_handle(self, pos: QPoint) -> bool:
        handle = self._fill_handle_rect()
        if not handle.isValid() or handle.isEmpty():
            return False
        return handle.adjusted(-4, -4, 4, 4).contains(pos)

    @staticmethod
    def _compute_fill_target_box(
        src: tuple[int, int, int, int],
        row: int,
        col: int,
    ) -> tuple[int, int, int, int]:
        sr1, sc1, sr2, sc2 = src
        down_ext = max(0, row - sr2)
        up_ext = max(0, sr1 - row)
        right_ext = max(0, col - sc2)
        left_ext = max(0, sc1 - col)
        v_ext = max(down_ext, up_ext)
        h_ext = max(right_ext, left_ext)
        if v_ext == 0 and h_ext == 0:
            return src
        if v_ext >= h_ext:
            if down_ext >= up_ext and down_ext > 0:
                return (sr1, sc1, row, sc2)
            if up_ext > 0:
                return (row, sc1, sr2, sc2)
        else:
            if right_ext >= left_ext and right_ext > 0:
                return (sr1, sc1, sr2, col)
            if left_ext > 0:
                return (sr1, col, sr2, sc2)
        return src

    def paintEvent(self, event: QPaintEvent) -> None:  # noqa: N802
        super().paintEvent(event)
        if self.state() == QAbstractItemView.State.EditingState:
            return

        painter = QPainter(self.viewport())
        try:
            if self._fill_source_box is not None and self._fill_target_box is not None:
                preview_rect = self._selection_viewport_rect(self._fill_target_box)
                if preview_rect.isValid() and not preview_rect.isEmpty():
                    adj = preview_rect.adjusted(1, 1, -1, -1)
                    painter.fillRect(adj, QColor(37, 99, 235, 22))
                    pen = QPen(QColor("#2563eb"), 2, Qt.PenStyle.DashLine)
                    painter.setPen(pen)
                    painter.drawRect(adj)

            sel_rect = self._selection_viewport_rect(self.selected_bounding_box())
            if sel_rect.isValid() and not sel_rect.isEmpty():
                border_rect = sel_rect.adjusted(1, 1, -1, -1)
                painter.setPen(QPen(QColor("#1d4ed8"), 2, Qt.PenStyle.SolidLine))
                painter.drawRect(border_rect)

                handle = self._fill_handle_rect()
                if handle.isValid() and not handle.isEmpty():
                    painter.fillRect(handle.adjusted(-1, -1, 1, 1), QColor("#ffffff"))
                    painter.fillRect(handle, QColor("#1d4ed8"))
        finally:
            painter.end()

    def mousePressEvent(self, event: QMouseEvent) -> None:  # noqa: N802
        if (
            event.button() == Qt.MouseButton.LeftButton
            and self.state() != QAbstractItemView.State.EditingState
            and self._is_over_fill_handle(event.position().toPoint())
        ):
            box = self.selected_bounding_box()
            self._fill_source_box = box
            self._fill_target_box = box
            self._fill_copy_only = bool(event.modifiers() & Qt.KeyboardModifier.ControlModifier)
            self.viewport().setCursor(Qt.CursorShape.CrossCursor)
            self.viewport().update()
            event.accept()
            return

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

    def mouseMoveEvent(self, event: QMouseEvent) -> None:  # noqa: N802
        if self._fill_source_box is not None:
            self._fill_copy_only = bool(event.modifiers() & Qt.KeyboardModifier.ControlModifier)
            pos = event.position().toPoint()
            vp = self.viewport().rect()
            if pos.y() > vp.bottom():
                vbar = self.verticalScrollBar()
                vbar.setValue(vbar.value() + 1)
            elif pos.y() < vp.top():
                vbar = self.verticalScrollBar()
                vbar.setValue(vbar.value() - 1)
            if pos.x() > vp.right():
                hbar = self.horizontalScrollBar()
                hbar.setValue(hbar.value() + 1)
            elif pos.x() < vp.left():
                hbar = self.horizontalScrollBar()
                hbar.setValue(hbar.value() - 1)

            clamped = QPoint(
                max(vp.left() + 1, min(pos.x(), vp.right() - 1)),
                max(vp.top() + 1, min(pos.y(), vp.bottom() - 1)),
            )
            idx = self.indexAt(clamped)
            if idx.isValid():
                target = self._compute_fill_target_box(
                    self._fill_source_box, idx.row(), idx.column()
                )
                self._fill_target_box = target
                model = self.model()
                if target != self._fill_source_box and isinstance(model, SpreadsheetModel):
                    preview = preview_autofill_last_value(
                        model.worksheet,
                        *self._fill_source_box,
                        *target,
                        copy_only=self._fill_copy_only,
                    )
                    if preview is not None and preview != "":
                        QToolTip.showText(
                            event.globalPosition().toPoint() + QPoint(14, 14),
                            preview,
                            self.viewport(),
                        )
                    else:
                        QToolTip.hideText()
                else:
                    QToolTip.hideText()
            self.viewport().update()
            event.accept()
            return

        if self._drag_source_box is None:
            if self._is_over_fill_handle(event.position().toPoint()):
                self.viewport().setCursor(Qt.CursorShape.CrossCursor)
            else:
                self.viewport().unsetCursor()
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:  # noqa: N802
        if self._fill_source_box is not None:
            src = self._fill_source_box
            dst = self._fill_target_box
            copy_only = self._fill_copy_only
            self._fill_source_box = None
            self._fill_target_box = None
            self.viewport().unsetCursor()
            QToolTip.hideText()
            self.viewport().update()
            if dst is not None and dst != src:
                self.fillRangeRequested.emit(*src, *dst, copy_only)
            event.accept()
            return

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
        r1, _c1, r2, _c2 = self.selected_bounding_box()
        menu = QMenu(self)
        act_cut = menu.addAction("Couper\tCtrl+X")
        act_copy = menu.addAction("Copier\tCtrl+C")
        act_paste = menu.addAction("Coller\tCtrl+V")
        act_fill_down = menu.addAction("Incrémenter vers le bas (+1)\tCtrl+D")
        act_fill_down.setEnabled(r2 > r1)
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
        elif chosen == act_fill_down:
            self.fillDownRequested.emit()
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
