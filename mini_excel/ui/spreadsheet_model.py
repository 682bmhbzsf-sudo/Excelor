"""Modèle Qt (QAbstractTableModel) relié à une feuille de calcul Worksheet."""

from __future__ import annotations

from typing import Any

from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt, Signal

from mini_excel.core.cell import CellDataType
from mini_excel.core.workbook import col_index_to_letter
from mini_excel.core.worksheet import Worksheet


class SpreadsheetModel(QAbstractTableModel):
    """Modèle de données tabulaire virtualisé pour QTableView."""

    sheetModified = Signal()

    def __init__(self, worksheet: Worksheet, parent: Any = None) -> None:
        super().__init__(parent)
        self._worksheet: Worksheet = worksheet

    @property
    def worksheet(self) -> Worksheet:
        """Retourne la feuille actuellement associée au modèle."""
        return self._worksheet

    def set_worksheet(self, worksheet: Worksheet) -> None:
        """Remplace la feuille affichée par le modèle."""
        self.beginResetModel()
        self._worksheet = worksheet
        self.endResetModel()

    def rowCount(self, parent: QModelIndex = QModelIndex()) -> int:  # noqa: N802
        if parent.isValid():
            return 0
        return self._worksheet.row_count

    def columnCount(self, parent: QModelIndex = QModelIndex()) -> int:  # noqa: N802
        if parent.isValid():
            return 0
        return self._worksheet.col_count

    def headerData(  # noqa: N802
        self,
        section: int,
        orientation: Qt.Orientation,
        role: int = Qt.ItemDataRole.DisplayRole,
    ) -> Any:
        if role == Qt.ItemDataRole.DisplayRole:
            if orientation == Qt.Orientation.Horizontal:
                return col_index_to_letter(section)
            return str(section + 1)
        if role == Qt.ItemDataRole.TextAlignmentRole:
            return int(Qt.AlignmentFlag.AlignCenter)
        return None

    def flags(self, index: QModelIndex) -> Qt.ItemFlag:
        if not index.isValid():
            return Qt.ItemFlag.NoItemFlags
        return (
            Qt.ItemFlag.ItemIsEnabled
            | Qt.ItemFlag.ItemIsSelectable
            | Qt.ItemFlag.ItemIsEditable
        )

    def data(self, index: QModelIndex, role: int = Qt.ItemDataRole.DisplayRole) -> Any:
        if not index.isValid():
            return None

        row = index.row()
        col = index.column()
        cell = self._worksheet.get_cell(row, col)

        if role == Qt.ItemDataRole.DisplayRole:
            return cell.display_text() if cell is not None else ""

        if role == Qt.ItemDataRole.EditRole:
            return cell.edit_text() if cell is not None else ""

        if role == Qt.ItemDataRole.TextAlignmentRole:
            if cell is None or cell.data_type == CellDataType.EMPTY:
                return int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
            if cell.data_type in (CellDataType.NUMBER, CellDataType.DATE):
                return int(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            if cell.data_type == CellDataType.BOOLEAN:
                return int(Qt.AlignmentFlag.AlignCenter)
            return int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)

        if role == Qt.ItemDataRole.ToolTipRole and cell is not None:
            if cell.data_type == CellDataType.FORMULA:
                return f"Formule brute (évaluation à l'étape 2) : {cell.raw_value}"
        return None

    def setData(  # noqa: N802
        self,
        index: QModelIndex,
        value: Any,
        role: int = Qt.ItemDataRole.EditRole,
    ) -> bool:
        if not index.isValid() or role != Qt.ItemDataRole.EditRole:
            return False

        row = index.row()
        col = index.column()
        before = self._worksheet.get_edit_text(row, col)
        self._worksheet.set_cell_input(row, col, value)
        after = self._worksheet.get_edit_text(row, col)

        self.dataChanged.emit(
            index,
            index,
            [
                Qt.ItemDataRole.DisplayRole,
                Qt.ItemDataRole.EditRole,
                Qt.ItemDataRole.TextAlignmentRole,
            ],
        )
        if before != after or str(value) != before:
            self.sheetModified.emit()
        return True

    def clear_indexes(self, indexes: list[QModelIndex]) -> bool:
        """Efface le contenu d'une liste d'index sélectionnés."""
        coords = [(idx.row(), idx.column()) for idx in indexes if idx.isValid()]
        if not coords:
            return False
        if not self._worksheet.clear_cells(coords):
            return False

        for idx in indexes:
            if idx.isValid():
                self.dataChanged.emit(
                    idx,
                    idx,
                    [
                        Qt.ItemDataRole.DisplayRole,
                        Qt.ItemDataRole.EditRole,
                        Qt.ItemDataRole.TextAlignmentRole,
                    ],
                )
        self.sheetModified.emit()
        return True

    def insert_row(self, row_idx: int) -> None:
        """Insère une ligne et notifie la vue."""
        self.beginInsertRows(QModelIndex(), row_idx, row_idx)
        self._worksheet.insert_row(row_idx)
        self.endInsertRows()
        self.sheetModified.emit()

    def delete_row(self, row_idx: int) -> bool:
        """Supprime une ligne si le tableau conserve au moins une ligne."""
        if self._worksheet.row_count <= 1:
            return False
        self.beginRemoveRows(QModelIndex(), row_idx, row_idx)
        self._worksheet.delete_row(row_idx)
        self.endRemoveRows()
        self.sheetModified.emit()
        return True

    def insert_col(self, col_idx: int) -> None:
        """Insère une colonne et notifie la vue."""
        self.beginInsertColumns(QModelIndex(), col_idx, col_idx)
        self._worksheet.insert_col(col_idx)
        self.endInsertColumns()
        self.sheetModified.emit()

    def delete_col(self, col_idx: int) -> bool:
        """Supprime une colonne si le tableau conserve au moins une colonne."""
        if self._worksheet.col_count <= 1:
            return False
        self.beginRemoveColumns(QModelIndex(), col_idx, col_idx)
        self._worksheet.delete_col(col_idx)
        self.endRemoveColumns()
        self.sheetModified.emit()
        return True
