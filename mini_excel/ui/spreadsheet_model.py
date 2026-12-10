"""Modèle Qt (QAbstractTableModel) relié au classeur, au moteur de calcul et aux styles."""

from __future__ import annotations

from datetime import date
from typing import Any

from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt, Signal
from PySide6.QtGui import QBrush, QColor, QFont

from mini_excel.core.cell import CellDataType, FormulaError
from mini_excel.core.conditional_format import evaluate_conditional_overrides
from mini_excel.core.history import HistoryManager
from mini_excel.core.style import CellStyle
from mini_excel.core.workbook import Workbook, cell_ref, col_index_to_letter
from mini_excel.core.worksheet import Worksheet
from mini_excel.ui.cell_delegate import BORDER_ROLE, HIGHLIGHT_ROLE

_HIGHLIGHT_PALETTE: list[tuple[str, str]] = [
    ("#dbeafe", "#2563eb"),
    ("#dcfce7", "#16a34a"),
    ("#fef3c7", "#d97706"),
    ("#fce7f3", "#db2777"),
    ("#ede9fe", "#7c3aed"),
]


class SpreadsheetModel(QAbstractTableModel):
    """Modèle de données tabulaire virtualisé pour QTableView."""

    sheetModified = Signal()
    historyChanged = Signal()
    commandLogged = Signal(str, str, str, str, str)
    macroActionCaptured = Signal(str, object)

    def __init__(
        self,
        workbook: Workbook,
        history: HistoryManager | None = None,
        parent: Any = None,
    ) -> None:
        super().__init__(parent)
        self._workbook: Workbook = workbook
        self._worksheet: Worksheet = workbook.active_sheet
        self._history: HistoryManager | None = history
        self._ref_highlights: list[tuple[int, int, int, int, str, str]] = []

    def _record_undo(self, description: str) -> None:
        if self._history is not None:
            self._history.record(self._workbook, description)
            self.historyChanged.emit()

    @property
    def worksheet(self) -> Worksheet:
        """Retourne la feuille actuellement associée au modèle."""
        return self._worksheet

    def set_workbook(self, workbook: Workbook) -> None:
        """Associe un nouveau classeur au modèle."""
        self.beginResetModel()
        self._workbook = workbook
        self._worksheet = workbook.active_sheet
        self._ref_highlights.clear()
        self.endResetModel()

    def set_worksheet(self, worksheet: Worksheet) -> None:
        """Remplace la feuille affichée par le modèle."""
        self.beginResetModel()
        self._worksheet = worksheet
        self._ref_highlights.clear()
        self.endResetModel()

    def set_reference_highlights(self, ranges: list[tuple[int, int, int, int]]) -> None:
        """Met en surbrillance les plages de cellules impactées par une formule."""
        max_r = max(0, self._worksheet.row_count - 1)
        max_c = max(0, self._worksheet.col_count - 1)
        next_highlights: list[tuple[int, int, int, int, str, str]] = []
        for idx, (r1, c1, r2, c2) in enumerate(ranges):
            lo_r = max(0, min(r1, r2))
            hi_r = min(max_r, max(r1, r2))
            lo_c = max(0, min(c1, c2))
            hi_c = min(max_c, max(c1, c2))
            if lo_r > hi_r or lo_c > hi_c:
                continue
            bg_tint, border_color = _HIGHLIGHT_PALETTE[idx % len(_HIGHLIGHT_PALETTE)]
            next_highlights.append((lo_r, lo_c, hi_r, hi_c, bg_tint, border_color))

        if next_highlights == self._ref_highlights:
            return

        old_ranges = [(r1, c1, r2, c2) for r1, c1, r2, c2, _, _ in self._ref_highlights]
        new_ranges = [(r1, c1, r2, c2) for r1, c1, r2, c2, _, _ in next_highlights]
        self._ref_highlights = next_highlights

        for r1, c1, r2, c2 in old_ranges + new_ranges:
            self.dataChanged.emit(self.index(r1, c1), self.index(r2, c2))

    def clear_reference_highlights(self) -> None:
        """Supprime toute surbrillance de références sur la grille."""
        if self._ref_highlights:
            self.set_reference_highlights([])

    def _highlight_bg_at(self, row: int, col: int) -> str | None:
        for r1, c1, r2, c2, bg_tint, _border in self._ref_highlights:
            if r1 <= row <= r2 and c1 <= col <= c2:
                return bg_tint
        return None

    def _highlight_borders_at(self, row: int, col: int) -> list[dict[str, Any]] | None:
        specs: list[dict[str, Any]] = []
        for r1, c1, r2, c2, _bg, border_color in self._ref_highlights:
            if r1 <= row <= r2 and c1 <= col <= c2:
                sides: list[str] = []
                if row == r1:
                    sides.append("top")
                if row == r2:
                    sides.append("bottom")
                if col == c1:
                    sides.append("left")
                if col == c2:
                    sides.append("right")
                if sides:
                    specs.append({"color": border_color, "sides": tuple(sides)})
        return specs or None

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

        style = CellStyle.from_dict(cell.style) if cell is not None else CellStyle()
        cf_overrides = (
            evaluate_conditional_overrides(
                self._worksheet.conditional_formats,
                row,
                col,
                cell.value if cell is not None else None,
            )
            if self._worksheet.conditional_formats
            else {}
        )

        if role == Qt.ItemDataRole.FontRole:
            eff_bold = bool(cf_overrides.get("bold", style.bold))
            eff_italic = bool(cf_overrides.get("italic", style.italic))
            if (
                style.font_family
                or style.font_size
                or eff_bold
                or eff_italic
                or style.underline
            ):
                font = QFont()
                if style.font_family:
                    font.setFamily(style.font_family)
                if style.font_size:
                    font.setPointSize(style.font_size)
                font.setBold(eff_bold)
                font.setItalic(eff_italic)
                font.setUnderline(style.underline)
                return font
            return None

        if role == Qt.ItemDataRole.ForegroundRole:
            if cell is not None and isinstance(cell.value, FormulaError):
                return QColor("#dc2626")
            tc = cf_overrides.get("text_color") or style.text_color
            if tc:
                return QColor(tc)
            return None

        if role == Qt.ItemDataRole.BackgroundRole:
            bg = cf_overrides.get("bg_color") or style.bg_color
            if bg:
                return QBrush(QColor(bg))
            hl_bg = self._highlight_bg_at(row, col)
            if hl_bg:
                return QBrush(QColor(hl_bg))
            return None

        if role == HIGHLIGHT_ROLE:
            return self._highlight_borders_at(row, col)

        if cell is None:
            if role == Qt.ItemDataRole.TextAlignmentRole:
                return int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
            return None

        if role == BORDER_ROLE:
            return style.borders if style.borders else None

        if role == Qt.ItemDataRole.TextAlignmentRole:
            if style.h_align == "left":
                h_flag = Qt.AlignmentFlag.AlignLeft
            elif style.h_align == "center":
                h_flag = Qt.AlignmentFlag.AlignHCenter
            elif style.h_align == "right":
                h_flag = Qt.AlignmentFlag.AlignRight
            else:
                val = cell.value
                if isinstance(val, (bool, FormulaError)):
                    h_flag = Qt.AlignmentFlag.AlignHCenter
                elif isinstance(val, (int, float, date)):
                    h_flag = Qt.AlignmentFlag.AlignRight
                else:
                    h_flag = Qt.AlignmentFlag.AlignLeft

            if style.v_align == "top":
                v_flag = Qt.AlignmentFlag.AlignTop
            elif style.v_align == "bottom":
                v_flag = Qt.AlignmentFlag.AlignBottom
            else:
                v_flag = Qt.AlignmentFlag.AlignVCenter

            return int(h_flag | v_flag)

        if role == Qt.ItemDataRole.ToolTipRole:
            if cell.data_type == CellDataType.FORMULA:
                if isinstance(cell.value, FormulaError):
                    return f"Formule : {cell.raw_value}\nErreur {cell.value.code} : {cell.value.message}"
                return f"Formule : {cell.raw_value}\nRésultat : {cell.display_text()}"
        return None

    def refresh_all(self) -> None:
        """Réinitialise le modèle pour rafraîchir toute la grille après tri/filtre/MFC."""
        self.beginResetModel()
        self.endResetModel()

    def _emit_cells_changed(self, coords: list[tuple[int, int]]) -> None:
        for r, c in coords:
            idx = self.index(r, c)
            self.dataChanged.emit(idx, idx)

    def _emit_recalculated(self, updated_coords: list[tuple[str, int, int]]) -> None:
        current_name = self._worksheet.name
        coords = [(r, c) for sheet_name, r, c in updated_coords if sheet_name == current_name]
        self._emit_cells_changed(coords)

    @staticmethod
    def _format_coords_target(coords: list[tuple[int, int]]) -> str:
        if not coords:
            return ""
        if len(coords) == 1:
            return cell_ref(coords[0][0], coords[0][1])
        r1 = min(r for r, _ in coords)
        c1 = min(c for _, c in coords)
        r2 = max(r for r, _ in coords)
        c2 = max(c for _, c in coords)
        return f"{cell_ref(r1, c1)}:{cell_ref(r2, c2)}"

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
        raw_str = str(value)
        if raw_str == before:
            return False

        self._record_undo("Saisie cellule")
        sheet_idx = self._workbook.sheets.index(self._worksheet)
        updated = self._workbook.set_cell_input(row, col, value, sheet_index=sheet_idx)
        after = self._worksheet.get_edit_text(row, col)

        self.dataChanged.emit(index, index)
        self._emit_recalculated(updated)
        if before != after or raw_str != before:
            self.sheetModified.emit()
            if raw_str.strip() == "":
                cat, act = "Édition", "Effacer cellule"
            elif raw_str.strip().startswith("="):
                cat, act = "Formule", "Saisie formule"
            else:
                cat, act = "Saisie", "Saisie valeur"
            self.commandLogged.emit(cat, act, cell_ref(row, col), raw_str, before)
            self.macroActionCaptured.emit(
                "set_cell",
                {"row": row, "col": col, "value": raw_str},
            )
        return True

    def clear_indexes(self, indexes: list[QModelIndex]) -> bool:
        """Efface le contenu d'une liste d'index sélectionnés."""
        coords = [(idx.row(), idx.column()) for idx in indexes if idx.isValid()]
        if not coords:
            return False
        had_any = any(self._worksheet.get_cell(r, c) is not None for r, c in coords)
        if not had_any:
            return False
        self._record_undo("Effacer cellules")
        sheet_idx = self._workbook.sheets.index(self._worksheet)
        updated = self._workbook.clear_cells(coords, sheet_index=sheet_idx)

        self._emit_cells_changed(coords)
        self._emit_recalculated(updated)
        self.sheetModified.emit()
        self.commandLogged.emit(
            "Édition",
            "Effacer contenu",
            self._format_coords_target(coords),
            "",
            "",
        )
        self.macroActionCaptured.emit("clear_range", {"coords": list(coords)})
        return True

    def apply_style(self, coords: list[tuple[int, int]], **style_updates: Any) -> None:
        """Applique des attributs de style aux coordonnées et rafraîchit la vue."""
        if not coords:
            return
        self._record_undo("Mise en forme")
        sheet_idx = self._workbook.sheets.index(self._worksheet)
        self._workbook.apply_style(coords, sheet_index=sheet_idx, **style_updates)
        self._emit_cells_changed(coords)
        self.sheetModified.emit()
        summary = ", ".join(f"{k}={v}" for k, v in style_updates.items())
        self.commandLogged.emit(
            "Format",
            "Mise en forme",
            self._format_coords_target(coords),
            summary,
            "",
        )
        self.macroActionCaptured.emit(
            "apply_style",
            {"coords": list(coords), "updates": dict(style_updates)},
        )

    def apply_number_format(
        self,
        coords: list[tuple[int, int]],
        number_format: str | None,
    ) -> None:
        """Applique un format numérique/monétaire/date aux coordonnées."""
        if not coords:
            return
        self._record_undo("Format de nombre")
        sheet_idx = self._workbook.sheets.index(self._worksheet)
        self._workbook.apply_number_format(coords, number_format, sheet_index=sheet_idx)
        self._emit_cells_changed(coords)
        self.sheetModified.emit()
        self.commandLogged.emit(
            "Format",
            "Format numérique",
            self._format_coords_target(coords),
            number_format or "Standard",
            "",
        )
        self.macroActionCaptured.emit(
            "apply_number_format",
            {"coords": list(coords), "number_format": number_format},
        )

    def apply_border_preset(
        self,
        coords: list[tuple[int, int]],
        preset: str,
        color: str = "#1e293b",
        line_style: str = "thin",
    ) -> None:
        """Applique un préréglage de bordures et rafraîchit la vue."""
        if not coords:
            return
        self._record_undo("Bordures")
        sheet_idx = self._workbook.sheets.index(self._worksheet)
        self._workbook.apply_border_preset(
            coords, preset, color=color, line_style=line_style, sheet_index=sheet_idx
        )
        self._emit_cells_changed(coords)
        self.sheetModified.emit()
        self.commandLogged.emit(
            "Format",
            "Bordures",
            self._format_coords_target(coords),
            preset,
            "",
        )
        self.macroActionCaptured.emit(
            "apply_border",
            {
                "coords": list(coords),
                "preset": preset,
                "color": color,
                "line_style": line_style,
            },
        )

    def clear_formatting(self, coords: list[tuple[int, int]]) -> None:
        """Efface uniquement la mise en forme des coordonnées données."""
        if not coords:
            return
        has_fmt = any(
            (cell := self._worksheet.get_cell(r, c)) is not None
            and (cell.style or cell.number_format is not None)
            for r, c in coords
        )
        if not has_fmt:
            return
        self._record_undo("Effacer la mise en forme")
        sheet_idx = self._workbook.sheets.index(self._worksheet)
        if self._workbook.clear_formatting(coords, sheet_index=sheet_idx):
            self._emit_cells_changed(coords)
            self.sheetModified.emit()
            self.commandLogged.emit(
                "Format",
                "Effacer mise en forme",
                self._format_coords_target(coords),
                "",
                "",
            )
            self.macroActionCaptured.emit("clear_formatting", {"coords": list(coords)})

    def insert_row(self, row_idx: int) -> None:
        """Insère une ligne, décale les formules et recalcule le classeur."""
        self._record_undo("Insérer une ligne")
        self.beginInsertRows(QModelIndex(), row_idx, row_idx)
        self._worksheet.insert_row(row_idx)
        self.endInsertRows()
        updated = self._workbook.recalculate_all()
        self._emit_recalculated(updated)
        self.sheetModified.emit()
        self.commandLogged.emit("Structure", "Insérer ligne", f"Ligne {row_idx + 1}", "", "")
        self.macroActionCaptured.emit("insert_row", {"index": row_idx})

    def delete_row(self, row_idx: int) -> bool:
        """Supprime une ligne si le tableau conserve au moins une ligne."""
        if self._worksheet.row_count <= 1:
            return False
        self._record_undo("Supprimer une ligne")
        self.beginRemoveRows(QModelIndex(), row_idx, row_idx)
        self._worksheet.delete_row(row_idx)
        self.endRemoveRows()
        updated = self._workbook.recalculate_all()
        self._emit_recalculated(updated)
        self.sheetModified.emit()
        self.commandLogged.emit("Structure", "Supprimer ligne", f"Ligne {row_idx + 1}", "", "")
        self.macroActionCaptured.emit("delete_row", {"index": row_idx})
        return True

    def insert_col(self, col_idx: int) -> None:
        """Insère une colonne, décale les formules et recalcule le classeur."""
        self._record_undo("Insérer une colonne")
        self.beginInsertColumns(QModelIndex(), col_idx, col_idx)
        self._worksheet.insert_col(col_idx)
        self.endInsertColumns()
        updated = self._workbook.recalculate_all()
        self._emit_recalculated(updated)
        self.sheetModified.emit()
        self.commandLogged.emit(
            "Structure",
            "Insérer colonne",
            f"Colonne {col_index_to_letter(col_idx)}",
            "",
            "",
        )
        self.macroActionCaptured.emit("insert_col", {"index": col_idx})

    def delete_col(self, col_idx: int) -> bool:
        """Supprime une colonne si le tableau conserve au moins une colonne."""
        if self._worksheet.col_count <= 1:
            return False
        self._record_undo("Supprimer une colonne")
        self.beginRemoveColumns(QModelIndex(), col_idx, col_idx)
        self._worksheet.delete_col(col_idx)
        self.endRemoveColumns()
        updated = self._workbook.recalculate_all()
        self._emit_recalculated(updated)
        self.sheetModified.emit()
        self.commandLogged.emit(
            "Structure",
            "Supprimer colonne",
            f"Colonne {col_index_to_letter(col_idx)}",
            "",
            "",
        )
        self.macroActionCaptured.emit("delete_col", {"index": col_idx})
        return True
