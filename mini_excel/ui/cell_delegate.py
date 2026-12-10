"""Délégué Qt dessinant les bordures personnalisées sur les cellules du QTableView."""

from __future__ import annotations

from typing import Any

from PySide6.QtCore import QModelIndex, Qt
from PySide6.QtGui import QColor, QPainter, QPen
from PySide6.QtWidgets import QStyleOptionViewItem, QStyledItemDelegate

BORDER_ROLE = int(Qt.ItemDataRole.UserRole) + 1


class CellBorderDelegate(QStyledItemDelegate):
    """Dessine les bordures haut/bas/gauche/droite configurées sur chaque cellule."""

    def paint(
        self,
        painter: QPainter,
        option: QStyleOptionViewItem,
        index: QModelIndex,
    ) -> None:
        super().paint(painter, option, index)

        borders = index.data(BORDER_ROLE)
        if not isinstance(borders, dict) or not borders:
            return

        rect = option.rect
        painter.save()
        try:
            for side, spec in borders.items():
                if not isinstance(spec, dict):
                    continue
                style_name = spec.get("style", "thin")
                color = QColor(spec.get("color", "#1e293b"))
                if not color.isValid():
                    color = QColor("#1e293b")

                width = 2 if style_name == "medium" else 1
                pen_style = (
                    Qt.PenStyle.DashLine
                    if style_name == "dashed"
                    else Qt.PenStyle.SolidLine
                )
                pen = QPen(color, width, pen_style)
                painter.setPen(pen)

                if side == "top":
                    painter.drawLine(rect.topLeft(), rect.topRight())
                elif side == "bottom":
                    painter.drawLine(rect.bottomLeft(), rect.bottomRight())
                elif side == "left":
                    painter.drawLine(rect.topLeft(), rect.bottomLeft())
                elif side == "right":
                    painter.drawLine(rect.topRight(), rect.bottomRight())
        finally:
            painter.restore()
