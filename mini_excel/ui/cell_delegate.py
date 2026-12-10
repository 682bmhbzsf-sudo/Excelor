"""Délégué Qt dessinant les bordures personnalisées sur les cellules du QTableView."""

from __future__ import annotations

from typing import Any

from PySide6.QtCore import QModelIndex, Qt
from PySide6.QtGui import QColor, QPainter, QPen
from PySide6.QtWidgets import QStyleOptionViewItem, QStyledItemDelegate

BORDER_ROLE = int(Qt.ItemDataRole.UserRole) + 1
HIGHLIGHT_ROLE = int(Qt.ItemDataRole.UserRole) + 2


class CellBorderDelegate(QStyledItemDelegate):
    """Dessine les bordures personnalisées et la surbrillance des plages référencées."""

    def paint(
        self,
        painter: QPainter,
        option: QStyleOptionViewItem,
        index: QModelIndex,
    ) -> None:
        super().paint(painter, option, index)

        borders = index.data(BORDER_ROLE)
        if isinstance(borders, dict) and borders:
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
                    painter.setPen(QPen(color, width, pen_style))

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

        highlights = index.data(HIGHLIGHT_ROLE)
        if not highlights:
            return
        specs = highlights if isinstance(highlights, list) else [highlights]
        hl_rect = option.rect.adjusted(0, 0, -1, -1)
        painter.save()
        try:
            for spec in specs:
                if not isinstance(spec, dict):
                    continue
                color = QColor(spec.get("color", "#2563eb"))
                if not color.isValid():
                    color = QColor("#2563eb")
                sides = spec.get("sides", ())
                painter.setPen(QPen(color, 2, Qt.PenStyle.SolidLine))
                if "top" in sides:
                    painter.drawLine(hl_rect.topLeft(), hl_rect.topRight())
                if "bottom" in sides:
                    painter.drawLine(hl_rect.bottomLeft(), hl_rect.bottomRight())
                if "left" in sides:
                    painter.drawLine(hl_rect.topLeft(), hl_rect.bottomLeft())
                if "right" in sides:
                    painter.drawLine(hl_rect.topRight(), hl_rect.bottomRight())
        finally:
            painter.restore()

