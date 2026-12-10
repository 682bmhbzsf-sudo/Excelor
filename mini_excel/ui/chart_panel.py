"""Panneau intégré de graphiques Matplotlib associé à la feuille active."""

from __future__ import annotations

from typing import Any

from PySide6.QtCore import Signal
from PySide6.QtWidgets import (
    QComboBox,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from mini_excel.charts.chart_manager import ChartSpec, render_chart_on_figure
from mini_excel.core.worksheet import Worksheet

try:
    from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg
    from matplotlib.figure import Figure

    _HAS_MATPLOTLIB = True
except ImportError:
    FigureCanvasQTAgg = None  # type: ignore[assignment]
    Figure = None  # type: ignore[assignment]
    _HAS_MATPLOTLIB = False


class ChartPanel(QWidget):
    """Affiche et pilote les graphiques intégrés d'une feuille de calcul."""

    editChartRequested = Signal(int)
    deleteChartRequested = Signal(int)
    addChartRequested = Signal()

    def __init__(self, parent: Any = None) -> None:
        super().__init__(parent)
        self._worksheet: Worksheet | None = None

        layout = QVBoxLayout(self)
        layout.setContentsMargins(6, 6, 6, 6)
        layout.setSpacing(6)

        header = QHBoxLayout()
        header.addWidget(QLabel("Graphiques de la feuille :"))
        self.chart_selector = QComboBox()
        self.chart_selector.currentIndexChanged.connect(self._render_selected)
        header.addWidget(self.chart_selector, stretch=1)

        self.btn_add = QPushButton("+ Nouveau")
        self.btn_add.clicked.connect(self.addChartRequested.emit)
        self.btn_edit = QPushButton("Modifier")
        self.btn_edit.clicked.connect(self._on_edit)
        self.btn_delete = QPushButton("Supprimer")
        self.btn_delete.clicked.connect(self._on_delete)
        self.btn_export_png = QPushButton("Exporter PNG")
        self.btn_export_png.clicked.connect(self._on_export_png)

        header.addWidget(self.btn_add)
        header.addWidget(self.btn_edit)
        header.addWidget(self.btn_delete)
        header.addWidget(self.btn_export_png)
        layout.addLayout(header)

        if _HAS_MATPLOTLIB and Figure is not None and FigureCanvasQTAgg is not None:
            self.figure = Figure(figsize=(5, 3.2), dpi=100)
            self.canvas: Any = FigureCanvasQTAgg(self.figure)
            layout.addWidget(self.canvas, stretch=1)
        else:
            self.figure = None
            self.canvas = None
            notice = QLabel(
                "Matplotlib n'est pas installé dans cet environnement.\n"
                "Installez-le avec : pip install matplotlib"
            )
            notice.setStyleSheet("color: #64748b; padding: 16px;")
            layout.addWidget(notice, stretch=1)

        self.setMinimumWidth(340)

    def set_worksheet(self, worksheet: Worksheet) -> None:
        """Synchronise le panneau avec les graphiques de la feuille active."""
        self._worksheet = worksheet
        self.chart_selector.blockSignals(True)
        try:
            self.chart_selector.clear()
            for idx, chart in enumerate(worksheet.charts):
                self.chart_selector.addItem(f"{idx + 1}. {chart.title}", chart.chart_id)
        finally:
            self.chart_selector.blockSignals(False)

        has_charts = len(worksheet.charts) > 0
        self.btn_edit.setEnabled(has_charts)
        self.btn_delete.setEnabled(has_charts)
        self.btn_export_png.setEnabled(has_charts and _HAS_MATPLOTLIB)
        self._render_selected()

    def refresh(self) -> None:
        """Redessine le graphique actuellement sélectionné."""
        if self._worksheet is not None:
            self._render_selected()

    def _current_chart(self) -> tuple[int, ChartSpec] | None:
        if self._worksheet is None:
            return None
        idx = self.chart_selector.currentIndex()
        if 0 <= idx < len(self._worksheet.charts):
            return idx, self._worksheet.charts[idx]
        return None

    def _render_selected(self) -> None:
        if self.figure is None or self.canvas is None:
            return
        cur = self._current_chart()
        if cur is None or self._worksheet is None:
            self.figure.clear()
            ax = self.figure.add_subplot(111)
            ax.text(
                0.5,
                0.5,
                "Aucun graphique sur cette feuille.\nCliquez sur « + Nouveau » pour en créer un.",
                ha="center",
                va="center",
                color="#64748b",
            )
            ax.set_axis_off()
            self.canvas.draw_idle()
            return

        _, spec = cur
        render_chart_on_figure(self._worksheet, spec, self.figure)
        self.canvas.draw_idle()

    def _on_edit(self) -> None:
        cur = self._current_chart()
        if cur is not None:
            self.editChartRequested.emit(cur[0])

    def _on_delete(self) -> None:
        cur = self._current_chart()
        if cur is not None:
            self.deleteChartRequested.emit(cur[0])

    def _on_export_png(self) -> None:
        if self.figure is None:
            return
        cur = self._current_chart()
        if cur is None:
            return
        _, spec = cur
        file_path, _ = QFileDialog.getSaveFileName(
            self,
            "Exporter le graphique en PNG",
            f"{spec.title or 'graphique'}.png",
            "Image PNG (*.png)",
        )
        if not file_path:
            return
        try:
            self.figure.savefig(file_path, dpi=150, bbox_inches="tight")
        except OSError as exc:
            QMessageBox.critical(self, "Erreur d'export PNG", str(exc))
