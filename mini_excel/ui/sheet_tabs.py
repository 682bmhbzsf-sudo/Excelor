"""Barre d'onglets pour la gestion multi-feuilles (ajout, renommage, duplication, ordre)."""

from __future__ import annotations

from typing import Any

from PySide6.QtCore import QPoint, Qt, Signal
from PySide6.QtGui import QAction
from PySide6.QtWidgets import QHBoxLayout, QMenu, QTabBar, QToolButton, QWidget


class SheetTabBar(QWidget):
    """Barre d'onglets en bas de fenêtre permettant de piloter les feuilles."""

    sheetSelected = Signal(int)
    addSheetRequested = Signal()
    renameSheetRequested = Signal(int)
    duplicateSheetRequested = Signal(int)
    deleteSheetRequested = Signal(int)
    sheetMoved = Signal(int, int)

    def __init__(self, parent: Any = None) -> None:
        super().__init__(parent)
        self._syncing = False

        layout = QHBoxLayout(self)
        layout.setContentsMargins(4, 2, 4, 2)
        layout.setSpacing(4)

        self.add_button = QToolButton()
        self.add_button.setText("+")
        self.add_button.setToolTip("Ajoute une nouvelle feuille au classeur courant.")
        self.add_button.setFixedSize(26, 24)
        self.add_button.clicked.connect(self.addSheetRequested.emit)

        self.tab_bar = QTabBar()
        self.tab_bar.setToolTip(
            "Onglets des feuilles : cliquez pour changer de feuille, double-cliquez pour renommer, "
            "glissez pour réordonner ; clic droit pour le menu."
        )
        self.tab_bar.setExpanding(False)
        self.tab_bar.setMovable(True)
        self.tab_bar.setDrawBase(False)
        self.tab_bar.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.tab_bar.currentChanged.connect(self._on_current_changed)
        self.tab_bar.tabBarDoubleClicked.connect(self._on_tab_double_clicked)
        self.tab_bar.tabMoved.connect(self._on_tab_moved)
        self.tab_bar.customContextMenuRequested.connect(self._on_context_menu)

        layout.addWidget(self.add_button)
        layout.addWidget(self.tab_bar, stretch=1)

    def set_sheets(self, names: list[str], active_index: int) -> None:
        """Synchronise les onglets affichés avec la liste des feuilles du classeur."""
        self._syncing = True
        try:
            while self.tab_bar.count() > 0:
                self.tab_bar.removeTab(0)
            for name in names:
                self.tab_bar.addTab(name)
                idx = self.tab_bar.count() - 1
                self.tab_bar.setTabToolTip(
                    idx,
                    f"Feuille « {name} » : cliquez pour l'afficher, double-cliquez pour la renommer.",
                )
            if 0 <= active_index < self.tab_bar.count():
                self.tab_bar.setCurrentIndex(active_index)
        finally:
            self._syncing = False

    def _on_current_changed(self, index: int) -> None:
        if not self._syncing and index >= 0:
            self.sheetSelected.emit(index)

    def _on_tab_double_clicked(self, index: int) -> None:
        if index >= 0:
            self.renameSheetRequested.emit(index)

    def _on_tab_moved(self, from_index: int, to_index: int) -> None:
        if not self._syncing:
            self.sheetMoved.emit(from_index, to_index)

    def _on_context_menu(self, pos: QPoint) -> None:
        index = self.tab_bar.tabAt(pos)
        if index < 0:
            index = self.tab_bar.currentIndex()

        menu = QMenu(self)
        add_action = QAction("Ajouter une feuille", self)
        add_action.triggered.connect(self.addSheetRequested.emit)
        menu.addAction(add_action)

        if index >= 0:
            menu.addSeparator()
            rename_action = QAction("Renommer...", self)
            rename_action.triggered.connect(lambda: self.renameSheetRequested.emit(index))
            menu.addAction(rename_action)

            duplicate_action = QAction("Dupliquer", self)
            duplicate_action.triggered.connect(lambda: self.duplicateSheetRequested.emit(index))
            menu.addAction(duplicate_action)

            delete_action = QAction("Supprimer", self)
            delete_action.setEnabled(self.tab_bar.count() > 1)
            delete_action.triggered.connect(lambda: self.deleteSheetRequested.emit(index))
            menu.addAction(delete_action)

        menu.exec(self.tab_bar.mapToGlobal(pos))
