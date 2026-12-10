"""Fenêtre principale de l'application Mini-Excel."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtGui import QAction, QCloseEvent, QKeySequence
from PySide6.QtWidgets import (
    QFileDialog,
    QInputDialog,
    QLabel,
    QMainWindow,
    QMessageBox,
    QToolBar,
    QVBoxLayout,
    QWidget,
)

from mini_excel.core.cell import CellDataType
from mini_excel.core.workbook import Workbook, cell_ref
from mini_excel.fileio.native_format import (
    NATIVE_EXTENSION,
    NativeFormatError,
    load_workbook,
    save_workbook,
)
from mini_excel.ui.formula_bar import FormulaBar
from mini_excel.ui.sheet_tabs import SheetTabBar
from mini_excel.ui.spreadsheet_model import SpreadsheetModel
from mini_excel.ui.spreadsheet_view import SpreadsheetView

_DATA_TYPE_LABELS: dict[CellDataType, str] = {
    CellDataType.EMPTY: "Vide",
    CellDataType.NUMBER: "Nombre",
    CellDataType.TEXT: "Texte",
    CellDataType.BOOLEAN: "Booléen",
    CellDataType.DATE: "Date",
    CellDataType.FORMULA: "Formule brute (moteur à l'étape 2)",
}


class MainWindow(QMainWindow):
    """Fenêtre principale du tableur Mini-Excel."""

    def __init__(self, initial_file: Path | None = None) -> None:
        super().__init__()
        self.workbook = Workbook()

        self.model = SpreadsheetModel(self.workbook.active_sheet, self)
        self.view = SpreadsheetView(self.model, self)
        self.formula_bar = FormulaBar(self)
        self.sheet_tabs = SheetTabBar(self)

        self._status_cell_label = QLabel("A1 | Vide")
        self._status_dims_label = QLabel("")

        self._setup_ui()
        self._create_actions_and_menus()
        self._create_toolbar()
        self._connect_signals()

        if initial_file is not None:
            self.open_file_path(initial_file)
        else:
            self._sync_after_workbook_change()

    def _setup_ui(self) -> None:
        self.resize(1200, 760)
        central = QWidget(self)
        layout = QVBoxLayout(central)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        layout.addWidget(self.formula_bar)
        layout.addWidget(self.view, stretch=1)
        layout.addWidget(self.sheet_tabs)
        self.setCentralWidget(central)

        status = self.statusBar()
        status.addWidget(self._status_cell_label, stretch=1)
        status.addPermanentWidget(self._status_dims_label)

        self.setStyleSheet(
            """
            QMainWindow { background-color: #f8fafc; }
            QToolBar {
                background-color: #f1f5f9;
                border-bottom: 1px solid #cbd5e1;
                spacing: 4px;
                padding: 3px 6px;
            }
            QTableView {
                background-color: #ffffff;
                gridline-color: #e2e8f0;
                selection-background-color: #dbeafe;
                selection-color: #0f172a;
                border: none;
            }
            QHeaderView::section {
                background-color: #f1f5f9;
                color: #334155;
                border: 1px solid #cbd5e1;
                padding: 2px 4px;
                font-weight: 600;
            }
            """
        )

    def _add_planned_action(
        self,
        menu: Any,
        label: str,
        step_label: str,
    ) -> None:
        action = QAction(f"{label} ({step_label})", self)
        action.setEnabled(False)
        action.setStatusTip(f"Fonctionnalité prévue à {step_label.lower()}.")
        menu.addAction(action)

    def _create_actions_and_menus(self) -> None:
        menubar = self.menuBar()

        # Menu Fichier
        file_menu = menubar.addMenu("&Fichier")

        self.action_new = QAction("&Nouveau classeur", self)
        self.action_new.setShortcut(QKeySequence.StandardKey.New)
        self.action_new.triggered.connect(self.new_workbook)
        file_menu.addAction(self.action_new)

        self.action_open = QAction("&Ouvrir...", self)
        self.action_open.setShortcut(QKeySequence.StandardKey.Open)
        self.action_open.triggered.connect(self.open_workbook_dialog)
        file_menu.addAction(self.action_open)

        file_menu.addSeparator()

        self.action_save = QAction("&Enregistrer", self)
        self.action_save.setShortcut(QKeySequence.StandardKey.Save)
        self.action_save.triggered.connect(self.save_current_workbook)
        file_menu.addAction(self.action_save)

        self.action_save_as = QAction("Enregistrer &sous...", self)
        self.action_save_as.setShortcut(QKeySequence("Ctrl+Shift+S"))
        self.action_save_as.triggered.connect(self.save_workbook_as_dialog)
        file_menu.addAction(self.action_save_as)

        file_menu.addSeparator()
        self._add_planned_action(file_menu, "Importer XLSX / CSV", "Étape 4")
        self._add_planned_action(file_menu, "Exporter XLSX / CSV / PDF", "Étape 4")
        file_menu.addSeparator()

        self.action_quit = QAction("&Quitter", self)
        self.action_quit.setShortcut(QKeySequence.StandardKey.Quit)
        self.action_quit.triggered.connect(self.close)
        file_menu.addAction(self.action_quit)

        # Menu Édition
        edit_menu = menubar.addMenu("&Édition")

        self.action_edit_cell = QAction("Modifier la cellule", self)
        self.action_edit_cell.setShortcut(QKeySequence(Qt.Key.Key_F2))
        self.action_edit_cell.triggered.connect(self.view.edit_current_cell)
        edit_menu.addAction(self.action_edit_cell)

        self.action_clear_cell = QAction("Effacer le contenu", self)
        self.action_clear_cell.setShortcut(QKeySequence.StandardKey.Delete)
        self.action_clear_cell.triggered.connect(self.view.clear_selection)
        edit_menu.addAction(self.action_clear_cell)

        edit_menu.addSeparator()
        self.action_rename_sheet = QAction("Renommer la feuille active...", self)
        self.action_rename_sheet.triggered.connect(
            lambda: self._rename_sheet(self.workbook.active_sheet_index)
        )
        edit_menu.addAction(self.action_rename_sheet)

        edit_menu.addSeparator()
        self._add_planned_action(edit_menu, "Annuler / Rétablir", "Étape 6")
        self._add_planned_action(edit_menu, "Copier / Couper / Coller", "Étape 6")
        self._add_planned_action(edit_menu, "Rechercher", "Étape 5")

        # Menu Affichage
        view_menu = menubar.addMenu("&Affichage")
        self.action_toggle_formula_bar = QAction("Barre de formule", self, checkable=True)
        self.action_toggle_formula_bar.setChecked(True)
        self.action_toggle_formula_bar.toggled.connect(self.formula_bar.setVisible)
        view_menu.addAction(self.action_toggle_formula_bar)

        self.action_toggle_status_bar = QAction("Barre d'état", self, checkable=True)
        self.action_toggle_status_bar.setChecked(True)
        self.action_toggle_status_bar.toggled.connect(self.statusBar().setVisible)
        view_menu.addAction(self.action_toggle_status_bar)

        # Menu Insertion
        insert_menu = menubar.addMenu("&Insertion")

        self.action_insert_row = QAction("Insérer une ligne", self)
        self.action_insert_row.triggered.connect(self._insert_row_at_cursor)
        insert_menu.addAction(self.action_insert_row)

        self.action_insert_col = QAction("Insérer une colonne", self)
        self.action_insert_col.triggered.connect(self._insert_col_at_cursor)
        insert_menu.addAction(self.action_insert_col)

        insert_menu.addSeparator()

        self.action_delete_row = QAction("Supprimer la ligne active", self)
        self.action_delete_row.triggered.connect(self._delete_row_at_cursor)
        insert_menu.addAction(self.action_delete_row)

        self.action_delete_col = QAction("Supprimer la colonne active", self)
        self.action_delete_col.triggered.connect(self._delete_col_at_cursor)
        insert_menu.addAction(self.action_delete_col)

        insert_menu.addSeparator()

        self.action_add_sheet = QAction("Ajouter une feuille", self)
        self.action_add_sheet.triggered.connect(self._add_sheet)
        insert_menu.addAction(self.action_add_sheet)

        insert_menu.addSeparator()
        self._add_planned_action(insert_menu, "Graphique", "Étape 5")

        # Menu Format
        format_menu = menubar.addMenu("F&ormat")
        self._add_planned_action(format_menu, "Police, couleurs et bordures", "Étape 3")
        self._add_planned_action(format_menu, "Formats numériques / monétaire / date", "Étape 3")
        self._add_planned_action(format_menu, "Mise en forme conditionnelle", "Étape 5")

        # Menu Données
        data_menu = menubar.addMenu("&Données")
        self._add_planned_action(data_menu, "Trier / Filtrer", "Étape 5")
        self._add_planned_action(data_menu, "Supprimer les doublons", "Étape 5")

        # Menu Aide
        help_menu = menubar.addMenu("Ai&de")
        self.action_roadmap = QAction("Fonctionnalités de l'étape 1", self)
        self.action_roadmap.triggered.connect(self._show_step_status)
        help_menu.addAction(self.action_roadmap)

        self.action_about = QAction("À propos de Mini-Excel", self)
        self.action_about.triggered.connect(self._show_about)
        help_menu.addAction(self.action_about)

    def _create_toolbar(self) -> None:
        self.main_toolbar = QToolBar("Barre d'outils principale", self)
        self.main_toolbar.setMovable(False)
        self.addToolBar(Qt.ToolBarArea.TopToolBarArea, self.main_toolbar)

        self.main_toolbar.addAction(self.action_new)
        self.main_toolbar.addAction(self.action_open)
        self.main_toolbar.addAction(self.action_save)
        self.main_toolbar.addSeparator()
        self.main_toolbar.addAction(self.action_insert_row)
        self.main_toolbar.addAction(self.action_insert_col)
        self.main_toolbar.addAction(self.action_clear_cell)
        self.main_toolbar.addSeparator()
        self.main_toolbar.addAction(self.action_add_sheet)

        view_menu = self.menuBar().actions()[2].menu()
        if view_menu is not None:
            action_toggle_toolbar = self.main_toolbar.toggleViewAction()
            action_toggle_toolbar.setText("Barre d'outils")
            view_menu.insertAction(self.action_toggle_formula_bar, action_toggle_toolbar)

    def _connect_signals(self) -> None:
        self.model.sheetModified.connect(self._on_workbook_modified)
        self.view.geometryModified.connect(self._on_workbook_modified)
        self.view.activeCellChanged.connect(self._on_active_cell_changed)

        self.formula_bar.commitRequested.connect(self._on_formula_bar_commit)
        self.formula_bar.cancelRequested.connect(lambda: self.view.setFocus())

        self.sheet_tabs.sheetSelected.connect(self._select_sheet)
        self.sheet_tabs.addSheetRequested.connect(self._add_sheet)
        self.sheet_tabs.renameSheetRequested.connect(self._rename_sheet)
        self.sheet_tabs.duplicateSheetRequested.connect(self._duplicate_sheet)
        self.sheet_tabs.deleteSheetRequested.connect(self._delete_sheet)
        self.sheet_tabs.sheetMoved.connect(self._move_sheet)

    def _on_workbook_modified(self) -> None:
        self.workbook.modified = True
        self._update_window_title()
        r, c = self.workbook.active_sheet.active_cell
        self._on_active_cell_changed(r, c)

    def _update_window_title(self) -> None:
        name = self.workbook.file_path.name if self.workbook.file_path else "Sans titre"
        dirty = " *" if self.workbook.modified else ""
        self.setWindowTitle(f"Mini-Excel — {name}{dirty}")

    def _sync_after_workbook_change(self) -> None:
        sheet = self.workbook.active_sheet
        self.model.set_worksheet(sheet)
        self.view.apply_sheet_dimensions(sheet)
        self.sheet_tabs.set_sheets(
            [s.name for s in self.workbook.sheets],
            self.workbook.active_sheet_index,
        )
        self._update_window_title()
        r, c = sheet.active_cell
        self._on_active_cell_changed(r, c)

    def _on_active_cell_changed(self, row: int, col: int) -> None:
        sheet = self.workbook.active_sheet
        if not (0 <= row < sheet.row_count and 0 <= col < sheet.col_count):
            return
        ref = cell_ref(row, col)
        raw_text = sheet.get_edit_text(row, col)
        self.formula_bar.set_cell_info(ref, raw_text)

        cell = sheet.get_cell(row, col)
        dtype = cell.data_type if cell is not None else CellDataType.EMPTY
        self._status_cell_label.setText(f"{ref} | {_DATA_TYPE_LABELS[dtype]}")
        self._status_dims_label.setText(
            f"Feuille : {sheet.name} ({sheet.row_count} lignes × {sheet.col_count} colonnes)"
        )

    def _on_formula_bar_commit(self, text: str) -> None:
        idx = self.view.currentIndex()
        if not idx.isValid():
            idx = self.model.index(0, 0)
        self.model.setData(idx, text, Qt.ItemDataRole.EditRole)
        self.view.setFocus()

    def _confirm_discard_if_modified(self) -> bool:
        if not self.workbook.modified:
            return True
        reply = QMessageBox.question(
            self,
            "Modifications non enregistrées",
            "Le classeur actuel contient des modifications non enregistrées.\n"
            "Voulez-vous les enregistrer avant de continuer ?",
            QMessageBox.StandardButton.Save
            | QMessageBox.StandardButton.Discard
            | QMessageBox.StandardButton.Cancel,
            QMessageBox.StandardButton.Save,
        )
        if reply == QMessageBox.StandardButton.Save:
            return self.save_current_workbook()
        return reply == QMessageBox.StandardButton.Discard

    def new_workbook(self) -> None:
        """Crée un nouveau classeur vierge après confirmation si nécessaire."""
        if not self._confirm_discard_if_modified():
            return
        self.workbook = Workbook()
        self._sync_after_workbook_change()
        self.statusBar().showMessage("Nouveau classeur créé.", 3000)

    def open_workbook_dialog(self) -> None:
        """Ouvre une boîte de dialogue pour charger un fichier .mxl."""
        if not self._confirm_discard_if_modified():
            return
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Ouvrir un classeur Mini-Excel",
            "",
            f"Classeur Mini-Excel (*{NATIVE_EXTENSION});;Tous les fichiers (*)",
        )
        if file_path:
            self.open_file_path(Path(file_path))

    def open_file_path(self, path: Path) -> None:
        """Charge un fichier .mxl dans la fenêtre."""
        try:
            loaded = load_workbook(path)
        except NativeFormatError as exc:
            QMessageBox.critical(self, "Erreur d'ouverture", str(exc))
            return
        self.workbook = loaded
        self._sync_after_workbook_change()
        self.statusBar().showMessage(f"Classeur ouvert : {path.name}", 4000)

    def save_current_workbook(self) -> bool:
        """Enregistre le classeur courant, ou demande un chemin si nouveau."""
        if self.workbook.file_path is None:
            return self.save_workbook_as_dialog()
        return self._write_to_path(self.workbook.file_path)

    def save_workbook_as_dialog(self) -> bool:
        """Ouvre une boîte de dialogue 'Enregistrer sous' au format .mxl."""
        default_name = (
            str(self.workbook.file_path)
            if self.workbook.file_path
            else f"classeur{NATIVE_EXTENSION}"
        )
        file_path, _ = QFileDialog.getSaveFileName(
            self,
            "Enregistrer le classeur Mini-Excel",
            default_name,
            f"Classeur Mini-Excel (*{NATIVE_EXTENSION})",
        )
        if not file_path:
            return False
        target = Path(file_path)
        if target.suffix.lower() != NATIVE_EXTENSION:
            target = target.with_suffix(NATIVE_EXTENSION)
        return self._write_to_path(target)

    def _write_to_path(self, target: Path) -> bool:
        try:
            save_workbook(self.workbook, target)
        except NativeFormatError as exc:
            QMessageBox.critical(self, "Erreur d'enregistrement", str(exc))
            return False
        self._update_window_title()
        self.statusBar().showMessage(f"Enregistré sous : {target.name}", 4000)
        return True

    def _select_sheet(self, index: int) -> None:
        if index == self.workbook.active_sheet_index:
            return
        self.workbook.set_active_sheet(index)
        sheet = self.workbook.active_sheet
        self.model.set_worksheet(sheet)
        self.view.apply_sheet_dimensions(sheet)
        r, c = sheet.active_cell
        self._on_active_cell_changed(r, c)

    def _add_sheet(self) -> None:
        self.workbook.add_sheet()
        self._sync_after_workbook_change()
        self.statusBar().showMessage(f"Feuille '{self.workbook.active_sheet.name}' ajoutée.", 3000)

    def _rename_sheet(self, index: int) -> None:
        if not 0 <= index < len(self.workbook.sheets):
            return
        current_name = self.workbook.sheets[index].name
        new_name, ok = QInputDialog.getText(
            self,
            "Renommer la feuille",
            "Nouveau nom :",
            text=current_name,
        )
        if not ok:
            return
        try:
            self.workbook.rename_sheet(index, new_name)
        except ValueError as exc:
            QMessageBox.warning(self, "Nom invalide", str(exc))
            return
        self._sync_after_workbook_change()

    def _duplicate_sheet(self, index: int) -> None:
        if not 0 <= index < len(self.workbook.sheets):
            return
        copied = self.workbook.duplicate_sheet(index)
        self._sync_after_workbook_change()
        self.statusBar().showMessage(f"Feuille '{copied.name}' créée.", 3000)

    def _delete_sheet(self, index: int) -> None:
        if len(self.workbook.sheets) <= 1:
            QMessageBox.information(
                self,
                "Suppression impossible",
                "Un classeur doit contenir au moins une feuille.",
            )
            return
        sheet_name = self.workbook.sheets[index].name
        reply = QMessageBox.question(
            self,
            "Confirmer la suppression",
            f"Supprimer définitivement la feuille « {sheet_name} » ?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return
        self.workbook.remove_sheet(index)
        self._sync_after_workbook_change()
        self.statusBar().showMessage(f"Feuille '{sheet_name}' supprimée.", 3000)

    def _move_sheet(self, from_index: int, to_index: int) -> None:
        self.workbook.move_sheet(from_index, to_index)
        self._update_window_title()

    def _insert_row_at_cursor(self) -> None:
        idx = self.view.currentIndex()
        row = idx.row() if idx.isValid() else 0
        self.model.insert_row(row)
        self.view.apply_sheet_dimensions(self.workbook.active_sheet)

    def _delete_row_at_cursor(self) -> None:
        idx = self.view.currentIndex()
        row = idx.row() if idx.isValid() else 0
        if not self.model.delete_row(row):
            QMessageBox.information(
                self,
                "Action impossible",
                "La feuille doit conserver au moins une ligne.",
            )
            return
        self.view.apply_sheet_dimensions(self.workbook.active_sheet)

    def _insert_col_at_cursor(self) -> None:
        idx = self.view.currentIndex()
        col = idx.column() if idx.isValid() else 0
        self.model.insert_col(col)
        self.view.apply_sheet_dimensions(self.workbook.active_sheet)

    def _delete_col_at_cursor(self) -> None:
        idx = self.view.currentIndex()
        col = idx.column() if idx.isValid() else 0
        if not self.model.delete_col(col):
            QMessageBox.information(
                self,
                "Action impossible",
                "La feuille doit conserver au moins une colonne.",
            )
            return
        self.view.apply_sheet_dimensions(self.workbook.active_sheet)

    def _show_step_status(self) -> None:
        QMessageBox.information(
            self,
            "Étape 1 — Socle fonctionnel",
            "Disponible dès maintenant :\n"
            "• Grille QTableView + modèle clairsemé\n"
            "• Saisie typée (nombres, dates, booléens, texte)\n"
            "• Barre de formule et navigation multi-feuilles\n"
            "• Insertion/suppression de lignes et colonnes\n"
            "• Enregistrement et ouverture au format natif .mxl\n\n"
            "Prochaine étape (Étape 2) : moteur de formules indépendant.",
        )

    def _show_about(self) -> None:
        QMessageBox.about(
            self,
            "À propos de Mini-Excel",
            "<h3>Mini-Excel (Étape 1)</h3>"
            "<p>Tableur de bureau autonome léger conçu en Python 3 et PySide6.</p>"
            "<p>Format de fichier natif : <code>.mxl</code> (archive ZIP + JSON).</p>",
        )

    def closeEvent(self, event: QCloseEvent) -> None:  # noqa: N802
        if self._confirm_discard_if_modified():
            event.accept()
        else:
            event.ignore()
