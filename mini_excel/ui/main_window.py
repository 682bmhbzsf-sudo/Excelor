"""Fenêtre principale de l'application Mini-Excel."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any

from PySide6.QtCore import QItemSelection, QItemSelectionModel, QUrl, Qt, QTimer
from PySide6.QtGui import (
    QAction,
    QActionGroup,
    QCloseEvent,
    QColor,
    QFont,
    QIcon,
    QKeySequence,
    QPainter,
    QPixmap,
    QDesktopServices,
)
from PySide6.QtWidgets import (
    QApplication,
    QColorDialog,
    QFileDialog,
    QInputDialog,
    QLabel,
    QMainWindow,
    QMenu,
    QMessageBox,
    QSplitter,
    QToolBar,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from mini_excel.charts.chart_manager import ChartSpec, build_chart_spec_from_selection
from mini_excel.core.cell import CellDataType, FormulaError
from mini_excel.core.clipboard import (
    ClipboardBuffer,
    autofill_range,
    copy_range,
    cut_range,
    move_range,
    paste_clipboard,
    paste_tsv_text,
)
from mini_excel.core.data_tools import (
    apply_column_filter,
    clear_all_filters,
    distinct_column_values,
    find_cells,
    remove_duplicate_rows,
    sort_worksheet_rows,
)
from mini_excel.core.command_log import CommandHistoryStore
from mini_excel.core.formula_parser import extract_formula_references
from mini_excel.core.history import HistoryManager
from mini_excel.core.macro_runner import MacroRecorder, execute_macro
from mini_excel.landing_server import LandingServer, LANDING_DIRECTORY
from mini_excel.core.macros import (
    MacroDefinition,
    MacroError,
    PersonalMacroLibrary,
)
from mini_excel.core.style import CellStyle
from mini_excel.core.workbook import Workbook, cell_ref, col_index_to_letter
from mini_excel.fileio.autosave import AutosaveManager, RecoveryEntry
from mini_excel.fileio.csv_handler import (
    CsvFormatError,
    export_sheet_to_csv,
    import_csv_to_workbook,
)
from mini_excel.fileio.export_xlsx import export_workbook_to_xlsx
from mini_excel.fileio.import_xlsx import import_xlsx_to_workbook
from mini_excel.fileio.native_format import (
    NATIVE_EXTENSION,
    NativeFormatError,
    load_workbook,
    save_workbook,
)
from mini_excel.fileio.pdf_export import (
    PrintSettings,
    export_sheet_to_pdf,
    preview_sheet_print,
    print_sheet_dialog,
)
from mini_excel.fileio.xlsx_helpers import XlsxFormatError
from mini_excel.ui.chart_panel import ChartPanel
from mini_excel.ui.dialogs import (
    ChartDialog,
    CommandHistoryDialog,
    ConditionalFormatDialog,
    CsvOptionsDialog,
    FilterDialog,
    FindDialog,
    FormatCellsDialog,
    FunctionBrowserDialog,
    PrintSettingsDialog,
    RemoveDuplicatesDialog,
    SortDialog,
)
from mini_excel.ui.documentation import DocumentationDialog
from mini_excel.ui.formula_bar import FormulaBar
from mini_excel.ui.macro_dialogs import MacroManagerDialog, RecordMacroDialog
from mini_excel.ui.onboarding import install_desktop_application
from mini_excel.ui.sheet_tabs import SheetTabBar
from mini_excel.ui.spreadsheet_model import SpreadsheetModel
from mini_excel.ui.spreadsheet_view import SpreadsheetView
from mini_excel.ui.system_settings import SystemSettingsDialog

PROJECT_WEBSITE_URL = "https://github.com/682bmhbzsf-sudo/Excelor"
_DATA_TYPE_LABELS: dict[CellDataType, str] = {
    CellDataType.EMPTY: "Vide",
    CellDataType.NUMBER: "Nombre",
    CellDataType.TEXT: "Texte",
    CellDataType.BOOLEAN: "Booléen",
    CellDataType.DATE: "Date",
    CellDataType.FORMULA: "Formule",
}


class MainWindow(QMainWindow):
    """Fenêtre principale du tableur Mini-Excel."""

    def __init__(self, initial_file: Path | None = None) -> None:
        super().__init__()
        self.workbook = Workbook()
        self.history = HistoryManager(max_steps=50)
        self.command_store = CommandHistoryStore()
        self.macro_library = PersonalMacroLibrary()
        self.macro_recorder = MacroRecorder()
        self._running_macro = False
        self._macro_quick_actions: list[QAction] = []
        self._keep_command_history_pref: bool | None = (
            self.command_store.get_keep_history_preference()
        )
        self._pending_commands: list[dict[str, str]] = []
        self._clipboard_buffer: ClipboardBuffer | None = None
        self.autosave = AutosaveManager()
        self._autosave_dirty = False
        self._syncing_format_actions = False
        self._print_settings = PrintSettings()
        self._find_dialog: FindDialog | None = None
        self._find_matches: list[tuple[int, int, int]] = []
        self._find_cursor: int = -1

        self.model = SpreadsheetModel(self.workbook, history=self.history, parent=self)
        self.view = SpreadsheetView(self.model, self)
        self.chart_panel = ChartPanel(self)
        self.chart_panel.setVisible(False)
        self.formula_bar = FormulaBar(
            self,
            registry=self.workbook.calculation_engine.formula_engine.registry,
        )
        self.sheet_tabs = SheetTabBar(self)

        self._status_cell_label = QLabel("A1 | Vide")
        self._status_macro_label = QLabel("")
        self._status_macro_label.setStyleSheet(
            "color: #dc2626; font-weight: 700; padding: 0 8px;"
        )
        self._status_macro_label.setVisible(False)
        self._status_dims_label = QLabel("")

        self._setup_ui()
        self._create_actions_and_menus()
        self._create_toolbar()
        self._connect_signals()

        self._autosave_timer = QTimer(self)
        self._autosave_timer.setInterval(60_000)
        self._autosave_timer.timeout.connect(self._run_autosave)
        self._autosave_timer.start()

        if initial_file is not None:
            self.open_file_path(initial_file)
            QTimer.singleShot(0, lambda: self._run_startup_prompts(check_recovery=False))
        else:
            self._sync_after_workbook_change()
            QTimer.singleShot(0, lambda: self._run_startup_prompts(check_recovery=True))

    def _setup_ui(self) -> None:
        self.resize(1280, 800)
        central = QWidget(self)
        layout = QVBoxLayout(central)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        self.splitter = QSplitter(Qt.Orientation.Horizontal, central)
        self.splitter.addWidget(self.view)
        self.splitter.addWidget(self.chart_panel)
        self.splitter.setSizes([880, 400])

        layout.addWidget(self.formula_bar)
        layout.addWidget(self.splitter, stretch=1)
        layout.addWidget(self.sheet_tabs)
        self.setCentralWidget(central)

        status = self.statusBar()
        status.addWidget(self._status_cell_label, stretch=1)
        status.addPermanentWidget(self._status_macro_label)
        status.addPermanentWidget(self._status_dims_label)

        self.setStyleSheet(
            """
            QMainWindow { background-color: #f8fafc; }
            QToolBar {
                background-color: #f1f5f9;
                border-bottom: 1px solid #cbd5e1;
                spacing: 3px;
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
        import_menu = file_menu.addMenu("Importer")
        act_imp_xlsx = QAction("Classeur Excel (.xlsx)...", self)
        act_imp_xlsx.triggered.connect(self.import_xlsx_dialog)
        import_menu.addAction(act_imp_xlsx)

        act_imp_csv = QAction("Fichier CSV (.csv)...", self)
        act_imp_csv.triggered.connect(self.import_csv_dialog)
        import_menu.addAction(act_imp_csv)

        export_menu = file_menu.addMenu("Exporter")
        act_exp_xlsx = QAction("Classeur Excel (.xlsx)...", self)
        act_exp_xlsx.triggered.connect(self.export_xlsx_dialog)
        export_menu.addAction(act_exp_xlsx)

        act_exp_csv = QAction("Feuille active en CSV (.csv)...", self)
        act_exp_csv.triggered.connect(self.export_csv_dialog)
        export_menu.addAction(act_exp_csv)

        act_exp_pdf = QAction("Feuille active en PDF (.pdf)...", self)
        act_exp_pdf.triggered.connect(self.export_pdf_dialog)
        export_menu.addAction(act_exp_pdf)

        file_menu.addSeparator()
        act_page_setup = QAction("Mise en page...", self)
        act_page_setup.triggered.connect(self.configure_print_settings)
        file_menu.addAction(act_page_setup)

        act_preview = QAction("Aperçu avant impression...", self)
        act_preview.triggered.connect(self.preview_print)
        file_menu.addAction(act_preview)

        act_print = QAction("Imprimer...", self)
        act_print.setShortcut(QKeySequence.StandardKey.Print)
        act_print.triggered.connect(self.print_current_sheet)
        file_menu.addAction(act_print)

        file_menu.addSeparator()

        self.action_quit = QAction("&Quitter", self)
        self.action_quit.setShortcut(QKeySequence.StandardKey.Quit)
        self.action_quit.triggered.connect(self.close)
        file_menu.addAction(self.action_quit)

        # Menu Édition
        edit_menu = menubar.addMenu("&Édition")

        self.action_undo = QAction("Annuler", self)
        self.action_undo.setShortcut(QKeySequence.StandardKey.Undo)
        self.action_undo.setEnabled(False)
        self.action_undo.triggered.connect(self.undo)
        edit_menu.addAction(self.action_undo)

        self.action_redo = QAction("Rétablir", self)
        self.action_redo.setShortcuts(
            [QKeySequence.StandardKey.Redo, QKeySequence("Ctrl+Shift+Z")]
        )
        self.action_redo.setEnabled(False)
        self.action_redo.triggered.connect(self.redo)
        edit_menu.addAction(self.action_redo)

        edit_menu.addSeparator()

        self.action_cut = QAction("Couper", self)
        self.action_cut.setShortcut(QKeySequence.StandardKey.Cut)
        self.action_cut.triggered.connect(self._cut_selection)
        edit_menu.addAction(self.action_cut)

        self.action_copy = QAction("Copier", self)
        self.action_copy.setShortcut(QKeySequence.StandardKey.Copy)
        self.action_copy.triggered.connect(self._copy_selection)
        edit_menu.addAction(self.action_copy)

        self.action_paste = QAction("Coller", self)
        self.action_paste.setShortcut(QKeySequence.StandardKey.Paste)
        self.action_paste.triggered.connect(self._paste_at_selection)
        edit_menu.addAction(self.action_paste)

        self.action_fill_down = QAction("Incrémenter vers le bas (+1)", self)
        self.action_fill_down.setShortcut(QKeySequence("Ctrl+D"))
        self.action_fill_down.triggered.connect(self._fill_down_selection)
        edit_menu.addAction(self.action_fill_down)

        edit_menu.addSeparator()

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
        self.action_find = QAction("Rechercher...", self)
        self.action_find.setShortcut(QKeySequence.StandardKey.Find)
        self.action_find.triggered.connect(self._open_find_dialog)
        edit_menu.addAction(self.action_find)

        edit_menu.addSeparator()
        self.action_command_history = QAction("Historique des commandes...", self)
        self.action_command_history.setShortcut(QKeySequence("Ctrl+H"))
        self.action_command_history.triggered.connect(self._open_command_history_dialog)
        edit_menu.addAction(self.action_command_history)

        self.action_keep_command_history = QAction(
            "Conserver l'historique des commandes", self, checkable=True
        )
        self.action_keep_command_history.setChecked(
            self._keep_command_history_pref is not False
        )
        self.action_keep_command_history.triggered.connect(self._set_keep_command_history)
        edit_menu.addAction(self.action_keep_command_history)

        # Menu Affichage
        view_menu = menubar.addMenu("&Affichage")
        self.action_toggle_formula_bar = QAction("Barre de formule", self, checkable=True)
        self.action_toggle_formula_bar.setChecked(True)
        self.action_toggle_formula_bar.toggled.connect(self.formula_bar.setVisible)
        view_menu.addAction(self.action_toggle_formula_bar)

        self.action_toggle_charts = QAction("Panneau des graphiques", self, checkable=True)
        self.action_toggle_charts.setChecked(False)
        self.action_toggle_charts.toggled.connect(self.chart_panel.setVisible)
        view_menu.addAction(self.action_toggle_charts)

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
        self.action_insert_function = QAction("Fonction (fx)...", self)
        self.action_insert_function.setShortcut(QKeySequence("Shift+F3"))
        self.action_insert_function.triggered.connect(lambda: self._open_function_browser(""))
        insert_menu.addAction(self.action_insert_function)

        self.action_insert_chart = QAction("Graphique...", self)
        self.action_insert_chart.triggered.connect(self._add_chart_dialog)
        insert_menu.addAction(self.action_insert_chart)

        # Menu Format (Étape 3)
        format_menu = menubar.addMenu("F&ormat")

        self.action_format_dialog = QAction("Format de cellule...", self)
        self.action_format_dialog.setShortcut(QKeySequence("Ctrl+1"))
        self.action_format_dialog.triggered.connect(self._open_format_dialog)
        format_menu.addAction(self.action_format_dialog)
        format_menu.addSeparator()

        self.action_bold = QAction("Gras", self, checkable=True)
        self.action_bold.setShortcut(QKeySequence.StandardKey.Bold)
        bold_font = QFont(self.action_bold.font())
        bold_font.setBold(True)
        self.action_bold.setFont(bold_font)
        self.action_bold.toggled.connect(lambda checked: self._apply_toggle_style("bold", checked))
        format_menu.addAction(self.action_bold)

        self.action_italic = QAction("Italique", self, checkable=True)
        self.action_italic.setShortcut(QKeySequence.StandardKey.Italic)
        italic_font = QFont(self.action_italic.font())
        italic_font.setItalic(True)
        self.action_italic.setFont(italic_font)
        self.action_italic.toggled.connect(
            lambda checked: self._apply_toggle_style("italic", checked)
        )
        format_menu.addAction(self.action_italic)

        self.action_underline = QAction("Souligné", self, checkable=True)
        self.action_underline.setShortcut(QKeySequence.StandardKey.Underline)
        self.action_underline.toggled.connect(
            lambda checked: self._apply_toggle_style("underline", checked)
        )
        format_menu.addAction(self.action_underline)

        format_menu.addSeparator()

        self.action_text_color = QAction("Couleur du texte...", self)
        self.action_text_color.triggered.connect(self._pick_text_color)
        format_menu.addAction(self.action_text_color)

        self.action_bg_color = QAction("Couleur de fond...", self)
        self.action_bg_color.triggered.connect(self._pick_bg_color)
        format_menu.addAction(self.action_bg_color)

        format_menu.addSeparator()

        # Sous-menu Alignement
        align_menu = format_menu.addMenu("Alignement")
        self.align_group = QActionGroup(self)
        self.align_group.setExclusive(False)

        self.action_align_left = QAction("Aligner à gauche", self, checkable=True)
        self.action_align_left.triggered.connect(lambda: self._apply_h_align("left"))
        self.action_align_center = QAction("Centrer", self, checkable=True)
        self.action_align_center.triggered.connect(lambda: self._apply_h_align("center"))
        self.action_align_right = QAction("Aligner à droite", self, checkable=True)
        self.action_align_right.triggered.connect(lambda: self._apply_h_align("right"))

        for act in (self.action_align_left, self.action_align_center, self.action_align_right):
            self.align_group.addAction(act)
            align_menu.addAction(act)

        align_menu.addSeparator()
        act_top = QAction("Aligner en haut", self)
        act_top.triggered.connect(lambda: self._apply_v_align("top"))
        act_mid = QAction("Centrer verticalement", self)
        act_mid.triggered.connect(lambda: self._apply_v_align("middle"))
        act_bot = QAction("Aligner en bas", self)
        act_bot.triggered.connect(lambda: self._apply_v_align("bottom"))
        align_menu.addActions([act_top, act_mid, act_bot])

        # Sous-menu Bordures
        border_menu = format_menu.addMenu("Bordures")
        self.border_menu = border_menu
        act_b_all = QAction("Toutes les bordures", self)
        act_b_all.triggered.connect(lambda: self._apply_border_preset("all"))
        act_b_out = QAction("Contour extérieur", self)
        act_b_out.triggered.connect(lambda: self._apply_border_preset("outline"))
        act_b_bot = QAction("Bordure inférieure", self)
        act_b_bot.triggered.connect(lambda: self._apply_border_preset("bottom"))
        act_b_none = QAction("Aucune bordure", self)
        act_b_none.triggered.connect(lambda: self._apply_border_preset("none"))
        border_menu.addActions([act_b_all, act_b_out, act_b_bot, act_b_none])

        # Sous-menu Format numérique
        num_menu = format_menu.addMenu("Format de nombre")
        act_fmt_gen = QAction("Standard", self)
        act_fmt_gen.triggered.connect(lambda: self._apply_number_format(None))
        act_fmt_num = QAction("Nombre (1 234,56)", self)
        act_fmt_num.triggered.connect(lambda: self._apply_number_format("number_2"))
        self.action_currency = QAction("Monétaire (€)", self)
        self.action_currency.triggered.connect(lambda: self._apply_number_format("currency_eur"))
        self.action_percent = QAction("Pourcentage (%)", self)
        self.action_percent.triggered.connect(lambda: self._apply_number_format("percent_2"))
        act_fmt_date = QAction("Date (JJ/MM/AAAA)", self)
        act_fmt_date.triggered.connect(lambda: self._apply_number_format("date_fr"))
        act_fmt_custom = QAction("Format personnalisé...", self)
        act_fmt_custom.triggered.connect(self._open_custom_format_dialog)
        num_menu.addActions(
            [
                act_fmt_gen,
                act_fmt_num,
                self.action_currency,
                self.action_percent,
                act_fmt_date,
                act_fmt_custom,
            ]
        )

        format_menu.addSeparator()
        self.action_merge_cells = QAction("Fusionner les cellules", self)
        self.action_merge_cells.triggered.connect(self._merge_selected_cells)
        format_menu.addAction(self.action_merge_cells)

        self.action_unmerge_cells = QAction("Scinder les cellules", self)
        self.action_unmerge_cells.triggered.connect(self._unmerge_selected_cells)
        format_menu.addAction(self.action_unmerge_cells)

        format_menu.addSeparator()
        self.action_clear_formatting = QAction("Effacer la mise en forme", self)
        self.action_clear_formatting.triggered.connect(self._clear_formatting)
        format_menu.addAction(self.action_clear_formatting)

        format_menu.addSeparator()
        self.action_cond_format = QAction("Mise en forme conditionnelle...", self)
        self.action_cond_format.triggered.connect(self._open_conditional_format_dialog)
        format_menu.addAction(self.action_cond_format)

        # Menu Données (Étape 5)
        data_menu = menubar.addMenu("&Données")
        act_sort_dlg = QAction("Trier...", self)
        act_sort_dlg.triggered.connect(self._open_sort_dialog)
        data_menu.addAction(act_sort_dlg)

        act_sort_asc = QAction("Tri rapide croissant (A → Z)", self)
        act_sort_asc.triggered.connect(lambda: self._quick_sort(ascending=True))
        data_menu.addAction(act_sort_asc)

        act_sort_desc = QAction("Tri rapide décroissant (Z → A)", self)
        act_sort_desc.triggered.connect(lambda: self._quick_sort(ascending=False))
        data_menu.addAction(act_sort_desc)

        data_menu.addSeparator()
        act_filter_col = QAction("Filtrer la colonne active...", self)
        act_filter_col.triggered.connect(self._open_filter_dialog)
        data_menu.addAction(act_filter_col)

        act_clear_filters = QAction("Effacer tous les filtres", self)
        act_clear_filters.triggered.connect(self._clear_all_filters)
        data_menu.addAction(act_clear_filters)

        data_menu.addSeparator()
        act_dedup = QAction("Supprimer les doublons...", self)
        act_dedup.triggered.connect(self._open_remove_duplicates_dialog)
        data_menu.addAction(act_dedup)

        # Menu Macros
        self.macros_menu = menubar.addMenu("&Macros")
        self.action_macro_manager = QAction("Gestionnaire de macros...", self)
        self.action_macro_manager.setShortcut(QKeySequence("Alt+F8"))
        self.action_macro_manager.triggered.connect(self._open_macro_manager)
        self.macros_menu.addAction(self.action_macro_manager)

        self.action_macro_record = QAction("Enregistrer une macro...", self)
        self.action_macro_record.triggered.connect(self._toggle_macro_recording)
        self.macros_menu.addAction(self.action_macro_record)

        self.action_macro_relative = QAction(
            "Utiliser les références relatives", self, checkable=True
        )
        self.action_macro_relative.setChecked(False)
        self.action_macro_relative.toggled.connect(self._set_macro_relative_mode)
        self.macros_menu.addAction(self.action_macro_relative)

        self._macros_separator = self.macros_menu.addSeparator()
        self._rebuild_macros_menu()

        # Menu Aide
        help_menu = menubar.addMenu("Ai&de")
        self.action_documentation = QAction("&Documentation complète...", self)
        self.action_documentation.setShortcut(QKeySequence(Qt.Key.Key_F1))
        self.action_documentation.triggered.connect(self._open_documentation)
        help_menu.addAction(self.action_documentation)

        self.action_functions_help = QAction("Catalogue des fonctions (fx)...", self)
        self.action_functions_help.triggered.connect(lambda: self._open_function_browser(""))
        help_menu.addAction(self.action_functions_help)

        self.action_roadmap = QAction("Fonctionnalités disponibles (v1.0)", self)
        self.action_roadmap.triggered.connect(self._show_step_status)
        help_menu.addAction(self.action_roadmap)

        self.action_settings = QAction("&Paramètres système...", self)
        self.action_settings.triggered.connect(self._open_system_settings)
        help_menu.addAction(self.action_settings)

        self.action_install_app = QAction("&Installer l'application...", self)
        self.action_install_app.setToolTip(
            "Ajoute Mini-Excel au menu des applications et au bureau "
            "(raccourci avec icône). Idéal pour les débutants."
        )
        self.action_install_app.triggered.connect(self._install_application)
        help_menu.addAction(self.action_install_app)

        self.action_project_website = QAction("Site &web du projet...", self)
        self.action_project_website.setToolTip(
            "Ouvre dans votre navigateur la page de présentation de Mini-Excel, "
            "servie directement par l'application (sans Internet)."
        )
        self.action_project_website.triggered.connect(self._open_project_website)
        help_menu.addAction(self.action_project_website)

        self.action_about = QAction("À propos de Mini-Excel", self)
        self.action_about.triggered.connect(self._show_about)
        help_menu.addAction(self.action_about)

        self._apply_menu_icons()

    # ------------------------------------------------------------------
    # Icônes des menus, du hamburger et des actions (thème système, sinon glyphe)
    # ------------------------------------------------------------------

    _ICON_MAP: dict[str, tuple[str, str, str]] = {
        # Catégories (barre de menus + hamburger)
        "&Fichier": ("folder", "▤", "#2563eb"),
        "&Édition": ("accessories-text-editor", "✎", "#16a34a"),
        "&Affichage": ("video-display", "◱", "#7c3aed"),
        "&Insertion": ("list-add", "+", "#0891b2"),
        "F&ormat": ("preferences-desktop-font", "F", "#d97706"),
        "&Données": ("view-filter", "▽", "#dc2626"),
        "&Macros": ("media-record", "●", "#db2777"),
        "Ai&de": ("help-browser", "?", "#475569"),
        # Sous-menus
        "Importer": ("document-import", "↧", "#2563eb"),
        "Exporter": ("document-export", "↥", "#2563eb"),
        "Alignement": ("format-justify-center", "≡", "#d97706"),
        "Bordures": ("border-all", "▢", "#d97706"),
        "Format de nombre": ("format-number", "#", "#d97706"),
        # Fichier
        "&Nouveau classeur": ("document-new", "▣", "#2563eb"),
        "&Ouvrir...": ("document-open", "▢", "#2563eb"),
        "&Enregistrer": ("document-save", "▼", "#2563eb"),
        "Enregistrer &sous...": ("document-save-as", "▼+", "#2563eb"),
        "Classeur Excel (.xlsx)...": ("application-vnd.oasis.opendocument.spreadsheet", "X", "#16a34a"),
        "Fichier CSV (.csv)...": ("text-x-generic", "C", "#16a34a"),
        "Feuille active en CSV (.csv)...": ("text-x-generic", "C", "#16a34a"),
        "Feuille active en PDF (.pdf)...": ("application-pdf", "P", "#dc2626"),
        "Mise en page...": ("document-page-setup", "◱", "#2563eb"),
        "Aperçu avant impression...": ("document-print-preview", "⌕", "#2563eb"),
        "Imprimer...": ("document-print", "⎙", "#2563eb"),
        "&Quitter": ("application-exit", "✕", "#dc2626"),
        # Édition
        "Annuler": ("edit-undo", "↺", "#d97706"),
        "Rétablir": ("edit-redo", "↻", "#16a34a"),
        "Couper": ("edit-cut", "✂", "#dc2626"),
        "Copier": ("edit-copy", "⧉", "#2563eb"),
        "Coller": ("edit-paste", "📋", "#16a34a"),
        "Incrémenter vers le bas (+1)": ("edit-fill", "↓+", "#0891b2"),
        "Modifier la cellule": ("accessories-text-editor", "F2", "#16a34a"),
        "Effacer le contenu": ("edit-clear", "⌫", "#dc2626"),
        "Renommer la feuille active...": ("edit-rename", "R", "#7c3aed"),
        "Rechercher...": ("edit-find", "⌕", "#2563eb"),
        "Historique des commandes...": ("view-history", "⏱", "#475569"),
        "Conserver l'historique des commandes": ("view-history", "⏱", "#475569"),
        # Affichage
        "Barre d'outils": ("toolbar", "▤", "#475569"),
        "Barre de formule": ("input-keyboard", "fx", "#0891b2"),
        "Panneau des graphiques": ("office-chart-line", "▦", "#0891b2"),
        "Barre d'état": ("dialog-information", "⋮", "#475569"),
        # Insertion
        "Insérer une ligne": ("insert-table-row", "R+", "#0891b2"),
        "Insérer une colonne": ("insert-table-column", "C+", "#0891b2"),
        "Supprimer la ligne active": ("list-remove", "R−", "#dc2626"),
        "Supprimer la colonne active": ("list-remove", "C−", "#dc2626"),
        "Ajouter une feuille": ("tab-new", "T+", "#0891b2"),
        "Fonction (fx)...": ("insert-math-expression", "fx", "#7c3aed"),
        "Catalogue des fonctions (fx)...": ("insert-math-expression", "fx", "#7c3aed"),
        "Graphique...": ("office-chart-bar", "▦", "#d97706"),
        # Format
        "Format de cellule...": ("preferences-desktop-font", "F", "#d97706"),
        "Gras": ("format-text-bold", "G", "#0f172a"),
        "Italique": ("format-text-italic", "I", "#0f172a"),
        "Souligné": ("format-text-underline", "S", "#0f172a"),
        "Couleur du texte...": ("format-text-color", "A", "#dc2626"),
        "Couleur de fond...": ("fill-color", "█", "#eab308"),
        "Aligner à gauche": ("format-justify-left", "⇤", "#d97706"),
        "Centrer": ("format-justify-center", "≡", "#d97706"),
        "Aligner à droite": ("format-justify-right", "⇥", "#d97706"),
        "Aligner en haut": ("format-align-vertical-top", "↑", "#d97706"),
        "Centrer verticalement": ("format-align-vertical-center", "•", "#d97706"),
        "Aligner en bas": ("format-align-vertical-bottom", "↓", "#d97706"),
        "Toutes les bordures": ("border-all", "▦", "#d97706"),
        "Contour extérieur": ("border-outline", "▢", "#d97706"),
        "Bordure inférieure": ("border-bottom", "▁", "#d97706"),
        "Aucune bordure": ("border-none", "∅", "#94a3b8"),
        "Standard": ("format-number", "1", "#d97706"),
        "Nombre (1 234,56)": ("format-number", "#", "#d97706"),
        "Monétaire (€)": ("currency-eur", "€", "#16a34a"),
        "Pourcentage (%)": ("format-percent", "%", "#2563eb"),
        "Date (JJ/MM/AAAA)": ("office-calendar", "D", "#7c3aed"),
        "Format personnalisé...": ("preferences-other", "⚙", "#d97706"),
        "Fusionner les cellules": ("merge-cells", "⊞", "#0891b2"),
        "Scinder les cellules": ("split-cells", "⊟", "#dc2626"),
        "Effacer la mise en forme": ("edit-clear-all", "↺", "#94a3b8"),
        "Mise en forme conditionnelle...": ("color-management", "✱", "#db2777"),
        # Données
        "Trier...": ("view-sort", "S", "#2563eb"),
        "Tri rapide croissant (A → Z)": ("view-sort-ascending", "↑", "#16a34a"),
        "Tri rapide décroissant (Z → A)": ("view-sort-descending", "↓", "#dc2626"),
        "Filtrer la colonne active...": ("view-filter", "▽", "#2563eb"),
        "Effacer tous les filtres": ("edit-clear", "✕", "#94a3b8"),
        "Supprimer les doublons...": ("edit-delete", "⋯", "#dc2626"),
        # Macros
        "Gestionnaire de macros...": ("system-run", "▶", "#db2777"),
        "Enregistrer une macro...": ("media-record", "●", "#dc2626"),
        "Utiliser les références relatives": ("media-playback-start", "R", "#475569"),
        # Aide
        "&Documentation complète...": ("help-contents", "?", "#2563eb"),
        "&Paramètres système...": ("preferences-system", "⚙", "#475569"),
        "Site &web du projet...": ("web-browser", "W", "#2563eb"),
        "Fonctionnalités disponibles (v1.0)": ("task-complete", "✔", "#16a34a"),
        "À propos de Mini-Excel": ("help-about", "i", "#475569"),
    }

    def _glyph_icon(self, text: str, color: str) -> QIcon:
        """Dessine un glyphe coloré comme icône de secours."""
        pixmap = QPixmap(24, 24)
        pixmap.fill(Qt.GlobalColor.transparent)
        painter = QPainter(pixmap)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        font = QFont()
        font.setPixelSize(15)
        font.setBold(True)
        painter.setFont(font)
        painter.setPen(QColor(color))
        painter.drawText(pixmap.rect(), Qt.AlignmentFlag.AlignCenter, text)
        painter.end()
        return QIcon(pixmap)

    def _menu_icon(self, theme: str, glyph: str, color: str) -> QIcon:
        icon = QIcon.fromTheme(theme)
        return icon if not icon.isNull() else self._glyph_icon(glyph, color)

    def _apply_menu_icons(self) -> None:
        """Applique une icône à chaque menu et action, d'après son libellé."""

        def walk(menu: QMenu) -> None:
            for action in menu.actions():
                submenu = action.menu()
                if submenu is not None:
                    walk(submenu)
                spec = self._ICON_MAP.get(action.text())
                if spec is not None:
                    action.setIcon(self._menu_icon(*spec))

        for menu_action in self.menuBar().actions():
            top_menu = menu_action.menu()
            if top_menu is None:
                continue
            spec = self._ICON_MAP.get(top_menu.title())
            if spec is not None:
                top_menu.setIcon(self._menu_icon(*spec))
            walk(top_menu)

    def _create_toolbar(self) -> None:
        self.main_toolbar = QToolBar("Barre d'outils principale", self)
        self.main_toolbar.setMovable(False)
        self.addToolBar(Qt.ToolBarArea.TopToolBarArea, self.main_toolbar)

        self._create_hamburger_button()

        self.main_toolbar.addAction(self.action_new)
        self.main_toolbar.addAction(self.action_open)
        self.main_toolbar.addAction(self.action_save)
        self.main_toolbar.addSeparator()

        self.main_toolbar.addAction(self.action_undo)
        self.main_toolbar.addAction(self.action_redo)
        self.main_toolbar.addSeparator()

        self.main_toolbar.addAction(self.action_copy)
        self.main_toolbar.addAction(self.action_cut)
        self.main_toolbar.addAction(self.action_paste)
        self.main_toolbar.addSeparator()

        # Mise en forme rapide
        self.action_bold.setText("G")
        self.action_bold.setToolTip("Gras (Ctrl+B)")
        self.action_italic.setText("I")
        self.action_italic.setToolTip("Italique (Ctrl+I)")
        self.action_underline.setText("S")
        self.action_underline.setToolTip("Souligné (Ctrl+U)")
        self.main_toolbar.addAction(self.action_bold)
        self.main_toolbar.addAction(self.action_italic)
        self.main_toolbar.addAction(self.action_underline)

        self.action_text_color.setText("Texte A")
        self.action_text_color.setToolTip("Couleur du texte")
        self.action_bg_color.setText("Fond")
        self.action_bg_color.setToolTip("Couleur de fond")
        self.main_toolbar.addAction(self.action_text_color)
        self.main_toolbar.addAction(self.action_bg_color)

        border_btn = QToolButton(self)
        border_btn.setText("Bordures")
        border_btn.setToolTip("Bordures")
        border_btn.setIcon(self._menu_icon("border-all", "▢", "#d97706"))
        border_btn.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        border_btn.setMenu(self.border_menu)
        self.main_toolbar.addWidget(border_btn)

        self.main_toolbar.addSeparator()
        self.action_align_left.setText("Gauche")
        self.action_align_center.setText("Centré")
        self.action_align_right.setText("Droite")
        self.main_toolbar.addAction(self.action_align_left)
        self.main_toolbar.addAction(self.action_align_center)
        self.main_toolbar.addAction(self.action_align_right)

        self.main_toolbar.addSeparator()
        self.action_currency.setText("€")
        self.action_currency.setToolTip("Format monétaire (€)")
        self.action_percent.setText("%")
        self.action_percent.setToolTip("Format pourcentage (%)")
        self.main_toolbar.addAction(self.action_currency)
        self.main_toolbar.addAction(self.action_percent)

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
            toggle_spec = self._ICON_MAP.get("Barre d'outils")
            if toggle_spec is not None:
                action_toggle_toolbar.setIcon(self._menu_icon(*toggle_spec))
            view_menu.insertAction(self.action_toggle_formula_bar, action_toggle_toolbar)

        # Façon LibreOffice : boutons icônes seuls (les libellés restent dans
        # les menus et les info-bulles)
        self.main_toolbar.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonIconOnly)

        toolbar_tooltips = {
            self.action_new: "Créer un nouveau classeur vide (Ctrl+N).",
            self.action_open: "Ouvrir un classeur existant (.mxl, .xlsx ou .csv) (Ctrl+O).",
            self.action_save: "Enregistrer le classeur courant (Ctrl+S). Pensez à sauvegarder régulièrement !",
            self.action_undo: "Annuler la dernière action (Ctrl+Z).",
            self.action_redo: "Rétablir la dernière action annulée (Ctrl+Y).",
            self.action_copy: "Copier la plage sélectionnée (Ctrl+C). Les formules s'adaptent au collage.",
            self.action_cut: "Couper la plage sélectionnée pour la coller ailleurs (Ctrl+X).",
            self.action_paste: "Coller la plage copiée ou coupée à l'emplacement sélectionné (Ctrl+V).",
            self.action_text_color: "Changer la couleur du texte des cellules sélectionnées.",
            self.action_bg_color: "Changer la couleur de fond des cellules sélectionnées.",
            self.action_align_left: "Aligner le contenu des cellules à gauche.",
            self.action_align_center: "Centrer le contenu des cellules.",
            self.action_align_right: "Aligner le contenu des cellules à droite.",
            self.action_insert_row: "Insérer une ligne vide au-dessus de la cellule active.",
            self.action_insert_col: "Insérer une colonne vide à gauche de la cellule active.",
            self.action_clear_cell: "Effacer le contenu des cellules sélectionnées (Suppr).",
            self.action_add_sheet: "Ajouter une nouvelle feuille au classeur.",
        }
        for action, tip in toolbar_tooltips.items():
            action.setToolTip(tip)

    def _create_hamburger_button(self) -> None:
        """Ajoute le bouton ☰ regroupant toutes les fonctionnalités par catégorie."""
        self.hamburger_button = QToolButton(self)
        self.hamburger_button.setText("☰")
        self.hamburger_button.setToolTip("Toutes les fonctionnalités, par catégorie")
        self.hamburger_button.setIcon(self._menu_icon("open-menu", "☰", "#1d4ed8"))
        self.hamburger_button.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        self.hamburger_button.setStyleSheet(
            "QToolButton { font-size: 15px; font-weight: 700; padding: 3px 10px; }"
            "QToolButton::menu-indicator { image: none; }"
        )

        hamburger_menu = QMenu("Toutes les fonctionnalités", self.hamburger_button)
        for menu_action in self.menuBar().actions():
            submenu = menu_action.menu()
            if submenu is not None:
                hamburger_menu.addMenu(submenu)
        self.hamburger_button.setMenu(hamburger_menu)

        self.main_toolbar.addWidget(self.hamburger_button)
        self.main_toolbar.addSeparator()

    def _connect_signals(self) -> None:
        self.model.sheetModified.connect(self._on_workbook_modified)
        self.model.historyChanged.connect(self._update_undo_redo_actions)
        self.model.commandLogged.connect(self._log_command)
        self.model.macroActionCaptured.connect(self._on_model_macro_action)
        self.view.geometryModified.connect(self._on_workbook_modified)
        self.view.activeCellChanged.connect(self._on_active_cell_changed)
        self.view.copyRequested.connect(self._copy_selection)
        self.view.cutRequested.connect(self._cut_selection)
        self.view.pasteRequested.connect(self._paste_at_selection)
        self.view.mergeRequested.connect(self._merge_selected_cells)
        self.view.unmergeRequested.connect(self._unmerge_selected_cells)
        self.view.formatRequested.connect(self._open_format_dialog)
        self.view.insertRowRequested.connect(self._insert_row_at_cursor)
        self.view.deleteRowRequested.connect(self._delete_row_at_cursor)
        self.view.insertColRequested.connect(self._insert_col_at_cursor)
        self.view.deleteColRequested.connect(self._delete_col_at_cursor)
        self.view.rangeMoveRequested.connect(self._move_range_by_drag)
        self.view.fillRangeRequested.connect(self._autofill_range_by_drag)
        self.view.fillDownRequested.connect(self._fill_down_selection)

        self.formula_bar.commitRequested.connect(self._on_formula_bar_commit)
        self.formula_bar.cancelRequested.connect(lambda: self.view.setFocus())
        self.formula_bar.browseFunctionsRequested.connect(self._open_function_browser)
        self.formula_bar.formulaReferencesChanged.connect(
            self._highlight_formula_references
        )

        self.sheet_tabs.sheetSelected.connect(self._select_sheet)
        self.sheet_tabs.addSheetRequested.connect(self._add_sheet)
        self.sheet_tabs.renameSheetRequested.connect(self._rename_sheet)
        self.sheet_tabs.duplicateSheetRequested.connect(self._duplicate_sheet)
        self.sheet_tabs.deleteSheetRequested.connect(self._delete_sheet)
        self.sheet_tabs.sheetMoved.connect(self._move_sheet)

        self.chart_panel.addChartRequested.connect(self._add_chart_dialog)
        self.chart_panel.editChartRequested.connect(self._edit_chart_dialog)
        self.chart_panel.deleteChartRequested.connect(self._delete_chart)
        self.chart_panel.chartSelectionChanged.connect(self._on_chart_selection_changed)

    def _on_workbook_modified(self) -> None:
        self.workbook.modified = True
        self._autosave_dirty = True
        self._update_window_title()
        self.chart_panel.refresh()
        self._update_undo_redo_actions()
        r, c = self.workbook.active_sheet.active_cell
        self._on_active_cell_changed(r, c)

    def _update_window_title(self) -> None:
        name = self.workbook.file_path.name if self.workbook.file_path else "Sans titre"
        dirty = " *" if self.workbook.modified else ""
        self.setWindowTitle(f"Mini-Excel — {name}{dirty}")

    def _update_undo_redo_actions(self) -> None:
        self.action_undo.setEnabled(self.history.can_undo)
        self.action_undo.setText(
            f"Annuler ({self.history.undo_description})"
            if self.history.can_undo
            else "Annuler"
        )
        self.action_redo.setEnabled(self.history.can_redo)
        self.action_redo.setText(
            f"Rétablir ({self.history.redo_description})"
            if self.history.can_redo
            else "Rétablir"
        )

    def _sync_after_workbook_change(self) -> None:
        sheet = self.workbook.active_sheet
        self.formula_bar.set_registry(
            self.workbook.calculation_engine.formula_engine.registry
        )
        self.model.set_workbook(self.workbook)
        self.view.apply_sheet_dimensions(sheet)
        self.view.sync_hidden_rows(sheet)
        self.view.sync_merged_cells(sheet)
        self.chart_panel.set_worksheet(sheet)
        if sheet.charts and not self.chart_panel.isVisible():
            self.action_toggle_charts.setChecked(True)
        self.sheet_tabs.set_sheets(
            [s.name for s in self.workbook.sheets],
            self.workbook.active_sheet_index,
        )
        self._update_undo_redo_actions()
        self._update_window_title()
        self._rebuild_macros_menu()
        r, c = sheet.active_cell
        self._on_active_cell_changed(r, c)

    def _sync_format_toolbar_state(self, row: int, col: int) -> None:
        cell = self.workbook.active_sheet.get_cell(row, col)
        style = CellStyle.from_dict(cell.style if cell else None)
        self._syncing_format_actions = True
        try:
            self.action_bold.setChecked(style.bold)
            self.action_italic.setChecked(style.italic)
            self.action_underline.setChecked(style.underline)
            self.action_align_left.setChecked(style.h_align == "left")
            self.action_align_center.setChecked(style.h_align == "center")
            self.action_align_right.setChecked(style.h_align == "right")
        finally:
            self._syncing_format_actions = False

    def _on_active_cell_changed(self, row: int, col: int) -> None:
        sheet = self.workbook.active_sheet
        if not (0 <= row < sheet.row_count and 0 <= col < sheet.col_count):
            return
        self.chart_panel.clear_selection(emit_signal=False)
        ref = cell_ref(row, col)
        raw_text = sheet.get_edit_text(row, col)
        self.formula_bar.set_cell_info(ref, raw_text)
        self._sync_format_toolbar_state(row, col)

        cell = sheet.get_cell(row, col)
        dtype = cell.data_type if cell is not None else CellDataType.EMPTY
        if cell is not None and isinstance(cell.value, FormulaError):
            info = f"{ref} | Erreur {cell.value.code} : {cell.value.message}"
        elif cell is not None and dtype == CellDataType.FORMULA:
            info = f"{ref} | Formule → {cell.display_text()}"
        else:
            info = f"{ref} | {_DATA_TYPE_LABELS[dtype]}"
        self._status_cell_label.setText(info)
        self._status_dims_label.setText(
            f"Feuille : {sheet.name} ({sheet.row_count} lignes × {sheet.col_count} colonnes)"
        )

    def _on_formula_bar_commit(self, text: str) -> None:
        idx = self.view.currentIndex()
        if not idx.isValid():
            idx = self.model.index(0, 0)
        self.model.setData(idx, text, Qt.ItemDataRole.EditRole)
        self._on_active_cell_changed(idx.row(), idx.column())
        self.view.setFocus()

    def _highlight_formula_references(self, formula_text: str) -> None:
        """Met en surbrillance sur la grille les cellules référencées par une formule."""
        if not formula_text or not formula_text.strip().startswith("="):
            self.model.clear_reference_highlights()
            return
        active_name = self.workbook.active_sheet.name.lower()
        spans = extract_formula_references(formula_text)
        ranges = [
            (span.r1, span.c1, span.r2, span.c2)
            for span in spans
            if span.sheet_name is None or span.sheet_name.lower() == active_name
        ]
        self.model.set_reference_highlights(ranges)

    def _on_chart_selection_changed(self, info: Any) -> None:
        """Met en surbrillance dans la grille les cellules associées au graphique."""
        if info is None:
            self.model.clear_reference_highlights()
            return
        self.model.set_reference_highlights(info.highlight_ranges)
        if info.focus_coord is not None:
            fr, fc = info.focus_coord
            self.view.scrollTo(self.model.index(fr, fc))
        self.statusBar().showMessage(f"Graphique : {info.summary}", 6000)

    # ------------------------------------------------------------------
    # Actions de mise en forme (Étape 3)
    # ------------------------------------------------------------------

    def _apply_toggle_style(self, attr: str, checked: bool) -> None:
        if self._syncing_format_actions:
            return
        coords = self.view.selected_coords()
        if coords:
            self.model.apply_style(coords, **{attr: checked})

    def _apply_h_align(self, align: str) -> None:
        if self._syncing_format_actions:
            return
        coords = self.view.selected_coords()
        if coords:
            self.model.apply_style(coords, h_align=align)
            r, c = self.workbook.active_sheet.active_cell
            self._sync_format_toolbar_state(r, c)

    def _apply_v_align(self, align: str) -> None:
        coords = self.view.selected_coords()
        if coords:
            self.model.apply_style(coords, v_align=align)

    def _pick_text_color(self) -> None:
        coords = self.view.selected_coords()
        if not coords:
            return
        r, c = coords[0]
        cell = self.workbook.active_sheet.get_cell(r, c)
        initial = QColor(cell.style.get("text_color", "#0f172a")) if cell else QColor("#0f172a")
        color = QColorDialog.getColor(initial, self, "Couleur du texte")
        if color.isValid():
            self.model.apply_style(coords, text_color=color.name())

    def _pick_bg_color(self) -> None:
        coords = self.view.selected_coords()
        if not coords:
            return
        r, c = coords[0]
        cell = self.workbook.active_sheet.get_cell(r, c)
        initial = QColor(cell.style.get("bg_color", "#fef08a")) if cell else QColor("#fef08a")
        color = QColorDialog.getColor(initial, self, "Couleur de fond")
        if color.isValid():
            self.model.apply_style(coords, bg_color=color.name())

    def _apply_border_preset(self, preset: str) -> None:
        coords = self.view.selected_coords()
        if coords:
            self.model.apply_border_preset(coords, preset)

    def _apply_number_format(self, number_format: str | None) -> None:
        coords = self.view.selected_coords()
        if coords:
            self.model.apply_number_format(coords, number_format)

    def _open_custom_format_dialog(self) -> None:
        coords = self.view.selected_coords()
        if not coords:
            return
        r, c = coords[0]
        cell = self.workbook.active_sheet.get_cell(r, c)
        current_fmt = cell.number_format if cell and cell.number_format else ""
        pattern, ok = QInputDialog.getText(
            self,
            "Format numérique personnalisé",
            'Entrez un motif (ex: #,##0.0 "kg", 0.00%, dd/mm/yyyy) :',
            text=current_fmt,
        )
        if ok:
            cleaned = pattern.strip()
            self.model.apply_number_format(coords, cleaned if cleaned else None)

    def _open_format_dialog(self) -> None:
        coords = self.view.selected_coords()
        if not coords:
            return
        r, c = coords[0]
        cell = self.workbook.active_sheet.get_cell(r, c)
        style = CellStyle.from_dict(cell.style if cell else None)
        num_fmt = cell.number_format if cell else None
        sample = cell.value if cell else 1234.56

        dlg = FormatCellsDialog(style, num_fmt, sample, self)
        if dlg.exec() == dlg.DialogCode.Accepted:
            chosen_style = dlg.selected_style()
            chosen_fmt = dlg.selected_number_format()
            self.model.apply_style(
                coords,
                font_family=chosen_style.font_family,
                font_size=chosen_style.font_size,
                bold=chosen_style.bold,
                italic=chosen_style.italic,
                underline=chosen_style.underline,
                text_color=chosen_style.text_color,
                bg_color=chosen_style.bg_color,
                h_align=chosen_style.h_align,
                v_align=chosen_style.v_align,
                borders=chosen_style.borders,
            )
            self.model.apply_number_format(coords, chosen_fmt)
            self._sync_format_toolbar_state(r, c)

    def _clear_formatting(self) -> None:
        coords = self.view.selected_coords()
        if coords:
            self.model.clear_formatting(coords)
            r, c = self.workbook.active_sheet.active_cell
            self._sync_format_toolbar_state(r, c)

    # ------------------------------------------------------------------
    # Gestion des fichiers et feuilles
    # ------------------------------------------------------------------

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
        self.history.clear()
        self._autosave_dirty = False
        self.autosave.clear_recovery()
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
        """Charge un fichier .mxl (ou importe .xlsx / .csv) dans la fenêtre."""
        ext = path.suffix.lower()
        if ext == ".xlsx":
            try:
                loaded, warnings = import_xlsx_to_workbook(path)
            except XlsxFormatError as exc:
                QMessageBox.critical(self, "Erreur d'import XLSX", str(exc))
                return
            self.workbook = loaded
            self.history.clear()
            self._autosave_dirty = False
            self._sync_after_workbook_change()
            self._show_compat_warnings("Importation XLSX", warnings)
            self.statusBar().showMessage(f"Classeur Excel importé : {path.name}", 4000)
            return

        if ext == ".csv":
            try:
                loaded, warnings = import_csv_to_workbook(path)
            except CsvFormatError as exc:
                QMessageBox.critical(self, "Erreur d'import CSV", str(exc))
                return
            self.workbook = loaded
            self.history.clear()
            self._autosave_dirty = False
            self._sync_after_workbook_change()
            self.statusBar().showMessage(f"Fichier CSV importé : {path.name}", 4000)
            return

        try:
            loaded = load_workbook(path)
        except NativeFormatError as exc:
            QMessageBox.critical(self, "Erreur d'ouverture", str(exc))
            return
        self.workbook = loaded
        self.history.clear()
        self._autosave_dirty = False
        self._sync_after_workbook_change()
        self.statusBar().showMessage(f"Classeur ouvert : {path.name}", 4000)

    def _show_compat_warnings(self, title: str, warnings: list[str]) -> None:
        if not warnings:
            return
        QMessageBox.information(
            self,
            f"{title} — Avertissements de compatibilité",
            "Certains éléments Excel ne sont pas intégralement pris en charge :\n\n• "
            + "\n• ".join(warnings),
        )

    def import_xlsx_dialog(self) -> None:
        """Importe un fichier .xlsx."""
        if not self._confirm_discard_if_modified():
            return
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Importer un classeur Excel (.xlsx)",
            "",
            "Classeur Excel (*.xlsx);;Tous les fichiers (*)",
        )
        if not file_path:
            return
        try:
            loaded, warnings = import_xlsx_to_workbook(Path(file_path))
        except XlsxFormatError as exc:
            QMessageBox.critical(self, "Erreur d'import XLSX", str(exc))
            return
        self.workbook = loaded
        self.history.clear()
        self._autosave_dirty = False
        self._sync_after_workbook_change()
        self._show_compat_warnings("Importation XLSX", warnings)
        self.statusBar().showMessage(f"XLSX importé : {Path(file_path).name}", 4000)

    def export_xlsx_dialog(self) -> None:
        """Exporte le classeur complet au format .xlsx."""
        default_name = (
            str(self.workbook.file_path.with_suffix(".xlsx"))
            if self.workbook.file_path
            else "classeur.xlsx"
        )
        file_path, _ = QFileDialog.getSaveFileName(
            self,
            "Exporter au format Excel (.xlsx)",
            default_name,
            "Classeur Excel (*.xlsx)",
        )
        if not file_path:
            return
        try:
            out_path, warnings = export_workbook_to_xlsx(self.workbook, Path(file_path))
        except XlsxFormatError as exc:
            QMessageBox.critical(self, "Erreur d'export XLSX", str(exc))
            return
        self._show_compat_warnings("Exportation XLSX", warnings)
        self.statusBar().showMessage(f"Exporté vers : {out_path.name}", 4000)

    def import_csv_dialog(self) -> None:
        """Importe un fichier CSV avec choix du séparateur et de l'encodage."""
        if not self._confirm_discard_if_modified():
            return
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Importer un fichier CSV",
            "",
            "Fichiers CSV (*.csv *.txt);;Tous les fichiers (*)",
        )
        if not file_path:
            return
        dlg = CsvOptionsDialog(is_export=False, parent=self)
        if dlg.exec() != dlg.DialogCode.Accepted:
            return
        try:
            loaded, warnings = import_csv_to_workbook(Path(file_path), dlg.options())
        except CsvFormatError as exc:
            QMessageBox.critical(self, "Erreur d'import CSV", str(exc))
            return
        self.workbook = loaded
        self.history.clear()
        self._autosave_dirty = False
        self._sync_after_workbook_change()
        msg = warnings[0] if warnings else f"CSV importé : {Path(file_path).name}"
        self.statusBar().showMessage(msg, 5000)

    def export_csv_dialog(self) -> None:
        """Exporte la feuille active vers un fichier CSV."""
        default_name = f"{self.workbook.active_sheet.name}.csv"
        file_path, _ = QFileDialog.getSaveFileName(
            self,
            "Exporter la feuille en CSV",
            default_name,
            "Fichiers CSV (*.csv)",
        )
        if not file_path:
            return
        dlg = CsvOptionsDialog(is_export=True, parent=self)
        if dlg.exec() != dlg.DialogCode.Accepted:
            return
        try:
            out_path = export_sheet_to_csv(
                self.workbook.active_sheet, Path(file_path), dlg.options()
            )
        except CsvFormatError as exc:
            QMessageBox.critical(self, "Erreur d'export CSV", str(exc))
            return
        self.statusBar().showMessage(f"CSV exporté : {out_path.name}", 4000)

    def configure_print_settings(self) -> bool:
        """Ouvre le dialogue de mise en page (orientation, marges, ajustement)."""
        dlg = PrintSettingsDialog(self._print_settings, self)
        if dlg.exec() == dlg.DialogCode.Accepted:
            self._print_settings = dlg.settings()
            return True
        return False

    def export_pdf_dialog(self) -> None:
        """Exporte la feuille active en PDF après validation de la mise en page."""
        if not self.configure_print_settings():
            return
        default_name = f"{self.workbook.active_sheet.name}.pdf"
        file_path, _ = QFileDialog.getSaveFileName(
            self,
            "Exporter la feuille en PDF",
            default_name,
            "Document PDF (*.pdf)",
        )
        if not file_path:
            return
        try:
            out_path = export_sheet_to_pdf(
                self.workbook.active_sheet, Path(file_path), self._print_settings
            )
        except Exception as exc:
            QMessageBox.critical(self, "Erreur d'export PDF", str(exc))
            return
        self.statusBar().showMessage(f"PDF exporté : {out_path.name}", 4000)

    def preview_print(self) -> None:
        """Affiche l'aperçu avant impression de la feuille active."""
        preview_sheet_print(self.workbook.active_sheet, self._print_settings, self)

    def print_current_sheet(self) -> None:
        """Imprime la feuille active."""
        if print_sheet_dialog(self.workbook.active_sheet, self._print_settings, self):
            self.statusBar().showMessage("Document envoyé à l'imprimante.", 4000)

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
        self._autosave_dirty = False
        self.autosave.clear_recovery()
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
        self.view.sync_hidden_rows(sheet)
        self.view.sync_merged_cells(sheet)
        self.chart_panel.set_worksheet(sheet)
        r, c = sheet.active_cell
        self._on_active_cell_changed(r, c)
        if self.macro_recorder.active and not self._running_macro:
            self.macro_recorder.record_step("select_sheet", {"name": sheet.name})

    def _add_sheet(self) -> None:
        self.history.record(self.workbook, "Ajouter une feuille")
        self.workbook.add_sheet()
        self._autosave_dirty = True
        self._sync_after_workbook_change()
        new_name = self.workbook.active_sheet.name
        self._log_command("Feuilles", "Ajouter une feuille", new_name, new_name)
        if self.macro_recorder.active and not self._running_macro:
            self.macro_recorder.record_step("add_sheet", {"name": new_name})
        self.statusBar().showMessage(f"Feuille '{new_name}' ajoutée.", 3000)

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
        self.history.record(self.workbook, "Renommer la feuille")
        try:
            self.workbook.rename_sheet(index, new_name)
        except ValueError as exc:
            self.history.undo(self.workbook)
            QMessageBox.warning(self, "Nom invalide", str(exc))
            return
        self._autosave_dirty = True
        self._sync_after_workbook_change()
        final_name = self.workbook.sheets[index].name
        self._log_command(
            "Feuilles",
            "Renommer la feuille",
            final_name,
            final_name,
            current_name,
        )
        if self.macro_recorder.active and not self._running_macro:
            self.macro_recorder.record_step("rename_sheet", {"name": final_name})

    def _duplicate_sheet(self, index: int) -> None:
        if not 0 <= index < len(self.workbook.sheets):
            return
        src_name = self.workbook.sheets[index].name
        self.history.record(self.workbook, "Dupliquer la feuille")
        copied = self.workbook.duplicate_sheet(index)
        self._autosave_dirty = True
        self._sync_after_workbook_change()
        self._log_command("Feuilles", "Dupliquer la feuille", copied.name, copied.name, src_name)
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
        self.history.record(self.workbook, "Supprimer la feuille")
        self.workbook.remove_sheet(index)
        self._autosave_dirty = True
        self._sync_after_workbook_change()
        self._log_command("Feuilles", "Supprimer la feuille", sheet_name, "", sheet_name)
        self.statusBar().showMessage(f"Feuille '{sheet_name}' supprimée.", 3000)

    def _move_sheet(self, from_index: int, to_index: int) -> None:
        self.history.record(self.workbook, "Déplacer la feuille")
        self.workbook.move_sheet(from_index, to_index)
        self._autosave_dirty = True
        self._update_undo_redo_actions()
        self._update_window_title()
        self._log_command(
            "Feuilles",
            "Déplacer la feuille",
            self.workbook.active_sheet.name,
            f"position {from_index + 1} -> {to_index + 1}",
        )

    def _insert_row_at_cursor(self) -> None:
        idx = self.view.currentIndex()
        row = idx.row() if idx.isValid() else 0
        self.model.insert_row(row)
        self.view.apply_sheet_dimensions(self.workbook.active_sheet)
        self.view.sync_merged_cells(self.workbook.active_sheet)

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
        self.view.sync_merged_cells(self.workbook.active_sheet)

    def _insert_col_at_cursor(self) -> None:
        idx = self.view.currentIndex()
        col = idx.column() if idx.isValid() else 0
        self.model.insert_col(col)
        self.view.apply_sheet_dimensions(self.workbook.active_sheet)
        self.view.sync_merged_cells(self.workbook.active_sheet)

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
        self.view.sync_merged_cells(self.workbook.active_sheet)

    # ------------------------------------------------------------------
    # Historique, presse-papiers, fusions et sauvegarde automatique (Étape 6)
    # ------------------------------------------------------------------

    def undo(self) -> None:
        """Annule la dernière opération du classeur."""
        desc = self.history.undo(self.workbook)
        if desc is None:
            return
        self._autosave_dirty = True
        self._sync_after_workbook_change()
        self._log_command("Historique", "Annuler", "", desc)
        self.statusBar().showMessage(f"Annulé : {desc}", 3000)

    def redo(self) -> None:
        """Rétablit la dernière opération annulée."""
        desc = self.history.redo(self.workbook)
        if desc is None:
            return
        self._autosave_dirty = True
        self._sync_after_workbook_change()
        self._log_command("Historique", "Rétablir", "", desc)
        self.statusBar().showMessage(f"Rétabli : {desc}", 3000)

    def _copy_selection(self) -> None:
        r1, c1, r2, c2 = self.view.selected_bounding_box()
        buf = copy_range(self.workbook, r1, c1, r2, c2)
        self._clipboard_buffer = buf
        QApplication.clipboard().setText(buf.tsv_text)
        rng_txt = cell_ref(r1, c1) if (r1 == r2 and c1 == c2) else f"{cell_ref(r1, c1)}:{cell_ref(r2, c2)}"
        self._log_command("Édition", "Copier", rng_txt)
        self.statusBar().showMessage(
            f"Copié : {cell_ref(r1, c1)}:{cell_ref(r2, c2)}", 2500
        )

    def _cut_selection(self) -> None:
        r1, c1, r2, c2 = self.view.selected_bounding_box()
        buf = cut_range(self.workbook, r1, c1, r2, c2)
        self._clipboard_buffer = buf
        QApplication.clipboard().setText(buf.tsv_text)
        rng_txt = cell_ref(r1, c1) if (r1 == r2 and c1 == c2) else f"{cell_ref(r1, c1)}:{cell_ref(r2, c2)}"
        self._log_command("Édition", "Couper", rng_txt)
        self.statusBar().showMessage(
            f"Coupé : {cell_ref(r1, c1)}:{cell_ref(r2, c2)}", 2500
        )

    def _paste_at_selection(self) -> None:
        r1, c1, r2, c2 = self.view.selected_bounding_box()
        sys_text = QApplication.clipboard().text()
        use_internal = (
            self._clipboard_buffer is not None
            and sys_text == self._clipboard_buffer.tsv_text
        )

        if use_internal and self._clipboard_buffer is not None:
            self.history.record(self.workbook, "Coller")
            touched = paste_clipboard(self.workbook, self._clipboard_buffer, r1, c1, r2, c2)
        elif sys_text:
            self.history.record(self.workbook, "Coller texte")
            touched = paste_tsv_text(self.workbook, sys_text, r1, c1)
        else:
            return

        if touched:
            self._autosave_dirty = True
            self.model.refresh_all()
            self.chart_panel.refresh()
            self._update_undo_redo_actions()
            self._update_window_title()
            r, c = self.workbook.active_sheet.active_cell
            self._on_active_cell_changed(r, c)
            self._log_command(
                "Édition",
                "Coller",
                cell_ref(r1, c1),
                f"{len(touched)} cellule(s)",
            )
            self.statusBar().showMessage(
                f"Collé à partir de {cell_ref(r1, c1)}.", 2500
            )

    def _move_range_by_drag(
        self,
        src_r1: int,
        src_c1: int,
        src_r2: int,
        src_c2: int,
        dst_r1: int,
        dst_c1: int,
    ) -> None:
        self.history.record(self.workbook, "Déplacer la plage")
        move_range(self.workbook, src_r1, src_c1, src_r2, src_c2, dst_r1, dst_c1)
        self._autosave_dirty = True
        self.model.refresh_all()
        self.chart_panel.refresh()
        self._update_undo_redo_actions()
        self._update_window_title()
        self.view.setCurrentIndex(self.model.index(dst_r1, dst_c1))
        src_lbl = f"{cell_ref(src_r1, src_c1)}:{cell_ref(src_r2, src_c2)}"
        self._log_command("Édition", "Déplacer la plage", cell_ref(dst_r1, dst_c1), f"depuis {src_lbl}")
        self.statusBar().showMessage(
            f"Plage déplacée vers {cell_ref(dst_r1, dst_c1)}.", 3000
        )

    def _autofill_range_by_drag(
        self,
        src_r1: int,
        src_c1: int,
        src_r2: int,
        src_c2: int,
        dst_r1: int,
        dst_c1: int,
        dst_r2: int,
        dst_c2: int,
        copy_only: bool = False,
    ) -> None:
        self.history.record(
            self.workbook,
            "Recopier la série" if copy_only else "Incrémenter / recopier",
        )
        touched = autofill_range(
            self.workbook,
            src_r1,
            src_c1,
            src_r2,
            src_c2,
            dst_r1,
            dst_c1,
            dst_r2,
            dst_c2,
            copy_only=copy_only,
        )
        if not touched:
            self.history.undo(self.workbook)
            return

        self._autosave_dirty = True
        self.model.refresh_all()
        sel_model = self.view.selectionModel()
        if sel_model is not None:
            tl = self.model.index(dst_r1, dst_c1)
            br = self.model.index(dst_r2, dst_c2)
            sel_model.setCurrentIndex(
                tl,
                QItemSelectionModel.SelectionFlag.ClearAndSelect,
            )
            sel_model.select(
                QItemSelection(tl, br),
                QItemSelectionModel.SelectionFlag.ClearAndSelect,
            )
        self.chart_panel.refresh()
        self._update_undo_redo_actions()
        self._update_window_title()
        r, c = self.workbook.active_sheet.active_cell
        self._on_active_cell_changed(r, c)
        target_lbl = f"{cell_ref(dst_r1, dst_c1)}:{cell_ref(dst_r2, dst_c2)}"
        src_lbl = f"{cell_ref(src_r1, src_c1)}:{cell_ref(src_r2, src_c2)}"
        self._log_command(
            "Édition",
            "Recopier la série" if copy_only else "Incrémenter (+1 / série)",
            target_lbl,
            f"depuis {src_lbl}",
        )
        if self.macro_recorder.active and not self._running_macro:
            self.macro_recorder.record_autofill(
                src_r1,
                src_c1,
                src_r2,
                src_c2,
                dst_r1,
                dst_c1,
                dst_r2,
                dst_c2,
                copy_only=copy_only,
            )
        self.statusBar().showMessage(
            f"Série étendue : {target_lbl}.",
            3500,
        )

    def _fill_down_selection(self) -> None:
        r1, c1, r2, c2 = self.view.selected_bounding_box()
        if r2 <= r1:
            self.statusBar().showMessage(
                "Tirez la poignée bleue en bas à droite de la cellule (ou sélectionnez plusieurs lignes + Ctrl+D).",
                4500,
            )
            return
        self._autofill_range_by_drag(r1, c1, r1, c2, r1, c1, r2, c2, False)

    def _merge_selected_cells(self) -> None:
        r1, c1, r2, c2 = self.view.selected_bounding_box()
        if r1 == r2 and c1 == c2:
            self.statusBar().showMessage(
                "Sélectionnez au moins deux cellules pour fusionner.", 3000
            )
            return
        self.history.record(self.workbook, "Fusionner les cellules")
        if self.workbook.active_sheet.merge_cells(r1, c1, r2, c2):
            self.workbook.modified = True
            self._autosave_dirty = True
            self.model.refresh_all()
            self.view.sync_merged_cells(self.workbook.active_sheet)
            self._update_undo_redo_actions()
            self._update_window_title()
            rng_lbl = f"{cell_ref(r1, c1)}:{cell_ref(r2, c2)}"
            self._log_command("Format", "Fusionner les cellules", rng_lbl)
            if self.macro_recorder.active and not self._running_macro:
                self.macro_recorder.record_range_action("merge_cells", [(r1, c1), (r2, c2)])
            self.statusBar().showMessage(
                f"Cellules fusionnées : {rng_lbl}.", 3000
            )

    def _unmerge_selected_cells(self) -> None:
        r1, c1, r2, c2 = self.view.selected_bounding_box()
        sheet = self.workbook.active_sheet
        self.history.record(self.workbook, "Scinder les cellules")
        removed = sheet.unmerge_cells(r1, c1, r2, c2)
        if removed == 0:
            self.history.undo(self.workbook)
            return
        self.workbook.modified = True
        self._autosave_dirty = True
        self.view.sync_merged_cells(sheet)
        self._update_undo_redo_actions()
        self._update_window_title()
        self._log_command("Format", "Scinder les cellules", f"{cell_ref(r1, c1)}:{cell_ref(r2, c2)}")
        if self.macro_recorder.active and not self._running_macro:
            self.macro_recorder.record_range_action("unmerge_cells", [(r1, c1), (r2, c2)])
        self.statusBar().showMessage(f"{removed} fusion(s) scindée(s).", 3000)

    def _run_autosave(self) -> None:
        if not self.workbook.modified or not self._autosave_dirty:
            return
        try:
            self.autosave.save_recovery(self.workbook)
            self._autosave_dirty = False
            self.statusBar().showMessage("Sauvegarde automatique effectuée.", 2000)
        except Exception:
            pass

    def _check_crash_recovery(self) -> None:
        entries: list[RecoveryEntry] = self.autosave.list_orphaned_recoveries()
        if not entries:
            return
        latest = max(entries, key=lambda e: e.saved_at)
        origin = latest.original_path or "Classeur sans titre"
        reply = QMessageBox.question(
            self,
            "Récupération de session",
            f"Une sauvegarde automatique non fermée a été trouvée :\n\n"
            f"• Document : {origin}\n"
            f"• Enregistrée le : {latest.saved_at[:19].replace('T', ' ')} UTC\n\n"
            "Voulez-vous restaurer ce classeur ?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.Yes,
        )
        if reply == QMessageBox.StandardButton.Yes:
            try:
                self.workbook = self.autosave.restore_recovery(latest)
                self.history.clear()
                self._autosave_dirty = True
                self._sync_after_workbook_change()
                self.statusBar().showMessage("Classeur restauré depuis la sauvegarde automatique.", 5000)
            except NativeFormatError as exc:
                QMessageBox.warning(self, "Récupération impossible", str(exc))
        for entry in entries:
            self.autosave.discard_recovery(entry)

    # ------------------------------------------------------------------
    # Fonctions avancées (Étape 5) : tri, filtres, recherche, doublons, graphiques, MFC
    # ------------------------------------------------------------------

    def _available_used_columns(self) -> list[tuple[int, str]]:
        sheet = self.workbook.active_sheet
        _, max_c = sheet.used_bounds()
        limit = max(max_c + 1, 1)
        cols: list[tuple[int, str]] = []
        for c in range(limit):
            hdr = sheet.get_display_text(0, c)
            letter = col_index_to_letter(c)
            label = f"Colonne {letter} ({hdr})" if hdr else f"Colonne {letter}"
            cols.append((c, label))
        return cols

    def _open_sort_dialog(self) -> None:
        sheet = self.workbook.active_sheet
        r1, c1, r2, c2 = self.view.selected_bounding_box()
        default_col = c1
        dlg = SortDialog(self._available_used_columns(), default_col, self)
        if dlg.exec() != dlg.DialogCode.Accepted:
            return
        key_col, ascending, mode, has_header = dlg.params()

        multi_row_sel = r2 > r1
        start_row = (r1 + 1 if has_header else r1) if multi_row_sel else (1 if has_header else 0)
        end_row = r2 if multi_row_sel else None

        self.history.record(self.workbook, "Trier les données")
        moved = sort_worksheet_rows(
            sheet,
            key_col,
            ascending=ascending,
            start_row=start_row,
            end_row=end_row,
            mode=mode,
        )
        self.workbook.recalculate_all()
        self.workbook.modified = True
        self._autosave_dirty = True
        self.model.refresh_all()
        self.view.sync_hidden_rows(sheet)
        self.chart_panel.refresh()
        self._update_undo_redo_actions()
        self._update_window_title()
        self._log_command(
            "Données",
            "Trier",
            f"Colonne {col_index_to_letter(key_col)}",
            "Croissant" if ascending else "Décroissant",
        )
        if self.macro_recorder.active and not self._running_macro:
            self.macro_recorder.record_step(
                "sort",
                {
                    "key_col": key_col,
                    "ascending": ascending,
                    "start_row": start_row,
                    "mode": mode,
                },
            )
        self.statusBar().showMessage(f"Tri terminé ({moved} ligne(s) déplacée(s)).", 4000)

    def _quick_sort(self, *, ascending: bool) -> None:
        sheet = self.workbook.active_sheet
        idx = self.view.currentIndex()
        key_col = idx.column() if idx.isValid() else 0
        self.history.record(self.workbook, "Tri rapide")
        moved = sort_worksheet_rows(
            sheet,
            key_col,
            ascending=ascending,
            start_row=1,
            mode="auto",
        )
        self.workbook.recalculate_all()
        self.workbook.modified = True
        self._autosave_dirty = True
        self.model.refresh_all()
        self.view.sync_hidden_rows(sheet)
        self.chart_panel.refresh()
        self._update_undo_redo_actions()
        self._update_window_title()
        sens = "croissant" if ascending else "décroissant"
        self._log_command(
            "Données",
            f"Tri rapide {sens}",
            f"Colonne {col_index_to_letter(key_col)}",
            f"{moved} ligne(s)",
        )
        if self.macro_recorder.active and not self._running_macro:
            self.macro_recorder.record_step(
                "sort",
                {
                    "key_col": key_col,
                    "ascending": ascending,
                    "start_row": 1,
                    "mode": "auto",
                },
            )
        self.statusBar().showMessage(
            f"Tri {sens} sur {col_index_to_letter(key_col)} ({moved} ligne(s) déplacée(s)).",
            4000,
        )

    def _open_filter_dialog(self) -> None:
        sheet = self.workbook.active_sheet
        idx = self.view.currentIndex()
        col = idx.column() if idx.isValid() else 0
        values = distinct_column_values(sheet, col, start_row=1)
        if not values:
            QMessageBox.information(
                self,
                "Filtrer",
                f"La colonne {col_index_to_letter(col)} ne contient aucune donnée à filtrer.",
            )
            return
        dlg = FilterDialog(
            col_index_to_letter(col),
            values,
            sheet.column_filters.get(col),
            self,
        )
        if dlg.exec() != dlg.DialogCode.Accepted:
            return
        allowed, contains = dlg.filter_result()
        hidden = apply_column_filter(
            sheet,
            col,
            allowed_values=allowed,
            contains_text=contains,
            header_row=0,
        )
        self.workbook.modified = True
        self.view.sync_hidden_rows(sheet)
        self._update_window_title()
        self._log_command(
            "Données",
            "Filtrer la colonne",
            f"Colonne {col_index_to_letter(col)}",
            contains or f"{len(hidden)} ligne(s) masquée(s)",
        )
        self.statusBar().showMessage(
            f"Filtre appliqué sur {col_index_to_letter(col)} ({len(hidden)} ligne(s) masquée(s)).",
            4000,
        )

    def _clear_all_filters(self) -> None:
        sheet = self.workbook.active_sheet
        if not sheet.column_filters and not sheet.hidden_rows:
            return
        clear_all_filters(sheet)
        self.workbook.modified = True
        self.view.sync_hidden_rows(sheet)
        self._update_window_title()
        self._log_command("Données", "Effacer tous les filtres", sheet.name)
        if self.macro_recorder.active and not self._running_macro:
            self.macro_recorder.record_step("clear_filters", {})
        self.statusBar().showMessage("Tous les filtres ont été effacés.", 3000)

    def _open_find_dialog(self) -> None:
        if self._find_dialog is None:
            self._find_dialog = FindDialog(self._handle_find_step, self)
        self._find_dialog.show()
        self._find_dialog.raise_()
        self._find_dialog.activateWindow()
        self._find_dialog.query_edit.setFocus()
        self._find_dialog.query_edit.selectAll()

    def _handle_find_step(
        self,
        query: str,
        direction: int,
        case_sensitive: bool,
        match_entire: bool,
        all_sheets: bool,
    ) -> str:
        if not query:
            return "Veuillez saisir un texte à rechercher."
        matches = find_cells(
            self.workbook,
            query,
            case_sensitive=case_sensitive,
            match_entire_cell=match_entire,
            search_all_sheets=all_sheets,
        )
        if not matches:
            self._find_matches = []
            self._find_cursor = -1
            return "Aucun résultat trouvé."

        if matches != self._find_matches:
            self._find_matches = matches
            self._find_cursor = 0 if direction >= 0 else len(matches) - 1
        else:
            self._find_cursor = (self._find_cursor + direction) % len(matches)

        s_idx, r, c = matches[self._find_cursor]
        if s_idx != self.workbook.active_sheet_index:
            self._select_sheet(s_idx)
            self.sheet_tabs.set_sheets(
                [s.name for s in self.workbook.sheets],
                self.workbook.active_sheet_index,
            )
        idx = self.model.index(r, c)
        self.view.setCurrentIndex(idx)
        self.view.scrollTo(idx)
        sheet_name = self.workbook.sheets[s_idx].name
        return (
            f"Résultat {self._find_cursor + 1}/{len(matches)} : "
            f"{sheet_name}!{cell_ref(r, c)}"
        )

    def _open_remove_duplicates_dialog(self) -> None:
        sheet = self.workbook.active_sheet
        cols = self._available_used_columns()
        dlg = RemoveDuplicatesDialog(cols, self)
        if dlg.exec() != dlg.DialogCode.Accepted:
            return
        key_cols, skip_header = dlg.selection()
        if not key_cols:
            QMessageBox.warning(
                self,
                "Aucune colonne",
                "Sélectionnez au moins une colonne pour détecter les doublons.",
            )
            return
        self.history.record(self.workbook, "Supprimer les doublons")
        removed = remove_duplicate_rows(
            sheet,
            key_cols,
            start_row=1 if skip_header else 0,
        )
        if removed > 0:
            self.workbook.recalculate_all()
            self.workbook.modified = True
            self._autosave_dirty = True
            self.model.refresh_all()
            self.view.sync_hidden_rows(sheet)
            self.view.sync_merged_cells(sheet)
            self.chart_panel.refresh()
            self._update_undo_redo_actions()
            self._update_window_title()
            cols_txt = ", ".join(col_index_to_letter(c) for c in key_cols)
            self._log_command("Données", "Supprimer les doublons", cols_txt, f"{removed} ligne(s)")
            if self.macro_recorder.active and not self._running_macro:
                self.macro_recorder.record_step(
                    "remove_duplicates",
                    {"key_cols": key_cols, "start_row": 1 if skip_header else 0},
                )
        else:
            self.history.undo(self.workbook)
        QMessageBox.information(
            self,
            "Suppression des doublons",
            f"{removed} ligne(s) en double supprimée(s)."
            if removed > 0
            else "Aucun doublon détecté.",
        )

    def _add_chart_dialog(self) -> None:
        sheet = self.workbook.active_sheet
        r1, c1, r2, c2 = self.view.selected_bounding_box()
        if r1 == r2 and c1 == c2:
            used_r, used_c = sheet.used_bounds()
            if used_r >= 0 and used_c >= 0:
                r1, c1, r2, c2 = 0, 0, used_r, used_c
        default_spec = build_chart_spec_from_selection(sheet, r1, c1, r2, c2)
        dlg = ChartDialog(default_spec, self)
        if dlg.exec() != dlg.DialogCode.Accepted:
            return
        self.history.record(self.workbook, "Ajouter un graphique")
        spec = dlg.chart_spec()
        sheet.charts.append(spec)
        self.workbook.modified = True
        self._autosave_dirty = True
        self.chart_panel.set_worksheet(sheet)
        self.chart_panel.chart_selector.setCurrentIndex(len(sheet.charts) - 1)
        self.action_toggle_charts.setChecked(True)
        self._update_undo_redo_actions()
        self._update_window_title()
        self._log_command("Graphiques", "Ajouter un graphique", spec.title, spec.chart_type)
        self.statusBar().showMessage(f"Graphique '{spec.title}' ajouté.", 4000)

    def _edit_chart_dialog(self, index: int) -> None:
        sheet = self.workbook.active_sheet
        if not 0 <= index < len(sheet.charts):
            return
        dlg = ChartDialog(sheet.charts[index], self)
        if dlg.exec() != dlg.DialogCode.Accepted:
            return
        self.history.record(self.workbook, "Modifier le graphique")
        spec = dlg.chart_spec()
        sheet.charts[index] = spec
        self.workbook.modified = True
        self._autosave_dirty = True
        self.chart_panel.set_worksheet(sheet)
        self.chart_panel.chart_selector.setCurrentIndex(index)
        self._update_undo_redo_actions()
        self._update_window_title()
        self._log_command("Graphiques", "Modifier le graphique", spec.title, spec.chart_type)

    def _delete_chart(self, index: int) -> None:
        sheet = self.workbook.active_sheet
        if not 0 <= index < len(sheet.charts):
            return
        title = sheet.charts[index].title
        reply = QMessageBox.question(
            self,
            "Supprimer le graphique",
            f"Supprimer le graphique « {title} » ?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return
        self.history.record(self.workbook, "Supprimer le graphique")
        sheet.charts.pop(index)
        self.workbook.modified = True
        self._autosave_dirty = True
        self.chart_panel.set_worksheet(sheet)
        self._update_undo_redo_actions()
        self._update_window_title()
        self._log_command("Graphiques", "Supprimer le graphique", title)

    def _open_conditional_format_dialog(self) -> None:
        sheet = self.workbook.active_sheet
        bbox = self.view.selected_bounding_box()
        dlg = ConditionalFormatDialog(sheet.conditional_formats, bbox, self)
        if dlg.exec() != dlg.DialogCode.Accepted:
            return
        self.history.record(self.workbook, "Mise en forme conditionnelle")
        sheet.conditional_formats = dlg.rules()
        self.workbook.modified = True
        self._autosave_dirty = True
        self.model.refresh_all()
        self._update_undo_redo_actions()
        self._update_window_title()
        self._log_command(
            "Format",
            "Mise en forme conditionnelle",
            f"{cell_ref(bbox[0], bbox[1])}:{cell_ref(bbox[2], bbox[3])}",
            f"{len(sheet.conditional_formats)} règle(s)",
        )
        self.statusBar().showMessage("Règles de mise en forme conditionnelle mises à jour.", 4000)

    def _open_function_browser(self, initial_query: str = "") -> None:
        registry = self.workbook.calculation_engine.formula_engine.registry
        idx = self.view.currentIndex()
        if idx.isValid():
            r, c = idx.row(), idx.column()
        else:
            r, c = self.workbook.active_sheet.active_cell
            idx = self.model.index(r, c)
        target_ref = cell_ref(r, c)

        dlg = FunctionBrowserDialog(
            registry=registry,
            initial_query=initial_query,
            target_cell_ref=target_ref,
            target_coord=(r, c),
            parent=self,
        )
        if dlg.exec() != dlg.DialogCode.Accepted:
            return
        chosen = dlg.chosen_action()
        if chosen is None:
            return
        mode, payload = chosen
        if mode == "template":
            self.formula_bar.insert_function_call(payload)
        elif mode == "example":
            self.formula_bar.insert_example(payload)
        elif mode == "copy_example":
            self.view.setCurrentIndex(idx)
            self.model.setData(idx, payload, Qt.ItemDataRole.EditRole)
            self._on_active_cell_changed(r, c)
            self._highlight_formula_references(payload)
            self.chart_panel.refresh()
            self.view.scrollTo(idx)
            self.view.setFocus()
            spans = extract_formula_references(payload)
            refs_txt = ", ".join(s.label for s in spans) if spans else "aucune"
            self.statusBar().showMessage(
                f"Exemple copié dans {target_ref} — cellules impactées surlignées : {refs_txt}",
                6000,
            )

    # ------------------------------------------------------------------
    # Historique persistant des commandes tapées (Ctrl+H)
    # ------------------------------------------------------------------

    def _run_startup_prompts(self, *, check_recovery: bool) -> None:
        if check_recovery:
            self._check_crash_recovery()
        self._maybe_prompt_command_history()

    def _maybe_prompt_command_history(self) -> None:
        if self._keep_command_history_pref is not None:
            return
        msg = QMessageBox(self)
        msg.setIcon(QMessageBox.Icon.Question)
        msg.setWindowTitle("Historique des commandes")
        msg.setText(
            "Souhaitez-vous conserver l'historique de toutes les commandes et "
            "formules tapées dans Mini-Excel ?\n\n"
            "Vous pourrez les consulter, rechercher, exporter et réappliquer "
            "à tout moment via Édition → Historique des commandes (Ctrl+H)."
        )
        btn_yes = msg.addButton("Oui, conserver", QMessageBox.ButtonRole.YesRole)
        msg.addButton("Non, merci", QMessageBox.ButtonRole.NoRole)
        msg.setDefaultButton(btn_yes)
        msg.exec()
        self._set_keep_command_history(msg.clickedButton() is btn_yes)

    def _set_keep_command_history(self, enabled: bool) -> None:
        self._keep_command_history_pref = enabled
        self.command_store.set_keep_history_preference(enabled)
        if self.action_keep_command_history.isChecked() != enabled:
            self.action_keep_command_history.blockSignals(True)
            self.action_keep_command_history.setChecked(enabled)
            self.action_keep_command_history.blockSignals(False)
        if enabled and self._pending_commands:
            for item in self._pending_commands:
                self.command_store.append(**item)
        self._pending_commands.clear()
        self.statusBar().showMessage(
            "Conservation de l'historique des commandes activée."
            if enabled
            else "Conservation de l'historique des commandes désactivée.",
            4000,
        )

    def _log_command(
        self,
        category: str,
        action: str,
        target: str = "",
        command_text: str = "",
        previous_text: str = "",
    ) -> None:
        if self._keep_command_history_pref is False:
            return
        wb_name = self.workbook.file_path.name if self.workbook.file_path else "Sans titre"
        sheet_name = self.workbook.active_sheet.name
        if self._keep_command_history_pref is True:
            self.command_store.append(
                workbook_name=wb_name,
                sheet_name=sheet_name,
                category=category,
                action=action,
                target=target,
                command_text=command_text,
                previous_text=previous_text,
            )
            return
        # Préférence pas encore décidée : tampon temporaire en mémoire pour la session
        self._pending_commands.append(
            {
                "workbook_name": wb_name,
                "sheet_name": sheet_name,
                "category": category,
                "action": action,
                "target": target,
                "command_text": command_text,
                "previous_text": previous_text,
                "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
        )

    def _open_command_history_dialog(self) -> None:
        wb_name = self.workbook.file_path.name if self.workbook.file_path else "Sans titre"
        idx = self.view.currentIndex()
        if idx.isValid():
            r, c = idx.row(), idx.column()
        else:
            r, c = self.workbook.active_sheet.active_cell
            idx = self.model.index(r, c)
        target_ref = cell_ref(r, c)

        dlg = CommandHistoryDialog(
            store=self.command_store,
            current_workbook_name=wb_name,
            target_cell_ref=target_ref,
            parent=self,
        )
        dlg.keepPreferenceChanged.connect(self._set_keep_command_history)
        if dlg.exec() != dlg.DialogCode.Accepted:
            return
        chosen = dlg.chosen_action()
        if chosen is None:
            return
        mode, payload = chosen
        if mode == "apply":
            self.view.setCurrentIndex(idx)
            self.model.setData(idx, payload, Qt.ItemDataRole.EditRole)
            self._on_active_cell_changed(r, c)
            self._highlight_formula_references(payload)
            self.chart_panel.refresh()
            self.view.scrollTo(idx)
            self.view.setFocus()
            self.statusBar().showMessage(
                f"Commande réappliquée dans {target_ref} : {payload}", 5000
            )
        elif mode == "formula_bar":
            self.formula_bar.insert_example(payload)

    # ------------------------------------------------------------------
    # Gestion et enregistrement des macros (Alt+F8)
    # ------------------------------------------------------------------

    def _on_model_macro_action(self, kind: str, payload: dict[str, Any]) -> None:
        if not self.macro_recorder.active or self._running_macro:
            return
        if kind == "set_cell":
            self.macro_recorder.record_set_cell(
                int(payload["row"]),
                int(payload["col"]),
                str(payload["value"]),
            )
        elif kind == "clear_range":
            self.macro_recorder.record_range_action("clear_range", payload["coords"])
        elif kind == "apply_style":
            self.macro_recorder.record_range_action(
                "apply_style",
                payload["coords"],
                payload.get("updates"),
            )
        elif kind == "apply_number_format":
            self.macro_recorder.record_range_action(
                "apply_number_format",
                payload["coords"],
                {"number_format": payload.get("number_format")},
            )
        elif kind == "apply_border":
            self.macro_recorder.record_range_action(
                "apply_border",
                payload["coords"],
                {
                    "preset": payload.get("preset", "all"),
                    "color": payload.get("color", "#1e293b"),
                    "line_style": payload.get("line_style", "thin"),
                },
            )
        elif kind == "clear_formatting":
            self.macro_recorder.record_range_action("clear_formatting", payload["coords"])
        elif kind in ("insert_row", "delete_row", "insert_col", "delete_col"):
            idx = int(payload["index"])
            if self.macro_recorder.relative_mode:
                ar, ac = self.macro_recorder._anchor
                if "row" in kind:
                    self.macro_recorder.record_step(
                        kind, {"relative": True, "row_offset": idx - ar}
                    )
                else:
                    self.macro_recorder.record_step(
                        kind, {"relative": True, "col_offset": idx - ac}
                    )
            else:
                self.macro_recorder.record_step(kind, {"index": idx})
        self._update_macro_record_ui()

    def _rebuild_macros_menu(self) -> None:
        if not hasattr(self, "macros_menu"):
            return
        for act in self._macro_quick_actions:
            self.macros_menu.removeAction(act)
        self._macro_quick_actions.clear()

        all_macros = list(self.workbook.macros) + self.macro_library.load_macros()
        if not all_macros:
            empty_act = QAction("(Aucune macro disponible)", self)
            empty_act.setEnabled(False)
            empty_act.setIcon(self._menu_icon("dialog-cancel", "∅", "#94a3b8"))
            self.macros_menu.addAction(empty_act)
            self._macro_quick_actions.append(empty_act)
            return

        for macro in all_macros:
            scope_tag = "Classeur" if macro.scope == "workbook" else "Perso"
            act = QAction(f"▶ {macro.name}  [{scope_tag}]", self)
            if macro.shortcut:
                act.setShortcut(QKeySequence(macro.shortcut))
            if macro.description:
                act.setToolTip(macro.description)
            act.triggered.connect(lambda _checked=False, m=macro.clone(): self._run_macro(m))
            self.macros_menu.addAction(act)
            self._macro_quick_actions.append(act)

    def _update_macro_record_ui(self) -> None:
        if self.macro_recorder.active:
            self.action_macro_record.setText(
                f"Arrêter l'enregistrement ({self.macro_recorder.macro_name})"
            )
            self._status_macro_label.setText(
                f"● REC : {self.macro_recorder.macro_name} ({len(self.macro_recorder.steps)} étape(s))"
            )
            self._status_macro_label.setVisible(True)
        else:
            self.action_macro_record.setText("Enregistrer une macro...")
            self._status_macro_label.setVisible(False)
            self._status_macro_label.setText("")

    def _set_macro_relative_mode(self, enabled: bool) -> None:
        if self.macro_recorder.active:
            self.macro_recorder.relative_mode = enabled
            idx = self.view.currentIndex()
            if idx.isValid():
                self.macro_recorder._anchor = (idx.row(), idx.column())
        self.statusBar().showMessage(
            "Enregistrement de macro en références relatives activé."
            if enabled
            else "Enregistrement de macro en références absolues activé.",
            3000,
        )

    def _toggle_macro_recording(self) -> None:
        if self.macro_recorder.active:
            macro = self.macro_recorder.stop()
            self._update_macro_record_ui()
            if not macro.steps:
                QMessageBox.information(
                    self,
                    "Enregistrement terminé",
                    "Aucune action n'a été enregistrée ; la macro vide n'a pas été sauvegardée.",
                )
                return
            if macro.scope == "workbook":
                self.workbook.upsert_macro(macro)
                self._autosave_dirty = True
                self._update_window_title()
            else:
                self.macro_library.upsert_macro(macro)
            self._rebuild_macros_menu()
            self._log_command(
                "Macros",
                "Enregistrer une macro",
                macro.name,
                f"{len(macro.steps)} étape(s)",
            )
            self.statusBar().showMessage(
                f"Macro « {macro.name} » enregistrée ({len(macro.steps)} étape(s)).",
                5000,
            )
            return

        existing_count = len(self.workbook.macros) + len(self.macro_library.load_macros())
        dlg = RecordMacroDialog(suggested_name=f"Macro_{existing_count + 1}", parent=self)
        dlg.relative_chk.setChecked(self.action_macro_relative.isChecked())
        if dlg.exec() != dlg.DialogCode.Accepted:
            return
        name, desc, shortcut, scope, rel_mode = dlg.record_params()
        self.action_macro_relative.blockSignals(True)
        self.action_macro_relative.setChecked(rel_mode)
        self.action_macro_relative.blockSignals(False)

        idx = self.view.currentIndex()
        anchor = (
            (idx.row(), idx.column())
            if idx.isValid()
            else self.workbook.active_sheet.active_cell
        )
        self.macro_recorder.start(
            name=name,
            description=desc,
            shortcut=shortcut,
            scope=scope,
            relative_mode=rel_mode,
            anchor=anchor,
        )
        self._update_macro_record_ui()
        self.statusBar().showMessage(
            f"Enregistrement de la macro « {name} » démarré...", 4000
        )

    def _open_macro_manager(self) -> None:
        dlg = MacroManagerDialog(
            workbook=self.workbook,
            personal_library=self.macro_library,
            command_store=self.command_store,
            parent=self,
        )
        accepted = dlg.exec() == dlg.DialogCode.Accepted
        if dlg.macros_changed:
            self._autosave_dirty = True
            self._update_window_title()
            self._rebuild_macros_menu()
        if not accepted:
            return
        chosen = dlg.chosen_action()
        if chosen is None:
            return
        action_kind, payload = chosen
        if action_kind == "run":
            macro, repeat_count = payload
            self._run_macro(macro, repeat_count=repeat_count)
        elif action_kind == "start_record":
            if not self.macro_recorder.active:
                self._toggle_macro_recording()

    def _run_macro(self, macro: MacroDefinition, *, repeat_count: int = 1) -> None:
        if self.macro_recorder.active:
            QMessageBox.information(
                self,
                "Enregistrement en cours",
                "Arrêtez d'abord l'enregistrement en cours avant d'exécuter une macro.",
            )
            return
        idx = self.view.currentIndex()
        active_cell = (
            (idx.row(), idx.column())
            if idx.isValid()
            else self.workbook.active_sheet.active_cell
        )
        sel_bbox = self.view.selected_bounding_box()

        self.history.record(self.workbook, f"Macro : {macro.name}")
        self._running_macro = True
        try:
            result = execute_macro(
                self.workbook,
                macro,
                active_cell=active_cell,
                selection_bbox=sel_bbox,
                repeat_count=repeat_count,
            )
        except MacroError as exc:
            self.history.undo(self.workbook)
            QMessageBox.warning(
                self,
                f"Erreur de macro — {macro.name}",
                str(exc),
            )
            return
        finally:
            self._running_macro = False

        self._autosave_dirty = True
        self._sync_after_workbook_change()
        sel_model = self.view.selectionModel()
        if sel_model is not None:
            sr1, sc1, sr2, sc2 = result.final_selection
            tl = self.model.index(sr1, sc1)
            br = self.model.index(sr2, sc2)
            sel_model.setCurrentIndex(
                self.model.index(*result.final_active_cell),
                QItemSelectionModel.SelectionFlag.ClearAndSelect,
            )
            sel_model.select(
                QItemSelection(tl, br),
                QItemSelectionModel.SelectionFlag.ClearAndSelect,
            )
        self._log_command(
            "Macros",
            "Exécuter la macro",
            macro.name,
            f"{result.steps_executed} étape(s) (×{result.iterations})",
        )
        msg = f"Macro « {result.macro_name} » exécutée ({result.steps_executed} étape(s))."
        if result.warnings:
            msg += f" Avertissement : {result.warnings[0]}"
        self.statusBar().showMessage(msg, 5000)

    def _install_application(self) -> None:
        """Ajoute l'application au bureau / menu des applications (Linux)."""
        install_desktop_application(self)

    def _open_project_website(self) -> None:
        """Ouvre la landing page de présentation dans le navigateur.

        La page est servie localement par un mini-serveur HTTP intégré
        (aucune connexion Internet requise). Repli : URL GitHub.
        """
        try:
            if getattr(self, "_landing_server", None) is None:
                self._landing_server = LandingServer()
            url = QUrl(self._landing_server.start())
            self.statusBar().showMessage(
                "Page de présentation servie localement : " + url.toString(), 6000
            )
        except (FileNotFoundError, OSError):
            url = QUrl(PROJECT_WEBSITE_URL)
        QDesktopServices.openUrl(url)

    def _open_system_settings(self) -> None:
        """Ouvre le panneau des paramètres système (version, dates, licences)."""
        dlg = SystemSettingsDialog(self)
        dlg.exec()

    def _open_documentation(self) -> None:
        """Ouvre la documentation complète de l'application (non modale)."""
        if getattr(self, "_documentation_dialog", None) is None:
            self._documentation_dialog = DocumentationDialog(self)
        else:
            self._documentation_dialog.show_section("Bienvenue")
        self._documentation_dialog.show()
        self._documentation_dialog.raise_()
        self._documentation_dialog.activateWindow()

    def _show_step_status(self) -> None:
        QMessageBox.information(
            self,
            "Mini-Excel v1.0 — Fonctionnalités complètes",
            "Toutes les fonctionnalités sont actives :\n"
            "• Socle PySide6, multi-feuilles, fusions de cellules et format natif .mxl\n"
            "• Moteur de formules indépendant sans eval() (14 fonctions, références $, cycles)\n"
            "• Mise en forme complète + mise en forme conditionnelle (MFC)\n"
            "• Import / Export .xlsx, .csv, export .pdf, aperçu et impression\n"
            "• Tri cohérent par ligne, filtres sur colonnes, recherche (Ctrl+F), doublons\n"
            "• Graphiques Matplotlib (colonnes, barres, courbes, secteurs) intégrés\n"
            "• Annuler/Rétablir (Ctrl+Z/Y), Copier/Couper/Coller, poignée d'incrémentation\n"
            "• Historique des commandes (Ctrl+H), gestionnaire et enregistreur de macros (Alt+F8)",
        )

    def _show_about(self) -> None:
        QMessageBox.about(
            self,
            "À propos de Mini-Excel",
            "<h3>Mini-Excel v1.0</h3>"
            "<p>Tableur de bureau autonome léger conçu en Python 3 et PySide6 pour Linux Debian 13.</p>"
            "<p>Formats pris en charge : <code>.mxl</code>, <code>.xlsx</code>, <code>.csv</code>, <code>.pdf</code>.</p>",
        )

    def closeEvent(self, event: QCloseEvent) -> None:  # noqa: N802
        if self._confirm_discard_if_modified():
            self._autosave_timer.stop()
            if getattr(self, "_landing_server", None) is not None:
                self._landing_server.stop()
            self.autosave.clear_recovery()
            event.accept()
        else:
            event.ignore()
