"""Boîtes de dialogue de mise en forme des cellules pour Mini-Excel."""

from __future__ import annotations

import csv
from typing import Any

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QColorDialog,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFileDialog,
    QFontComboBox,
    QFormLayout,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QSplitter,
    QTabWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from mini_excel.charts.chart_manager import CHART_TYPES, ChartSpec
from mini_excel.core.cell import CellScalar
from mini_excel.core.command_log import CommandHistoryEntry, CommandHistoryStore
from mini_excel.core.conditional_format import VALID_CF_OPERATORS, ConditionalRule
from mini_excel.core.formula_engine import (
    FunctionDoc,
    FunctionRegistry,
    create_default_registry,
)
from mini_excel.core.formula_parser import (
    FormulaSyntaxError,
    extract_formula_references,
    parse_cell_ref_token,
)
from mini_excel.core.style import BUILTIN_NUMBER_FORMATS, CellStyle, format_cell_value
from mini_excel.core.workbook import cell_ref
from mini_excel.fileio.csv_handler import CsvOptions
from mini_excel.fileio.pdf_export import PrintSettings


class FormatCellsDialog(QDialog):
    """Dialogue complet de mise en forme (Police, Couleurs, Alignement, Bordures, Format)."""

    def __init__(
        self,
        initial_style: CellStyle,
        initial_number_format: str | None,
        sample_value: CellScalar,
        parent: Any = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Format de cellule")
        self.resize(480, 400)
        self._sample_value = sample_value
        self._text_color: str | None = initial_style.text_color
        self._bg_color: str | None = initial_style.bg_color
        self._border_color: str = "#1e293b"

        main_layout = QVBoxLayout(self)
        tabs = QTabWidget(self)
        main_layout.addWidget(tabs, stretch=1)

        tabs.addTab(self._build_font_tab(initial_style), "Police & Couleurs")
        tabs.addTab(self._build_alignment_tab(initial_style), "Alignement")
        tabs.addTab(self._build_borders_tab(initial_style), "Bordures")
        tabs.addTab(self._build_number_tab(initial_number_format), "Format numérique")

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        main_layout.addWidget(buttons)

        self._update_number_preview()

    def _build_font_tab(self, style: CellStyle) -> QWidget:
        widget = QWidget()
        layout = QFormLayout(widget)

        self.font_combo = QFontComboBox()
        self.font_combo.setToolTip("Choisissez la police d'écriture utilisée pour le texte des cellules sélectionnées.")
        if style.font_family:
            self.font_combo.setCurrentFont(QFont(style.font_family))
        self.use_custom_font = QCheckBox("Personnaliser la police")
        self.use_custom_font.setToolTip("Cochez pour choisir une police différente de celle par défaut.")
        self.use_custom_font.setChecked(style.font_family is not None)
        self.font_combo.setEnabled(style.font_family is not None)
        self.use_custom_font.toggled.connect(self.font_combo.setEnabled)

        font_row = QHBoxLayout()
        font_row.addWidget(self.use_custom_font)
        font_row.addWidget(self.font_combo, stretch=1)
        layout.addRow("Police :", font_row)

        self.size_spin = QSpinBox()
        self.size_spin.setToolTip("Choisissez la taille des caractères, entre 6 et 72 points.")
        self.size_spin.setRange(6, 72)
        self.size_spin.setValue(style.font_size or 10)
        self.use_custom_size = QCheckBox("Personnaliser la taille")
        self.use_custom_size.setToolTip("Cochez pour utiliser une taille de police différente de celle par défaut.")
        self.use_custom_size.setChecked(style.font_size is not None)
        self.size_spin.setEnabled(style.font_size is not None)
        self.use_custom_size.toggled.connect(self.size_spin.setEnabled)

        size_row = QHBoxLayout()
        size_row.addWidget(self.use_custom_size)
        size_row.addWidget(self.size_spin)
        layout.addRow("Taille :", size_row)

        effects_row = QHBoxLayout()
        self.bold_check = QCheckBox("Gras")
        self.bold_check.setToolTip("Cochez pour afficher le texte des cellules en gras.")
        self.bold_check.setChecked(style.bold)
        self.italic_check = QCheckBox("Italique")
        self.italic_check.setToolTip("Cochez pour afficher le texte des cellules en italique.")
        self.italic_check.setChecked(style.italic)
        self.underline_check = QCheckBox("Souligné")
        self.underline_check.setToolTip("Cochez pour souligner le texte des cellules sélectionnées.")
        self.underline_check.setChecked(style.underline)
        effects_row.addWidget(self.bold_check)
        effects_row.addWidget(self.italic_check)
        effects_row.addWidget(self.underline_check)
        layout.addRow("Style :", effects_row)

        # Couleur du texte
        self.text_color_btn = QPushButton("Choisir...")
        self.text_color_btn.setToolTip("Ouvre une palette pour choisir la couleur du texte des cellules.")
        self.text_color_btn.clicked.connect(self._pick_text_color)
        self.text_color_clear = QPushButton("Défaut")
        self.text_color_clear.setToolTip("Remet la couleur de texte par défaut (noire).")
        self.text_color_clear.clicked.connect(self._clear_text_color)
        self.text_color_preview = QLabel()
        self.text_color_preview.setFixedSize(26, 20)
        self._refresh_color_swatch(self.text_color_preview, self._text_color)
        tc_row = QHBoxLayout()
        tc_row.addWidget(self.text_color_preview)
        tc_row.addWidget(self.text_color_btn)
        tc_row.addWidget(self.text_color_clear)
        layout.addRow("Couleur texte :", tc_row)

        # Couleur de fond
        self.bg_color_btn = QPushButton("Choisir...")
        self.bg_color_btn.setToolTip("Ouvre une palette pour choisir la couleur de fond des cellules.")
        self.bg_color_btn.clicked.connect(self._pick_bg_color)
        self.bg_color_clear = QPushButton("Aucune")
        self.bg_color_clear.setToolTip("Supprime la couleur de fond des cellules sélectionnées.")
        self.bg_color_clear.clicked.connect(self._clear_bg_color)
        self.bg_color_preview = QLabel()
        self.bg_color_preview.setFixedSize(26, 20)
        self._refresh_color_swatch(self.bg_color_preview, self._bg_color)
        bg_row = QHBoxLayout()
        bg_row.addWidget(self.bg_color_preview)
        bg_row.addWidget(self.bg_color_btn)
        bg_row.addWidget(self.bg_color_clear)
        layout.addRow("Couleur fond :", bg_row)

        return widget

    def _build_alignment_tab(self, style: CellStyle) -> QWidget:
        widget = QWidget()
        layout = QFormLayout(widget)

        self.h_align_combo = QComboBox()
        self.h_align_combo.setToolTip("Choisissez la position du texte horizontalement : gauche, centre ou droite.")
        self.h_align_combo.addItem("Automatique (selon type)", None)
        self.h_align_combo.addItem("Gauche", "left")
        self.h_align_combo.addItem("Centré", "center")
        self.h_align_combo.addItem("Droite", "right")
        idx_h = self.h_align_combo.findData(style.h_align)
        self.h_align_combo.setCurrentIndex(max(0, idx_h))
        layout.addRow("Alignement horizontal :", self.h_align_combo)

        self.v_align_combo = QComboBox()
        self.v_align_combo.setToolTip("Choisissez la position du texte verticalement : haut, milieu ou bas.")
        self.v_align_combo.addItem("Milieu (défaut)", None)
        self.v_align_combo.addItem("Haut", "top")
        self.v_align_combo.addItem("Milieu", "middle")
        self.v_align_combo.addItem("Bas", "bottom")
        idx_v = self.v_align_combo.findData(style.v_align)
        self.v_align_combo.setCurrentIndex(max(0, idx_v))
        layout.addRow("Alignement vertical :", self.v_align_combo)

        return widget

    def _build_borders_tab(self, style: CellStyle) -> QWidget:
        widget = QWidget()
        layout = QVBoxLayout(widget)

        sides_group = QGroupBox("Côtés actifs")
        sides_layout = QHBoxLayout(sides_group)
        self.border_top = QCheckBox("Haut")
        self.border_top.setToolTip("Cochez pour tracer une bordure sur le côté haut des cellules.")
        self.border_bottom = QCheckBox("Bas")
        self.border_bottom.setToolTip("Cochez pour tracer une bordure sur le côté bas des cellules.")
        self.border_left = QCheckBox("Gauche")
        self.border_left.setToolTip("Cochez pour tracer une bordure sur le côté gauche des cellules.")
        self.border_right = QCheckBox("Droite")
        self.border_right.setToolTip("Cochez pour tracer une bordure sur le côté droit des cellules.")

        self.border_top.setChecked("top" in style.borders)
        self.border_bottom.setChecked("bottom" in style.borders)
        self.border_left.setChecked("left" in style.borders)
        self.border_right.setChecked("right" in style.borders)

        for cb in (self.border_top, self.border_bottom, self.border_left, self.border_right):
            sides_layout.addWidget(cb)
        layout.addWidget(sides_group)

        opts = QFormLayout()
        self.border_style_combo = QComboBox()
        self.border_style_combo.setToolTip("Choisissez l'épaisseur ou le style du trait des bordures.")
        self.border_style_combo.addItem("Trait fin", "thin")
        self.border_style_combo.addItem("Trait moyen", "medium")
        self.border_style_combo.addItem("Pointillés", "dashed")

        first_spec = next(iter(style.borders.values()), None)
        if isinstance(first_spec, dict):
            idx_s = self.border_style_combo.findData(first_spec.get("style", "thin"))
            self.border_style_combo.setCurrentIndex(max(0, idx_s))
            self._border_color = str(first_spec.get("color", "#1e293b"))

        opts.addRow("Style de trait :", self.border_style_combo)

        self.border_color_btn = QPushButton("Couleur de bordure...")
        self.border_color_btn.setToolTip("Ouvre une palette pour choisir la couleur des bordures tracées.")
        self.border_color_btn.clicked.connect(self._pick_border_color)
        self.border_color_preview = QLabel()
        self.border_color_preview.setFixedSize(26, 20)
        self._refresh_color_swatch(self.border_color_preview, self._border_color)
        bc_row = QHBoxLayout()
        bc_row.addWidget(self.border_color_preview)
        bc_row.addWidget(self.border_color_btn)
        opts.addRow("Couleur :", bc_row)
        layout.addLayout(opts)
        layout.addStretch(1)
        return widget

    def _build_number_tab(self, current_fmt: str | None) -> QWidget:
        widget = QWidget()
        layout = QFormLayout(widget)

        self.fmt_combo = QComboBox()
        self.fmt_combo.setToolTip("Choisissez le format d'affichage : monnaie, pourcentage, date, etc.")
        for code, label in BUILTIN_NUMBER_FORMATS:
            self.fmt_combo.addItem(label, code)
        self.fmt_combo.addItem("Personnalisé...", "__custom__")

        self.custom_fmt_edit = QLineEdit()
        self.custom_fmt_edit.setToolTip("Saisissez votre propre code de format, par exemple #,##0.0 \"kg\".")
        self.custom_fmt_edit.setPlaceholderText('Ex: #,##0.0 "kg" ou dd/mm/yyyy')

        if current_fmt is None or current_fmt == "general":
            self.fmt_combo.setCurrentIndex(0)
        else:
            idx = self.fmt_combo.findData(current_fmt)
            if idx >= 0:
                self.fmt_combo.setCurrentIndex(idx)
            else:
                self.fmt_combo.setCurrentIndex(self.fmt_combo.count() - 1)
                self.custom_fmt_edit.setText(current_fmt)

        self.custom_fmt_edit.setEnabled(self.fmt_combo.currentData() == "__custom__")
        self.fmt_combo.currentIndexChanged.connect(self._on_fmt_changed)
        self.custom_fmt_edit.textChanged.connect(self._update_number_preview)

        self.preview_label = QLabel()
        self.preview_label.setStyleSheet(
            "background-color: #f1f5f9; padding: 6px; border: 1px solid #cbd5e1;"
        )

        layout.addRow("Catégorie :", self.fmt_combo)
        layout.addRow("Format personnalisé :", self.custom_fmt_edit)
        layout.addRow("Aperçu :", self.preview_label)
        return widget

    @staticmethod
    def _refresh_color_swatch(label: QLabel, hex_color: str | None) -> None:
        if hex_color:
            label.setStyleSheet(
                f"background-color: {hex_color}; border: 1px solid #64748b;"
            )
        else:
            label.setStyleSheet(
                "background-color: transparent; border: 1px dashed #94a3b8;"
            )

    def _pick_text_color(self) -> None:
        initial = QColor(self._text_color or "#0f172a")
        color = QColorDialog.getColor(initial, self, "Couleur du texte")
        if color.isValid():
            self._text_color = color.name()
            self._refresh_color_swatch(self.text_color_preview, self._text_color)

    def _clear_text_color(self) -> None:
        self._text_color = None
        self._refresh_color_swatch(self.text_color_preview, None)

    def _pick_bg_color(self) -> None:
        initial = QColor(self._bg_color or "#fef08a")
        color = QColorDialog.getColor(initial, self, "Couleur de fond")
        if color.isValid():
            self._bg_color = color.name()
            self._refresh_color_swatch(self.bg_color_preview, self._bg_color)

    def _clear_bg_color(self) -> None:
        self._bg_color = None
        self._refresh_color_swatch(self.bg_color_preview, None)

    def _pick_border_color(self) -> None:
        color = QColorDialog.getColor(QColor(self._border_color), self, "Couleur de bordure")
        if color.isValid():
            self._border_color = color.name()
            self._refresh_color_swatch(self.border_color_preview, self._border_color)

    def _on_fmt_changed(self) -> None:
        is_custom = self.fmt_combo.currentData() == "__custom__"
        self.custom_fmt_edit.setEnabled(is_custom)
        self._update_number_preview()

    def _update_number_preview(self) -> None:
        fmt = self.selected_number_format()
        sample = self._sample_value if self._sample_value is not None else 1234.56
        self.preview_label.setText(format_cell_value(sample, fmt))

    def selected_style(self) -> CellStyle:
        """Retourne le CellStyle configuré dans le dialogue."""
        borders: dict[str, dict[str, str]] = {}
        line_style = str(self.border_style_combo.currentData())
        spec = {"style": line_style, "color": self._border_color}
        if self.border_top.isChecked():
            borders["top"] = dict(spec)
        if self.border_bottom.isChecked():
            borders["bottom"] = dict(spec)
        if self.border_left.isChecked():
            borders["left"] = dict(spec)
        if self.border_right.isChecked():
            borders["right"] = dict(spec)

        return CellStyle(
            font_family=(
                self.font_combo.currentFont().family()
                if self.use_custom_font.isChecked()
                else None
            ),
            font_size=(
                self.size_spin.value() if self.use_custom_size.isChecked() else None
            ),
            bold=self.bold_check.isChecked(),
            italic=self.italic_check.isChecked(),
            underline=self.underline_check.isChecked(),
            text_color=self._text_color,
            bg_color=self._bg_color,
            h_align=self.h_align_combo.currentData(),
            v_align=self.v_align_combo.currentData(),
            borders=borders,
        )

    def selected_number_format(self) -> str | None:
        """Retourne le code de format numérique sélectionné."""
        data = self.fmt_combo.currentData()
        if data == "__custom__":
            custom = self.custom_fmt_edit.text().strip()
            return custom if custom else None
        return None if data == "general" else str(data)


class CsvOptionsDialog(QDialog):
    """Dialogue de configuration pour l'importation ou l'exportation CSV."""

    def __init__(self, *, is_export: bool = False, parent: Any = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Options d'export CSV" if is_export else "Options d'import CSV")
        layout = QFormLayout(self)

        self.sep_combo = QComboBox()
        self.sep_combo.setToolTip("Choisissez le caractère qui sépare les colonnes dans le fichier CSV.")
        if not is_export:
            self.sep_combo.addItem("Détection automatique", "auto")
        self.sep_combo.addItem("Point-virgule (;)", ";")
        self.sep_combo.addItem("Virgule (,)", ",")
        self.sep_combo.addItem("Tabulation (Tab)", "\t")
        layout.addRow("Séparateur :", self.sep_combo)

        self.enc_combo = QComboBox()
        self.enc_combo.setToolTip("Choisissez l'encodage des caractères ; UTF-8 avec BOM est conseillé pour Excel.")
        if not is_export:
            self.enc_combo.addItem("Détection automatique", "auto")
        self.enc_combo.addItem("UTF-8 avec BOM (recommandé Excel)", "utf-8-sig")
        self.enc_combo.addItem("UTF-8", "utf-8")
        self.enc_combo.addItem("Windows-1252 (cp1252)", "cp1252")
        self.enc_combo.addItem("ISO-8859-1 (latin-1)", "latin-1")
        layout.addRow("Encodage :", self.enc_combo)

        self.export_formulas_chk = QCheckBox("Exporter les formules brutes (=...)")
        self.export_formulas_chk.setToolTip("Cochez pour exporter les formules telles quelles au lieu de leurs résultats.")
        self.export_formulas_chk.setVisible(is_export)
        if is_export:
            layout.addRow("", self.export_formulas_chk)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addRow(buttons)

    def options(self) -> CsvOptions:
        return CsvOptions(
            delimiter=str(self.sep_combo.currentData()),
            encoding=str(self.enc_combo.currentData()),
            export_formulas=self.export_formulas_chk.isChecked(),
        )


class PrintSettingsDialog(QDialog):
    """Dialogue de mise en page pour l'export PDF et l'impression."""

    def __init__(self, initial: PrintSettings | None = None, parent: Any = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Mise en page et impression")
        opts = initial or PrintSettings()
        layout = QFormLayout(self)

        self.orientation_combo = QComboBox()
        self.orientation_combo.setToolTip("Choisissez l'orientation de la page : verticale (portrait) ou horizontale (paysage).")
        self.orientation_combo.addItem("Portrait", False)
        self.orientation_combo.addItem("Paysage", True)
        self.orientation_combo.setCurrentIndex(1 if opts.landscape else 0)
        layout.addRow("Orientation :", self.orientation_combo)

        self.margin_top = QDoubleSpinBox()
        self.margin_top.setToolTip("Définissez la marge vide en haut de la page, en millimètres.")
        self.margin_bottom = QDoubleSpinBox()
        self.margin_bottom.setToolTip("Définissez la marge vide en bas de la page, en millimètres.")
        self.margin_left = QDoubleSpinBox()
        self.margin_left.setToolTip("Définissez la marge vide à gauche de la page, en millimètres.")
        self.margin_right = QDoubleSpinBox()
        self.margin_right.setToolTip("Définissez la marge vide à droite de la page, en millimètres.")
        for spin, val in (
            (self.margin_top, opts.margin_top_mm),
            (self.margin_bottom, opts.margin_bottom_mm),
            (self.margin_left, opts.margin_left_mm),
            (self.margin_right, opts.margin_right_mm),
        ):
            spin.setRange(0.0, 50.0)
            spin.setSuffix(" mm")
            spin.setDecimals(1)
            spin.setValue(val)

        margins_row = QHBoxLayout()
        margins_row.addWidget(QLabel("H:"))
        margins_row.addWidget(self.margin_top)
        margins_row.addWidget(QLabel("B:"))
        margins_row.addWidget(self.margin_bottom)
        margins_row.addWidget(QLabel("G:"))
        margins_row.addWidget(self.margin_left)
        margins_row.addWidget(QLabel("D:"))
        margins_row.addWidget(self.margin_right)
        layout.addRow("Marges :", margins_row)

        self.fit_width_chk = QCheckBox("Ajuster toutes les colonnes à la largeur de la page")
        self.fit_width_chk.setToolTip("Cochez pour réduire l'impression afin que toutes les colonnes tiennent sur une page.")
        self.fit_width_chk.setChecked(opts.fit_to_page_width)
        layout.addRow("", self.fit_width_chk)

        self.gridlines_chk = QCheckBox("Afficher le quadrillage")
        self.gridlines_chk.setToolTip("Cochez pour imprimer les lignes du tableau autour des cellules.")
        self.gridlines_chk.setChecked(opts.show_gridlines)
        layout.addRow("", self.gridlines_chk)

        self.headers_chk = QCheckBox("Afficher les en-têtes (A, B... / 1, 2...)")
        self.headers_chk.setToolTip("Cochez pour imprimer les lettres de colonnes et les numéros de lignes.")
        self.headers_chk.setChecked(opts.show_headers)
        layout.addRow("", self.headers_chk)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addRow(buttons)

    def settings(self) -> PrintSettings:
        return PrintSettings(
            landscape=bool(self.orientation_combo.currentData()),
            margin_top_mm=self.margin_top.value(),
            margin_bottom_mm=self.margin_bottom.value(),
            margin_left_mm=self.margin_left.value(),
            margin_right_mm=self.margin_right.value(),
            fit_to_page_width=self.fit_width_chk.isChecked(),
            show_gridlines=self.gridlines_chk.isChecked(),
            show_headers=self.headers_chk.isChecked(),
        )


class SortDialog(QDialog):
    """Dialogue de configuration du tri de lignes."""

    def __init__(
        self,
        available_cols: list[tuple[int, str]],
        default_col: int,
        parent: Any = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Trier les données")
        layout = QFormLayout(self)

        self.col_combo = QComboBox()
        self.col_combo.setToolTip("Choisissez la colonne qui sert de clé de tri des lignes.")
        for col_idx, label in available_cols:
            self.col_combo.addItem(label, col_idx)
        idx = self.col_combo.findData(default_col)
        self.col_combo.setCurrentIndex(max(0, idx))
        layout.addRow("Trier selon :", self.col_combo)

        self.order_combo = QComboBox()
        self.order_combo.setToolTip("Choisissez l'ordre du tri : croissant (A vers Z) ou décroissant (Z vers A).")
        self.order_combo.addItem("Croissant (A → Z, 0 → 9)", True)
        self.order_combo.addItem("Décroissant (Z → A, 9 → 0)", False)
        layout.addRow("Ordre :", self.order_combo)

        self.mode_combo = QComboBox()
        self.mode_combo.setToolTip("Laissez « Automatique » pour détecter seul si les valeurs sont des nombres ou du texte.")
        self.mode_combo.addItem("Automatique", "auto")
        self.mode_combo.addItem("Numérique", "numeric")
        self.mode_combo.addItem("Alphabétique", "alpha")
        layout.addRow("Type de tri :", self.mode_combo)

        self.has_header_chk = QCheckBox("La première ligne est un en-tête (ne pas trier)")
        self.has_header_chk.setToolTip("Cochez pour garder la première ligne (titres des colonnes) à sa place.")
        self.has_header_chk.setChecked(True)
        layout.addRow("", self.has_header_chk)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addRow(buttons)

    def params(self) -> tuple[int, bool, str, bool]:
        return (
            int(self.col_combo.currentData()),
            bool(self.order_combo.currentData()),
            str(self.mode_combo.currentData()),
            self.has_header_chk.isChecked(),
        )


class FilterDialog(QDialog):
    """Dialogue de filtrage d'une colonne par valeurs ou texte."""

    def __init__(
        self,
        col_label: str,
        distinct_values: list[str],
        current_spec: dict[str, Any] | None = None,
        parent: Any = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle(f"Filtrer la colonne {col_label}")
        self.resize(340, 380)
        layout = QVBoxLayout(self)

        self.contains_edit = QLineEdit()
        self.contains_edit.setToolTip("Saisissez un texte : seules les lignes qui le contiennent seront affichées.")
        self.contains_edit.setPlaceholderText("Filtrer par texte contenu (optionnel)...")
        if current_spec and current_spec.get("contains"):
            self.contains_edit.setText(str(current_spec["contains"]))
        layout.addWidget(QLabel("Contient :"))
        layout.addWidget(self.contains_edit)

        btn_row = QHBoxLayout()
        btn_all = QPushButton("Tout cocher")
        btn_all.setToolTip("Coche toutes les valeurs de la liste pour les garder toutes.")
        btn_none = QPushButton("Tout décocher")
        btn_none.setToolTip("Décoche toutes les valeurs pour n'en garder aucune.")
        btn_all.clicked.connect(lambda: self._set_all(True))
        btn_none.clicked.connect(lambda: self._set_all(False))
        btn_row.addWidget(btn_all)
        btn_row.addWidget(btn_none)
        layout.addLayout(btn_row)

        self.list_widget = QListWidget()
        self.list_widget.setToolTip("Cochez les valeurs à garder ; les lignes des valeurs décochées seront masquées.")
        allowed = (
            set(current_spec["allowed_values"])
            if current_spec and "allowed_values" in current_spec
            else None
        )
        for val in distinct_values:
            item = QListWidgetItem(val if val != "" else "(Vide)")
            item.setData(Qt.ItemDataRole.UserRole, val)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            checked = True if allowed is None else (val in allowed)
            item.setCheckState(
                Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked
            )
            self.list_widget.addItem(item)
        layout.addWidget(self.list_widget, stretch=1)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _set_all(self, checked: bool) -> None:
        state = Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked
        for i in range(self.list_widget.count()):
            self.list_widget.item(i).setCheckState(state)

    def filter_result(self) -> tuple[set[str] | None, str | None]:
        checked_vals: set[str] = set()
        total = self.list_widget.count()
        for i in range(total):
            item = self.list_widget.item(i)
            if item.checkState() == Qt.CheckState.Checked:
                checked_vals.add(str(item.data(Qt.ItemDataRole.UserRole)))
        allowed = None if len(checked_vals) == total else checked_vals
        contains = self.contains_edit.text().strip() or None
        return allowed, contains


class FindDialog(QDialog):
    """Dialogue de recherche dans la feuille ou le classeur."""

    def __init__(self, on_find_callback: Any, parent: Any = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Rechercher")
        self._on_find = on_find_callback
        layout = QVBoxLayout(self)

        form = QFormLayout()
        self.query_edit = QLineEdit()
        self.query_edit.setToolTip("Saisissez le texte ou le nombre que vous cherchez dans les cellules.")
        self.query_edit.setPlaceholderText("Texte ou valeur à rechercher...")
        form.addRow("Rechercher :", self.query_edit)
        layout.addLayout(form)

        self.case_chk = QCheckBox("Respecter la casse")
        self.case_chk.setToolTip("Cochez pour distinguer majuscules et minuscules lors de la recherche.")
        self.entire_chk = QCheckBox("Cellule entière uniquement")
        self.entire_chk.setToolTip("Cochez pour trouver seulement les cellules égales exactement au texte cherché.")
        self.all_sheets_chk = QCheckBox("Rechercher dans tout le classeur")
        self.all_sheets_chk.setToolTip("Cochez pour chercher dans toutes les feuilles, pas seulement l'active.")
        layout.addWidget(self.case_chk)
        layout.addWidget(self.entire_chk)
        layout.addWidget(self.all_sheets_chk)

        self.result_label = QLabel("")
        self.result_label.setStyleSheet("color: #475569;")
        layout.addWidget(self.result_label)

        btn_row = QHBoxLayout()
        btn_prev = QPushButton("Précédent")
        btn_prev.setToolTip("Va au résultat précédent de la recherche.")
        btn_next = QPushButton("Suivant")
        btn_next.setToolTip("Va au résultat suivant de la recherche.")
        btn_next.setDefault(True)
        btn_close = QPushButton("Fermer")
        btn_close.setToolTip("Ferme la fenêtre de recherche sans rien modifier.")
        btn_prev.clicked.connect(lambda: self._trigger(-1))
        btn_next.clicked.connect(lambda: self._trigger(1))
        btn_close.clicked.connect(self.close)
        btn_row.addWidget(btn_prev)
        btn_row.addWidget(btn_next)
        btn_row.addWidget(btn_close)
        layout.addLayout(btn_row)

    def _trigger(self, direction: int) -> None:
        msg = self._on_find(
            self.query_edit.text(),
            direction,
            self.case_chk.isChecked(),
            self.entire_chk.isChecked(),
            self.all_sheets_chk.isChecked(),
        )
        self.result_label.setText(msg)


class RemoveDuplicatesDialog(QDialog):
    """Dialogue de sélection des colonnes pour supprimer les doublons."""

    def __init__(self, cols: list[tuple[int, str]], parent: Any = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Supprimer les doublons")
        self.resize(320, 320)
        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("Colonnes à comparer pour détecter les doublons :"))

        self.list_widget = QListWidget()
        self.list_widget.setToolTip("Cochez les colonnes à comparer : deux lignes identiques sur ces colonnes seront supprimées.")
        for col_idx, label in cols:
            item = QListWidgetItem(label)
            item.setData(Qt.ItemDataRole.UserRole, col_idx)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setCheckState(Qt.CheckState.Checked)
            self.list_widget.addItem(item)
        layout.addWidget(self.list_widget, stretch=1)

        self.header_chk = QCheckBox("Ignorer la première ligne (en-têtes)")
        self.header_chk.setToolTip("Cochez pour ne jamais supprimer la première ligne des titres.")
        self.header_chk.setChecked(True)
        layout.addWidget(self.header_chk)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def selection(self) -> tuple[list[int], bool]:
        cols: list[int] = []
        for i in range(self.list_widget.count()):
            item = self.list_widget.item(i)
            if item.checkState() == Qt.CheckState.Checked:
                cols.append(int(item.data(Qt.ItemDataRole.UserRole)))
        return cols, self.header_chk.isChecked()


class ChartDialog(QDialog):
    """Dialogue de création et de modification d'un graphique Matplotlib."""

    def __init__(self, initial: ChartSpec, parent: Any = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Configurer le graphique")
        self.resize(440, 340)
        self._chart_id = initial.chart_id

        layout = QFormLayout(self)

        self.type_combo = QComboBox()
        self.type_combo.setToolTip("Choisissez le style du graphique : courbe, barres, secteurs, etc.")
        for code, label in CHART_TYPES:
            self.type_combo.addItem(label, code)
        idx = self.type_combo.findData(initial.chart_type)
        self.type_combo.setCurrentIndex(max(0, idx))
        layout.addRow("Type de graphique :", self.type_combo)

        self.title_edit = QLineEdit(initial.title)
        self.title_edit.setToolTip("Saisissez le titre qui apparaîtra au-dessus du graphique.")
        layout.addRow("Titre :", self.title_edit)

        self.categories_edit = QLineEdit(initial.categories_range or "")
        self.categories_edit.setToolTip("Indiquez la plage des étiquettes, par exemple A2:A10 (facultatif).")
        self.categories_edit.setPlaceholderText("Ex: A2:A10 (optionnel)")
        layout.addRow("Plage des catégories :", self.categories_edit)

        series_text = "\n".join(
            f"{s.get('name', 'Série')}|{s.get('range', '')}" for s in initial.series
        )
        self.series_edit = QLineEdit(
            "; ".join(f"{s.get('name', 'Série')}={s.get('range', '')}" for s in initial.series)
        )
        if not self.series_edit.text() and series_text:
            self.series_edit.setText(series_text)
        self.series_edit.setToolTip(
            "Format : Nom=Plage séparés par ';' (ex: Ventes=B2:B10; Objectif=C2:C10)"
        )
        layout.addRow("Séries (Nom=Plage; ...) :", self.series_edit)

        self.legend_chk = QCheckBox("Afficher la légende")
        self.legend_chk.setToolTip("Cochez pour afficher la légende qui identifie chaque série du graphique.")
        self.legend_chk.setChecked(initial.show_legend)
        layout.addRow("", self.legend_chk)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addRow(buttons)

    def chart_spec(self) -> ChartSpec:
        series: list[dict[str, str]] = []
        raw_series = self.series_edit.text().strip()
        for idx, chunk in enumerate(raw_series.split(";"), start=1):
            part = chunk.strip()
            if not part:
                continue
            if "=" in part:
                name, rng = part.split("=", 1)
                series.append({"name": name.strip() or f"Série {idx}", "range": rng.strip()})
            else:
                series.append({"name": f"Série {idx}", "range": part})

        return ChartSpec(
            chart_id=self._chart_id,
            chart_type=str(self.type_combo.currentData()),
            title=self.title_edit.text().strip() or "Graphique",
            categories_range=self.categories_edit.text().strip() or None,
            series=series,
            show_legend=self.legend_chk.isChecked(),
        )


class ConditionalFormatDialog(QDialog):
    """Dialogue de gestion des règles de mise en forme conditionnelle."""

    def __init__(
        self,
        rules: list[ConditionalRule],
        default_range: tuple[int, int, int, int],
        parent: Any = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Mise en forme conditionnelle")
        self.resize(520, 440)
        self._rules: list[ConditionalRule] = [
            ConditionalRule.from_dict(r.to_dict()) for r in rules
        ]
        self._bg_color = "#fef08a"
        self._text_color = "#991b1b"

        layout = QVBoxLayout(self)

        # Liste des règles existantes
        layout.addWidget(QLabel("Règles actives sur la feuille :"))
        self.rules_list = QListWidget()
        self.rules_list.setToolTip("Liste des règles existantes ; sélectionnez-en une avant de la supprimer.")
        layout.addWidget(self.rules_list, stretch=1)

        btn_del = QPushButton("Supprimer la règle sélectionnée")
        btn_del.setToolTip("Supprime la règle sélectionnée dans la liste ci-dessus.")
        btn_del.clicked.connect(self._remove_selected_rule)
        layout.addWidget(btn_del)

        # Ajout d'une nouvelle règle
        add_box = QGroupBox("Nouvelle règle")
        form = QFormLayout(add_box)

        r1, c1, r2, c2 = default_range
        self.range_edit = QLineEdit(f"{cell_ref(r1, c1)}:{cell_ref(r2, c2)}")
        self.range_edit.setToolTip("Indiquez la plage de cellules concernée, par exemple B2:B20.")
        form.addRow("Plage :", self.range_edit)

        self.op_combo = QComboBox()
        self.op_combo.setToolTip("Choisissez la condition qui déclenchera la mise en forme (supérieur, entre...).")
        for code, label in VALID_CF_OPERATORS:
            self.op_combo.addItem(label, code)
        self.op_combo.currentIndexChanged.connect(self._on_op_changed)
        form.addRow("Condition :", self.op_combo)

        self.val1_edit = QLineEdit("100")
        self.val1_edit.setToolTip("Saisissez la première valeur à comparer avec chaque cellule.")
        self.val2_edit = QLineEdit("200")
        self.val2_edit.setToolTip("Saisissez la seconde valeur, utilisée seulement pour la condition « entre ».")
        self.val2_edit.setEnabled(False)
        form.addRow("Valeur 1 :", self.val1_edit)
        form.addRow("Valeur 2 (si 'entre') :", self.val2_edit)

        colors_row = QHBoxLayout()
        btn_bg = QPushButton("Couleur fond...")
        btn_bg.setToolTip("Choisissez la couleur de fond appliquée aux cellules qui remplissent la condition.")
        btn_bg.clicked.connect(self._pick_bg)
        btn_tc = QPushButton("Couleur texte...")
        btn_tc.setToolTip("Choisissez la couleur du texte appliquée aux cellules qui remplissent la condition.")
        btn_tc.clicked.connect(self._pick_tc)
        self.bold_chk = QCheckBox("Gras")
        self.bold_chk.setToolTip("Cochez pour mettre en gras les cellules qui remplissent la condition.")
        self.italic_chk = QCheckBox("Italique")
        self.italic_chk.setToolTip("Cochez pour mettre en italique les cellules qui remplissent la condition.")
        colors_row.addWidget(btn_bg)
        colors_row.addWidget(btn_tc)
        colors_row.addWidget(self.bold_chk)
        colors_row.addWidget(self.italic_chk)
        form.addRow("Style appliqué :", colors_row)

        btn_add = QPushButton("Ajouter la règle")
        btn_add.setToolTip("Ajoute cette nouvelle règle à la liste des règles actives.")
        btn_add.clicked.connect(self._add_rule)
        form.addRow(btn_add)

        layout.addWidget(add_box)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

        self._refresh_list()

    def _on_op_changed(self) -> None:
        self.val2_edit.setEnabled(self.op_combo.currentData() == "between")

    def _pick_bg(self) -> None:
        c = QColorDialog.getColor(QColor(self._bg_color), self, "Couleur de fond MFC")
        if c.isValid():
            self._bg_color = c.name()

    def _pick_tc(self) -> None:
        c = QColorDialog.getColor(QColor(self._text_color), self, "Couleur de texte MFC")
        if c.isValid():
            self._text_color = c.name()

    def _refresh_list(self) -> None:
        self.rules_list.clear()
        for rule in self._rules:
            rng_txt = f"{cell_ref(rule.r1, rule.c1)}:{cell_ref(rule.r2, rule.c2)}"
            extra = f" et {rule.value2}" if rule.operator == "between" else ""
            self.rules_list.addItem(
                f"[{rng_txt}] {rule.operator} {rule.value1}{extra} "
                f"(fond {rule.bg_color or '-'}, texte {rule.text_color or '-'})"
            )

    def _add_rule(self) -> None:
        txt = self.range_edit.text().strip()
        parts = txt.split(":")
        try:
            start = parse_cell_ref_token(parts[0].strip())
            end = parse_cell_ref_token(parts[1].strip()) if len(parts) > 1 else start
        except FormulaSyntaxError:
            return
        rule = ConditionalRule(
            r1=start.row,
            c1=start.col,
            r2=end.row,
            c2=end.col,
            operator=str(self.op_combo.currentData()),
            value1=self.val1_edit.text().strip(),
            value2=self.val2_edit.text().strip() if self.val2_edit.isEnabled() else None,
            bg_color=self._bg_color,
            text_color=self._text_color,
            bold=self.bold_chk.isChecked(),
            italic=self.italic_chk.isChecked(),
        )
        self._rules.append(rule)
        self._refresh_list()

    def _remove_selected_rule(self) -> None:
        row = self.rules_list.currentRow()
        if 0 <= row < len(self._rules):
            self._rules.pop(row)
            self._refresh_list()

    def rules(self) -> list[ConditionalRule]:
        return self._rules


class FunctionBrowserDialog(QDialog):
    """Catalogue interactif des fonctions disponibles avec syntaxe, aide et insertion."""

    def __init__(
        self,
        registry: FunctionRegistry | None = None,
        initial_query: str = "",
        target_cell_ref: str = "A1",
        target_coord: tuple[int, int] = (0, 0),
        parent: Any = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Catalogue des fonctions (fx)")
        self.resize(780, 500)
        self._registry = registry or create_default_registry()
        self._target_cell_ref = target_cell_ref
        self._target_coord = target_coord
        self._chosen_action: tuple[str, str] | None = None

        layout = QVBoxLayout(self)

        # Barre de recherche et filtre par catégorie
        top_row = QHBoxLayout()
        self.search_edit = QLineEdit(initial_query)
        self.search_edit.setToolTip("Tapez un nom ou un mot-clé pour retrouver une fonction dans le catalogue.")
        self.search_edit.setPlaceholderText(
            "Rechercher une fonction, un alias (SUM, IF...) ou un mot-clé..."
        )
        self.search_edit.setClearButtonEnabled(True)
        self.search_edit.textChanged.connect(self._refresh_list)

        self.category_combo = QComboBox()
        self.category_combo.setToolTip("Filtrez la liste en choisissant une catégorie de fonctions.")
        self.category_combo.addItem("Toutes les catégories", "Toutes")
        categories = sorted({doc.category for doc in self._registry.list_docs()})
        for cat in categories:
            self.category_combo.addItem(cat, cat)
        self.category_combo.currentIndexChanged.connect(self._refresh_list)

        top_row.addWidget(QLabel("Rechercher :"))
        top_row.addWidget(self.search_edit, stretch=1)
        top_row.addWidget(QLabel("Catégorie :"))
        top_row.addWidget(self.category_combo)
        layout.addLayout(top_row)

        # Panneau liste + fiche détaillée
        splitter = QSplitter(Qt.Orientation.Horizontal, self)

        self.func_list = QListWidget()
        self.func_list.setToolTip("Sélectionnez une fonction pour voir sa syntaxe, sa description et un exemple.")
        self.func_list.currentItemChanged.connect(self._on_selection_changed)
        self.func_list.itemDoubleClicked.connect(lambda _item: self._insert_template())
        splitter.addWidget(self.func_list)

        detail_frame = QFrame()
        detail_frame.setFrameShape(QFrame.Shape.StyledPanel)
        detail_frame.setStyleSheet("QFrame { background-color: #ffffff; border-radius: 4px; }")
        detail_layout = QVBoxLayout(detail_frame)
        detail_layout.setContentsMargins(14, 14, 14, 14)
        detail_layout.setSpacing(8)

        self.title_label = QLabel("")
        title_font = QFont()
        title_font.setPointSize(14)
        title_font.setBold(True)
        self.title_label.setFont(title_font)

        self.meta_label = QLabel("")
        self.meta_label.setStyleSheet("color: #475569; font-size: 12px;")

        lbl_syn = QLabel("Syntaxe :")
        lbl_syn.setStyleSheet("font-weight: 600; color: #0f172a;")
        self.signature_label = QLabel("")
        self.signature_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.signature_label.setWordWrap(True)
        self.signature_label.setStyleSheet(
            "background-color: #f1f5f9; border: 1px solid #cbd5e1; "
            "border-radius: 4px; padding: 8px; font-family: monospace; color: #0f172a;"
        )

        lbl_desc = QLabel("Description :")
        lbl_desc.setStyleSheet("font-weight: 600; color: #0f172a;")
        self.summary_label = QLabel("")
        self.summary_label.setWordWrap(True)

        self.details_label = QLabel("")
        self.details_label.setWordWrap(True)
        self.details_label.setStyleSheet("color: #334155;")

        lbl_ex = QLabel(
            f"Exemple (cliquez pour copier dans {self._target_cell_ref}) :"
        )
        lbl_ex.setStyleSheet("font-weight: 600; color: #0f172a;")
        self.example_button = QPushButton("")
        self.example_button.setCursor(Qt.CursorShape.PointingHandCursor)
        self.example_button.setToolTip(
            f"Cliquer pour copier cet exemple directement dans {self._target_cell_ref} "
            "et mettre en surbrillance les cellules impactées"
        )
        self.example_button.setStyleSheet(
            """
            QPushButton {
                background-color: #ecfdf5;
                border: 1px solid #a7f3d0;
                border-radius: 4px;
                padding: 8px 10px;
                font-family: monospace;
                color: #065f46;
                text-align: left;
            }
            QPushButton:hover {
                background-color: #d1fae5;
                border-color: #34d399;
            }
            QPushButton:pressed {
                background-color: #a7f3d0;
            }
            QPushButton:disabled {
                color: #94a3b8;
                background-color: #f8fafc;
                border-color: #e2e8f0;
            }
            """
        )
        self.example_button.clicked.connect(self._on_example_clicked)

        hint_note = QLabel(
            "Astuce : séparez les arguments par « ; » et les plages par « : » (ex. B2:B10)."
        )
        hint_note.setWordWrap(True)
        hint_note.setStyleSheet("color: #64748b; font-size: 11px;")

        detail_layout.addWidget(self.title_label)
        detail_layout.addWidget(self.meta_label)
        detail_layout.addWidget(lbl_syn)
        detail_layout.addWidget(self.signature_label)
        detail_layout.addWidget(lbl_desc)
        detail_layout.addWidget(self.summary_label)
        detail_layout.addWidget(self.details_label)
        detail_layout.addWidget(lbl_ex)
        detail_layout.addWidget(self.example_button)
        detail_layout.addStretch(1)
        detail_layout.addWidget(hint_note)

        splitter.addWidget(detail_frame)
        splitter.setSizes([310, 440])
        layout.addWidget(splitter, stretch=1)

        # Boutons d'action
        btn_row = QHBoxLayout()
        self.btn_insert = QPushButton("Insérer la fonction")
        self.btn_insert.setDefault(True)
        self.btn_insert.setToolTip("Insère le modèle de la fonction sélectionnée dans la cellule active.")
        self.btn_insert.clicked.connect(self._insert_template)

        self.btn_example = QPushButton(f"Copier l'exemple dans {self._target_cell_ref}")
        self.btn_example.setToolTip(f"Copie l'exemple complet directement dans la cellule {self._target_cell_ref}.")
        self.btn_example.clicked.connect(self._on_example_clicked)

        btn_close = QPushButton("Fermer")
        btn_close.setToolTip("Ferme le catalogue sans insérer de fonction.")
        btn_close.clicked.connect(self.reject)

        btn_row.addWidget(self.btn_insert)
        btn_row.addWidget(self.btn_example)
        btn_row.addStretch(1)
        btn_row.addWidget(btn_close)
        layout.addLayout(btn_row)

        self._refresh_list()

    def _refresh_list(self) -> None:
        query = self.search_edit.text()
        category = str(self.category_combo.currentData())
        docs = self._registry.search_docs(query=query, category=category)

        self.func_list.clear()
        for doc in docs:
            item = QListWidgetItem(f"{doc.name}  —  {doc.summary}")
            item.setData(Qt.ItemDataRole.UserRole, doc)
            self.func_list.addItem(item)

        if self.func_list.count() > 0:
            self.func_list.setCurrentRow(0)
        else:
            self._show_doc(None)

    def _on_selection_changed(
        self,
        current: QListWidgetItem | None,
        _previous: QListWidgetItem | None,
    ) -> None:
        doc = current.data(Qt.ItemDataRole.UserRole) if current is not None else None
        self._show_doc(doc)

    def _show_doc(self, doc: FunctionDoc | None) -> None:
        has_doc = doc is not None
        self.btn_insert.setEnabled(has_doc)
        self.btn_example.setEnabled(has_doc)
        self.example_button.setEnabled(has_doc)
        if doc is None:
            self.title_label.setText("Aucune fonction correspondante")
            self.meta_label.setText("")
            self.signature_label.setText("-")
            self.summary_label.setText("Essayez un autre mot-clé ou sélectionnez « Toutes les catégories ».")
            self.details_label.setText("")
            self.example_button.setText("-")
            return

        self.title_label.setText(doc.name)
        alias_txt = f"  •  Alias : {', '.join(doc.aliases)}" if doc.aliases else ""
        self.meta_label.setText(f"Catégorie : {doc.category}{alias_txt}")
        self.signature_label.setText(doc.signature)
        self.summary_label.setText(doc.summary)
        self.details_label.setText(doc.details)
        self.example_button.setText(doc.example)

    def _current_doc(self) -> FunctionDoc | None:
        item = self.func_list.currentItem()
        return item.data(Qt.ItemDataRole.UserRole) if item is not None else None

    def _insert_template(self) -> None:
        doc = self._current_doc()
        if doc is None:
            return
        self._chosen_action = ("template", doc.name)
        self.accept()

    def _on_example_clicked(self) -> None:
        doc = self._current_doc()
        if doc is None:
            return

        spans = extract_formula_references(doc.example)
        refs_summary = (
            ", ".join(s.label for s in spans)
            if spans
            else "aucune cellule référencée"
        )
        tr, tc = self._target_coord
        overlaps = any(
            s.sheet_name is None and s.r1 <= tr <= s.r2 and s.c1 <= tc <= s.c2
            for s in spans
        )

        body = (
            f"Copier l'exemple « {doc.example} » directement dans la cellule "
            f"{self._target_cell_ref} ?\n\n"
            f"Cellules impactées (mises en surbrillance) : {refs_summary}"
        )
        if overlaps:
            body += (
                f"\n\nAttention : la cellule cible {self._target_cell_ref} fait partie "
                "des cellules référencées (référence circulaire possible)."
            )

        msg = QMessageBox(self)
        msg.setIcon(QMessageBox.Icon.Question)
        msg.setWindowTitle("Copier l'exemple dans la feuille")
        msg.setText(body)
        btn_copy = msg.addButton(
            f"Copier dans {self._target_cell_ref}",
            QMessageBox.ButtonRole.AcceptRole,
        )
        btn_bar = msg.addButton(
            "Mettre dans la barre de formule",
            QMessageBox.ButtonRole.ActionRole,
        )
        msg.addButton("Annuler", QMessageBox.ButtonRole.RejectRole)
        msg.setDefaultButton(btn_copy)
        msg.exec()

        clicked = msg.clickedButton()
        if clicked is btn_copy:
            self._chosen_action = ("copy_example", doc.example)
            self.accept()
        elif clicked is btn_bar:
            self._chosen_action = ("example", doc.example)
            self.accept()

    def chosen_action(self) -> tuple[str, str] | None:
        return self._chosen_action


class CommandHistoryDialog(QDialog):
    """Journal interactif de toutes les commandes et formules tapées."""

    keepPreferenceChanged = Signal(bool)

    def __init__(
        self,
        store: CommandHistoryStore,
        current_workbook_name: str,
        target_cell_ref: str = "A1",
        parent: Any = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Historique des commandes")
        self.resize(880, 540)
        self._store = store
        self._current_wb_name = current_workbook_name
        self._target_cell_ref = target_cell_ref
        self._chosen_action: tuple[str, str] | None = None
        self._entries: list[CommandHistoryEntry] = []

        layout = QVBoxLayout(self)

        # Option de conservation persistante
        pref = self._store.get_keep_history_preference()
        self.keep_chk = QCheckBox(
            "Conserver automatiquement l'historique de toutes les commandes tapées (base locale)"
        )
        self.keep_chk.setToolTip("Cochez pour enregistrer automatiquement chaque commande dans l'historique.")
        self.keep_chk.setChecked(pref is not False)
        self.keep_chk.toggled.connect(self._on_keep_toggled)
        layout.addWidget(self.keep_chk)

        # Barre de recherche et filtres
        filter_row = QHBoxLayout()
        self.search_edit = QLineEdit()
        self.search_edit.setToolTip("Tapez un mot pour filtrer l'historique : formule, valeur, action ou cellule.")
        self.search_edit.setPlaceholderText(
            "Rechercher une formule, valeur, action ou cellule (=SOMME, B2...)..."
        )
        self.search_edit.setClearButtonEnabled(True)
        self.search_edit.textChanged.connect(self._refresh_table)

        self.category_combo = QComboBox()
        self.category_combo.setToolTip("Filtrez l'historique en choisissant le type de commandes à afficher.")
        self.category_combo.addItem("Toutes les catégories", "Toutes")
        default_cats = [
            "Formule",
            "Saisie",
            "Édition",
            "Format",
            "Structure",
            "Données",
            "Feuilles",
            "Graphiques",
            "Historique",
        ]
        all_cats = sorted(set(default_cats) | set(self._store.list_categories()))
        for cat in all_cats:
            self.category_combo.addItem(cat, cat)
        self.category_combo.currentIndexChanged.connect(self._refresh_table)

        self.current_wb_chk = QCheckBox(f"Classeur actif ({current_workbook_name})")
        self.current_wb_chk.setToolTip("Cochez pour n'afficher que les commandes du classeur ouvert.")
        self.current_wb_chk.toggled.connect(self._refresh_table)

        filter_row.addWidget(QLabel("Rechercher :"))
        filter_row.addWidget(self.search_edit, stretch=1)
        filter_row.addWidget(QLabel("Type :"))
        filter_row.addWidget(self.category_combo)
        filter_row.addWidget(self.current_wb_chk)
        layout.addLayout(filter_row)

        # Tableau chronologique (du plus récent au plus ancien)
        self.table = QTableWidget(0, 6, self)
        self.table.setToolTip("Tableau de l'historique ; cliquez sur une ligne pour la réutiliser, double-cliquez pour appliquer.")
        self.table.setHorizontalHeaderLabels(
            ["Date / Heure", "Catégorie", "Feuille", "Cible", "Action", "Commande / Valeur tapée"]
        )
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.table.setAlternatingRowColors(True)
        self.table.verticalHeader().setVisible(False)
        hdr = self.table.horizontalHeader()
        hdr.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(4, QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(5, QHeaderView.ResizeMode.Stretch)
        self.table.itemSelectionChanged.connect(self._update_buttons_state)
        self.table.itemDoubleClicked.connect(lambda _item: self._apply_to_cell())
        layout.addWidget(self.table, stretch=1)

        self.summary_label = QLabel("")
        self.summary_label.setStyleSheet("color: #475569; font-size: 12px;")
        layout.addWidget(self.summary_label)

        # Boutons d'action
        btn_row = QHBoxLayout()
        self.btn_apply = QPushButton(f"Réappliquer dans {self._target_cell_ref}")
        self.btn_apply.setDefault(True)
        self.btn_apply.setToolTip("Redit la commande sélectionnée dans la cellule indiquée.")
        self.btn_apply.clicked.connect(self._apply_to_cell)

        self.btn_formula_bar = QPushButton("Mettre dans la barre de formule")
        self.btn_formula_bar.setToolTip("Place la commande sélectionnée dans la barre de formule, sans l'exécuter.")
        self.btn_formula_bar.clicked.connect(self._send_to_formula_bar)

        self.btn_copy = QPushButton("Copier")
        self.btn_copy.setToolTip("Copie la commande sélectionnée dans le presse-papiers.")
        self.btn_copy.clicked.connect(self._copy_selected)

        btn_export = QPushButton("Exporter CSV...")
        btn_export.setToolTip("Enregistre tout l'historique affiché dans un fichier CSV.")
        btn_export.clicked.connect(self._export_csv)

        btn_clear = QPushButton("Vider l'historique...")
        btn_clear.setToolTip("Supprime définitivement toutes les commandes enregistrées (demande confirmation).")
        btn_clear.clicked.connect(self._clear_history)

        btn_close = QPushButton("Fermer")
        btn_close.setToolTip("Ferme l'historique sans rien modifier.")
        btn_close.clicked.connect(self.reject)

        btn_row.addWidget(self.btn_apply)
        btn_row.addWidget(self.btn_formula_bar)
        btn_row.addWidget(self.btn_copy)
        btn_row.addWidget(btn_export)
        btn_row.addWidget(btn_clear)
        btn_row.addStretch(1)
        btn_row.addWidget(btn_close)
        layout.addLayout(btn_row)

        self._refresh_table()

    def _on_keep_toggled(self, checked: bool) -> None:
        self._store.set_keep_history_preference(checked)
        self.keepPreferenceChanged.emit(checked)

    def _refresh_table(self) -> None:
        wb_filter = self._current_wb_name if self.current_wb_chk.isChecked() else None
        entries = self._store.query(
            search=self.search_edit.text(),
            category=str(self.category_combo.currentData()),
            workbook_name=wb_filter,
            limit=1000,
        )
        self._entries = entries
        self.table.setRowCount(len(entries))
        for row_idx, entry in enumerate(entries):
            vals = [
                entry.timestamp,
                entry.category,
                entry.sheet_name,
                entry.target,
                entry.action,
                entry.command_text,
            ]
            for col_idx, val in enumerate(vals):
                item = QTableWidgetItem(val)
                if col_idx == 0:
                    item.setData(Qt.ItemDataRole.UserRole, entry)
                self.table.setItem(row_idx, col_idx, item)

        total = self._store.count()
        self.summary_label.setText(
            f"{len(entries)} commande(s) affichée(s) — {total} conservée(s) au total."
        )
        if entries:
            self.table.selectRow(0)
        self._update_buttons_state()

    def _selected_entry(self) -> CommandHistoryEntry | None:
        row = self.table.currentRow()
        if 0 <= row < len(self._entries):
            return self._entries[row]
        return None

    def _update_buttons_state(self) -> None:
        entry = self._selected_entry()
        has_entry = entry is not None
        can_reapply = (
            entry is not None
            and bool(entry.command_text)
            and (
                entry.category in ("Formule", "Saisie")
                or entry.command_text.strip().startswith("=")
            )
        )
        self.btn_apply.setEnabled(can_reapply)
        self.btn_formula_bar.setEnabled(can_reapply)
        self.btn_copy.setEnabled(has_entry)

    def _apply_to_cell(self) -> None:
        entry = self._selected_entry()
        if entry is None or not entry.command_text:
            return
        if not (
            entry.category in ("Formule", "Saisie")
            or entry.command_text.strip().startswith("=")
        ):
            return
        self._chosen_action = ("apply", entry.command_text)
        self.accept()

    def _send_to_formula_bar(self) -> None:
        entry = self._selected_entry()
        if entry is None or not entry.command_text:
            return
        self._chosen_action = ("formula_bar", entry.command_text)
        self.accept()

    def _copy_selected(self) -> None:
        entry = self._selected_entry()
        if entry is None:
            return
        text = entry.command_text or f"{entry.action} ({entry.target})"
        QApplication.clipboard().setText(text)

    def _export_csv(self) -> None:
        if not self._entries:
            QMessageBox.information(
                self,
                "Historique vide",
                "Aucune commande affichée à exporter.",
            )
            return
        file_path, _ = QFileDialog.getSaveFileName(
            self,
            "Exporter l'historique des commandes",
            "historique_commandes.csv",
            "Fichier CSV (*.csv)",
        )
        if not file_path:
            return
        try:
            with open(file_path, "w", encoding="utf-8-sig", newline="") as handle:
                writer = csv.writer(handle, delimiter=";")
                writer.writerow(
                    [
                        "Date / Heure",
                        "Classeur",
                        "Feuille",
                        "Catégorie",
                        "Action",
                        "Cible",
                        "Commande / Valeur",
                        "Valeur précédente",
                    ]
                )
                for e in self._entries:
                    writer.writerow(
                        [
                            e.timestamp,
                            e.workbook_name,
                            e.sheet_name,
                            e.category,
                            e.action,
                            e.target,
                            e.command_text,
                            e.previous_text,
                        ]
                    )
        except OSError as exc:
            QMessageBox.critical(self, "Erreur d'export", str(exc))

    def _clear_history(self) -> None:
        if self._store.count() == 0:
            return
        reply = QMessageBox.question(
            self,
            "Vider l'historique des commandes",
            "Supprimer définitivement toutes les commandes conservées dans l'historique ?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return
        self._store.clear_all()
        self._refresh_table()

    def chosen_action(self) -> tuple[str, str] | None:
        return self._chosen_action




