"""Boîtes de dialogue de mise en forme des cellules pour Mini-Excel."""

from __future__ import annotations

from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import (
    QCheckBox,
    QColorDialog,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFontComboBox,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QSpinBox,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from mini_excel.core.cell import CellScalar
from mini_excel.core.style import BUILTIN_NUMBER_FORMATS, CellStyle, format_cell_value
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
        if style.font_family:
            self.font_combo.setCurrentFont(QFont(style.font_family))
        self.use_custom_font = QCheckBox("Personnaliser la police")
        self.use_custom_font.setChecked(style.font_family is not None)
        self.font_combo.setEnabled(style.font_family is not None)
        self.use_custom_font.toggled.connect(self.font_combo.setEnabled)

        font_row = QHBoxLayout()
        font_row.addWidget(self.use_custom_font)
        font_row.addWidget(self.font_combo, stretch=1)
        layout.addRow("Police :", font_row)

        self.size_spin = QSpinBox()
        self.size_spin.setRange(6, 72)
        self.size_spin.setValue(style.font_size or 10)
        self.use_custom_size = QCheckBox("Personnaliser la taille")
        self.use_custom_size.setChecked(style.font_size is not None)
        self.size_spin.setEnabled(style.font_size is not None)
        self.use_custom_size.toggled.connect(self.size_spin.setEnabled)

        size_row = QHBoxLayout()
        size_row.addWidget(self.use_custom_size)
        size_row.addWidget(self.size_spin)
        layout.addRow("Taille :", size_row)

        effects_row = QHBoxLayout()
        self.bold_check = QCheckBox("Gras")
        self.bold_check.setChecked(style.bold)
        self.italic_check = QCheckBox("Italique")
        self.italic_check.setChecked(style.italic)
        self.underline_check = QCheckBox("Souligné")
        self.underline_check.setChecked(style.underline)
        effects_row.addWidget(self.bold_check)
        effects_row.addWidget(self.italic_check)
        effects_row.addWidget(self.underline_check)
        layout.addRow("Style :", effects_row)

        # Couleur du texte
        self.text_color_btn = QPushButton("Choisir...")
        self.text_color_btn.clicked.connect(self._pick_text_color)
        self.text_color_clear = QPushButton("Défaut")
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
        self.bg_color_btn.clicked.connect(self._pick_bg_color)
        self.bg_color_clear = QPushButton("Aucune")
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
        self.h_align_combo.addItem("Automatique (selon type)", None)
        self.h_align_combo.addItem("Gauche", "left")
        self.h_align_combo.addItem("Centré", "center")
        self.h_align_combo.addItem("Droite", "right")
        idx_h = self.h_align_combo.findData(style.h_align)
        self.h_align_combo.setCurrentIndex(max(0, idx_h))
        layout.addRow("Alignement horizontal :", self.h_align_combo)

        self.v_align_combo = QComboBox()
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
        self.border_bottom = QCheckBox("Bas")
        self.border_left = QCheckBox("Gauche")
        self.border_right = QCheckBox("Droite")

        self.border_top.setChecked("top" in style.borders)
        self.border_bottom.setChecked("bottom" in style.borders)
        self.border_left.setChecked("left" in style.borders)
        self.border_right.setChecked("right" in style.borders)

        for cb in (self.border_top, self.border_bottom, self.border_left, self.border_right):
            sides_layout.addWidget(cb)
        layout.addWidget(sides_group)

        opts = QFormLayout()
        self.border_style_combo = QComboBox()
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
        for code, label in BUILTIN_NUMBER_FORMATS:
            self.fmt_combo.addItem(label, code)
        self.fmt_combo.addItem("Personnalisé...", "__custom__")

        self.custom_fmt_edit = QLineEdit()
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
        if not is_export:
            self.sep_combo.addItem("Détection automatique", "auto")
        self.sep_combo.addItem("Point-virgule (;)", ";")
        self.sep_combo.addItem("Virgule (,)", ",")
        self.sep_combo.addItem("Tabulation (Tab)", "\t")
        layout.addRow("Séparateur :", self.sep_combo)

        self.enc_combo = QComboBox()
        if not is_export:
            self.enc_combo.addItem("Détection automatique", "auto")
        self.enc_combo.addItem("UTF-8 avec BOM (recommandé Excel)", "utf-8-sig")
        self.enc_combo.addItem("UTF-8", "utf-8")
        self.enc_combo.addItem("Windows-1252 (cp1252)", "cp1252")
        self.enc_combo.addItem("ISO-8859-1 (latin-1)", "latin-1")
        layout.addRow("Encodage :", self.enc_combo)

        self.export_formulas_chk = QCheckBox("Exporter les formules brutes (=...)")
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
        self.orientation_combo.addItem("Portrait", False)
        self.orientation_combo.addItem("Paysage", True)
        self.orientation_combo.setCurrentIndex(1 if opts.landscape else 0)
        layout.addRow("Orientation :", self.orientation_combo)

        self.margin_top = QDoubleSpinBox()
        self.margin_bottom = QDoubleSpinBox()
        self.margin_left = QDoubleSpinBox()
        self.margin_right = QDoubleSpinBox()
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
        self.fit_width_chk.setChecked(opts.fit_to_page_width)
        layout.addRow("", self.fit_width_chk)

        self.gridlines_chk = QCheckBox("Afficher le quadrillage")
        self.gridlines_chk.setChecked(opts.show_gridlines)
        layout.addRow("", self.gridlines_chk)

        self.headers_chk = QCheckBox("Afficher les en-têtes (A, B... / 1, 2...)")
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

