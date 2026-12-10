"""Barre de formule affichant la référence et le contenu brut de la cellule active."""

from __future__ import annotations

from typing import Any

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QFont, QKeyEvent
from PySide6.QtWidgets import QHBoxLayout, QLabel, QLineEdit, QWidget


class _FormulaLineEdit(QLineEdit):
    """Champ d'édition gérant la touche Échap pour annuler la saisie."""

    escapePressed = Signal()

    def keyPressEvent(self, event: QKeyEvent) -> None:  # noqa: N802
        if event.key() == Qt.Key.Key_Escape:
            self.escapePressed.emit()
            event.accept()
            return
        super().keyPressEvent(event)


class FormulaBar(QWidget):
    """Barre affichant l'adresse de la cellule sélectionnée et sa valeur/formule."""

    commitRequested = Signal(str)
    cancelRequested = Signal()

    def __init__(self, parent: Any = None) -> None:
        super().__init__(parent)
        self._original_text = ""

        layout = QHBoxLayout(self)
        layout.setContentsMargins(6, 4, 6, 4)
        layout.setSpacing(6)

        self.cell_ref_box = QLineEdit("A1")
        self.cell_ref_box.setReadOnly(True)
        self.cell_ref_box.setFixedWidth(78)
        self.cell_ref_box.setAlignment(Qt.AlignmentFlag.AlignCenter)
        ref_font = QFont(self.cell_ref_box.font())
        ref_font.setBold(True)
        self.cell_ref_box.setFont(ref_font)
        self.cell_ref_box.setToolTip("Référence de la cellule active")

        fx_label = QLabel("fx")
        fx_font = QFont(fx_label.font())
        fx_font.setItalic(True)
        fx_font.setBold(True)
        fx_label.setFont(fx_font)
        fx_label.setStyleSheet("color: #4b5563; padding: 0 4px;")

        self.formula_input = _FormulaLineEdit()
        self.formula_input.setPlaceholderText("Saisissez une valeur ou une formule (=...)")
        self.formula_input.returnPressed.connect(self._on_return_pressed)
        self.formula_input.escapePressed.connect(self._on_escape_pressed)

        layout.addWidget(self.cell_ref_box)
        layout.addWidget(fx_label)
        layout.addWidget(self.formula_input, stretch=1)

    def set_cell_info(self, ref: str, raw_text: str) -> None:
        """Met à jour l'adresse et le texte affiché dans la barre de formule."""
        self.cell_ref_box.setText(ref)
        self._original_text = raw_text
        if not self.formula_input.hasFocus():
            self.formula_input.setText(raw_text)
        else:
            self.formula_input.setText(raw_text)

    def _on_return_pressed(self) -> None:
        text = self.formula_input.text()
        self._original_text = text
        self.commitRequested.emit(text)

    def _on_escape_pressed(self) -> None:
        self.formula_input.setText(self._original_text)
        self.cancelRequested.emit()
