"""Barre de formule interactive avec bouton fx, info-bulle de syntaxe et autocomplétion."""

from __future__ import annotations

import html
from typing import Any

from PySide6.QtCore import QEvent, QPoint, Qt, Signal
from PySide6.QtGui import QFont, QKeyEvent
from PySide6.QtWidgets import (
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from mini_excel.core.formula_engine import (
    FunctionDoc,
    FunctionRegistry,
    analyze_formula_cursor,
    create_default_registry,
)


def _format_signature_html(doc: FunctionDoc, arg_index: int) -> str:
    """Met en évidence le paramètre courant dans la signature d'une fonction."""
    sig = doc.signature
    open_idx = sig.find("(")
    close_idx = sig.rfind(")")
    if open_idx == -1 or close_idx <= open_idx:
        return f"<b>{html.escape(sig)}</b>"

    fn_head = html.escape(sig[: open_idx + 1])
    params_raw = sig[open_idx + 1 : close_idx]
    if not params_raw.strip():
        return f"<b>{html.escape(sig)}</b>"

    parts = [p.strip() for p in params_raw.split(";")]
    rendered_parts: list[str] = []
    for idx, part in enumerate(parts):
        escaped = html.escape(part)
        # Si la signature termine par '...', le dernier paramètre reste actif au-delà
        is_active = idx == arg_index or (idx == len(parts) - 1 and part == "..." and arg_index >= idx)
        if is_active:
            rendered_parts.append(
                f"<span style='color:#1d4ed8; font-weight:700; text-decoration:underline;'>{escaped}</span>"
            )
        else:
            rendered_parts.append(escaped)

    return f"<b>{fn_head}</b>" + "; ".join(rendered_parts) + "<b>)</b>"


class _FormulaLineEdit(QLineEdit):
    """Champ d'édition gérant Échap, Tab et navigation dans le popup de fonctions."""

    escapePressed = Signal()
    popupNavigate = Signal(int)
    popupAccept = Signal()

    def __init__(self, parent: Any = None) -> None:
        super().__init__(parent)
        self._popup_active = False
        self._popup_explicit_choice = False

    def set_popup_state(self, active: bool, explicit_choice: bool = False) -> None:
        self._popup_active = active
        self._popup_explicit_choice = explicit_choice

    def keyPressEvent(self, event: QKeyEvent) -> None:  # noqa: N802
        key = event.key()
        if self._popup_active:
            if key == Qt.Key.Key_Down:
                self.popupNavigate.emit(1)
                event.accept()
                return
            if key == Qt.Key.Key_Up:
                self.popupNavigate.emit(-1)
                event.accept()
                return
            if key == Qt.Key.Key_Tab or (
                key in (Qt.Key.Key_Return, Qt.Key.Key_Enter)
                and self._popup_explicit_choice
            ):
                self.popupAccept.emit()
                event.accept()
                return
            if key == Qt.Key.Key_Escape:
                self.set_popup_state(False, False)
                self.escapePressed.emit()
                event.accept()
                return

        if key == Qt.Key.Key_Escape:
            self.escapePressed.emit()
            event.accept()
            return
        super().keyPressEvent(event)


class FormulaBar(QWidget):
    """Barre affichant l'adresse, le bouton fx, la formule et l'aide syntaxique en direct."""

    commitRequested = Signal(str)
    cancelRequested = Signal()
    browseFunctionsRequested = Signal(str)
    formulaReferencesChanged = Signal(str)

    def __init__(
        self,
        parent: Any = None,
        registry: FunctionRegistry | None = None,
    ) -> None:
        super().__init__(parent)
        self._original_text = ""
        self._registry = registry or create_default_registry()
        self._token_start = 0

        root_layout = QVBoxLayout(self)
        root_layout.setContentsMargins(6, 4, 6, 4)
        root_layout.setSpacing(3)

        top_row = QHBoxLayout()
        top_row.setContentsMargins(0, 0, 0, 0)
        top_row.setSpacing(6)

        self.cell_ref_box = QLineEdit("A1")
        self.cell_ref_box.setReadOnly(True)
        self.cell_ref_box.setFixedWidth(78)
        self.cell_ref_box.setAlignment(Qt.AlignmentFlag.AlignCenter)
        ref_font = QFont(self.cell_ref_box.font())
        ref_font.setBold(True)
        self.cell_ref_box.setFont(ref_font)
        self.cell_ref_box.setToolTip("Référence de la cellule active")

        self.fx_button = QToolButton(self)
        self.fx_button.setText("fx")
        fx_font = QFont(self.fx_button.font())
        fx_font.setItalic(True)
        fx_font.setBold(True)
        self.fx_button.setFont(fx_font)
        self.fx_button.setCursor(Qt.CursorShape.PointingHandCursor)
        self.fx_button.setToolTip("Parcourir toutes les fonctions et leur syntaxe (Maj+F3)")
        self.fx_button.setStyleSheet(
            """
            QToolButton {
                color: #1e3a8a;
                background-color: #e2e8f0;
                border: 1px solid #cbd5e1;
                border-radius: 4px;
                padding: 2px 9px;
            }
            QToolButton:hover {
                background-color: #dbeafe;
                border-color: #60a5fa;
            }
            QToolButton:pressed {
                background-color: #bfdbfe;
            }
            """
        )
        self.fx_button.clicked.connect(self._on_fx_clicked)

        self.formula_input = _FormulaLineEdit(self)
        self.formula_input.setToolTip(
            "Saisissez une valeur ou une formule commençant par = ; Entrée valide, Échap annule."
        )
        self.formula_input.setPlaceholderText(
            "Saisissez une valeur ou une formule (=SOMME(B2:B10) — cliquez sur fx pour l'aide)"
        )
        self.formula_input.returnPressed.connect(self._on_return_pressed)
        self.formula_input.escapePressed.connect(self._on_escape_pressed)
        self.formula_input.textEdited.connect(self._on_text_or_cursor_changed)
        self.formula_input.cursorPositionChanged.connect(
            lambda _old, _new: self._on_text_or_cursor_changed()
        )
        self.formula_input.popupNavigate.connect(self._move_popup_selection)
        self.formula_input.popupAccept.connect(self._accept_popup_selection)
        self.formula_input.installEventFilter(self)

        top_row.addWidget(self.cell_ref_box)
        top_row.addWidget(self.fx_button)
        top_row.addWidget(self.formula_input, stretch=1)
        root_layout.addLayout(top_row)

        # Bandeau d'aide contextuelle en direct sous la barre de formule
        self.hint_label = QLabel("")
        self.hint_label.setWordWrap(True)
        self.hint_label.setVisible(False)
        self.hint_label.setStyleSheet(
            """
            QLabel {
                background-color: #f8fafc;
                border: 1px solid #cbd5e1;
                border-left: 3px solid #2563eb;
                border-radius: 3px;
                padding: 3px 8px;
                color: #334155;
                font-size: 12px;
            }
            """
        )
        root_layout.addWidget(self.hint_label)

        # Popup d'autocomplétion des fonctions (sans voler le focus de saisie)
        self._completion_popup = QListWidget(self)
        self._completion_popup.setToolTip(
            "Cliquez sur une fonction pour l'insérer dans votre formule."
        )
        self._completion_popup.setWindowFlags(
            Qt.WindowType.ToolTip | Qt.WindowType.FramelessWindowHint
        )
        self._completion_popup.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self._completion_popup.setStyleSheet(
            """
            QListWidget {
                background-color: #ffffff;
                border: 1px solid #94a3b8;
                font-size: 12px;
            }
            QListWidget::item {
                padding: 4px 8px;
            }
            QListWidget::item:selected {
                background-color: #dbeafe;
                color: #0f172a;
            }
            """
        )
        self._completion_popup.itemClicked.connect(self._on_popup_item_clicked)

    def set_registry(self, registry: FunctionRegistry) -> None:
        """Associe le registre de fonctions utilisé pour l'aide et l'autocomplétion."""
        self._registry = registry

    def set_cell_info(self, ref: str, raw_text: str) -> None:
        """Met à jour l'adresse et le texte affiché dans la barre de formule."""
        self.cell_ref_box.setText(ref)
        self._original_text = raw_text
        self.formula_input.setText(raw_text)
        self._hide_popup()
        self._update_syntax_hint()

    def insert_function_call(self, func_name: str) -> None:
        """Insère `NOM(` dans la barre de formule et place le curseur entre les parenthèses."""
        current = self.formula_input.text()
        if not current.startswith("="):
            new_text = f"={func_name}("
            self.formula_input.setText(new_text)
            self.formula_input.setFocus()
            self.formula_input.setCursorPosition(len(new_text))
        else:
            pos = self.formula_input.cursorPosition()
            info = analyze_formula_cursor(current, pos, self._registry)
            start = info["token_start"] if info["prefix"] else pos
            prefix_part = current[:start]
            suffix_part = current[pos:]
            inserted = f"{func_name}("
            new_text = prefix_part + inserted + suffix_part
            self.formula_input.setText(new_text)
            self.formula_input.setFocus()
            self.formula_input.setCursorPosition(len(prefix_part) + len(inserted))
        self._hide_popup()
        self._update_syntax_hint()

    def insert_example(self, example_formula: str) -> None:
        """Remplit la barre de formule avec un exemple prêt à adapter."""
        self.formula_input.setText(example_formula)
        self.formula_input.setFocus()
        self.formula_input.selectAll()
        self._hide_popup()
        self._update_syntax_hint()

    def eventFilter(self, watched: Any, event: QEvent) -> bool:  # noqa: N802
        if watched is self.formula_input:
            if event.type() == QEvent.Type.FocusIn:
                self._update_syntax_hint()
            elif event.type() == QEvent.Type.FocusOut:
                self._hide_popup()
                if not self.formula_input.text().startswith("="):
                    self.hint_label.setVisible(False)
                    self.formulaReferencesChanged.emit("")
        return super().eventFilter(watched, event)

    def _on_fx_clicked(self) -> None:
        info = analyze_formula_cursor(
            self.formula_input.text(),
            self.formula_input.cursorPosition(),
            self._registry,
        )
        initial = info["prefix"] or (
            info["active_doc"].name if info["active_doc"] is not None else ""
        )
        self.browseFunctionsRequested.emit(initial)

    def _on_text_or_cursor_changed(self) -> None:
        self._update_syntax_hint(show_popup=self.formula_input.hasFocus())

    def _update_syntax_hint(self, *, show_popup: bool = False) -> None:
        text = self.formula_input.text()
        pos = self.formula_input.cursorPosition()
        info = analyze_formula_cursor(text, pos, self._registry)
        self.formulaReferencesChanged.emit(text if info["is_formula"] else "")

        if not info["is_formula"]:
            self.hint_label.setVisible(False)
            self._hide_popup()
            return

        active_doc: FunctionDoc | None = info["active_doc"]
        suggestions: list[FunctionDoc] = info["suggestions"]
        arg_idx: int = info["arg_index"]

        if active_doc is not None:
            sig_html = _format_signature_html(active_doc, arg_idx)
            summary = html.escape(active_doc.summary)
            ex = html.escape(active_doc.example)
            self.hint_label.setText(
                f"{sig_html} — {summary} "
                f"<span style='color:#047857;'>(Ex : <code>{ex}</code>)</span>"
            )
            self.hint_label.setVisible(True)
        elif suggestions:
            if info["prefix"]:
                preview = ", ".join(html.escape(d.name) for d in suggestions[:5])
                self.hint_label.setText(
                    f"Fonctions correspondantes : <b>{preview}</b> "
                    "— Appuyez sur <b>Tab</b> pour compléter ou cliquez sur <b>fx</b>."
                )
            else:
                self.hint_label.setText(
                    "Tapez le nom d'une fonction (ex : <b>SOMME</b>, <b>SI</b>, <b>MOYENNE</b>) "
                    "ou cliquez sur <b>fx</b> pour parcourir toutes les fonctions."
                )
            self.hint_label.setVisible(True)
        else:
            self.hint_label.setText(
                "Astuce formule : séparez les arguments par <b>;</b> et les plages par <b>:</b> "
                "(cliquez sur <b>fx</b> pour l'aide complète)."
            )
            self.hint_label.setVisible(self.formula_input.hasFocus())

        if show_popup and info["mode"] == "prefix" and suggestions:
            self._token_start = int(info["token_start"])
            self._show_popup(suggestions)
        else:
            self._hide_popup()

    def _show_popup(self, suggestions: list[FunctionDoc]) -> None:
        self._completion_popup.clear()
        for doc in suggestions:
            item = QListWidgetItem(f"{doc.name}  —  {doc.signature}")
            item.setData(Qt.ItemDataRole.UserRole, doc.name)
            self._completion_popup.addItem(item)

        self._completion_popup.setCurrentRow(0)
        row_h = max(24, self._completion_popup.sizeHintForRow(0))
        visible_rows = min(len(suggestions), 7)
        popup_h = visible_rows * row_h + 6
        popup_w = max(360, min(560, self.formula_input.width()))

        top_left = self.formula_input.mapToGlobal(QPoint(0, self.formula_input.height()))
        self._completion_popup.setGeometry(top_left.x(), top_left.y(), popup_w, popup_h)
        self._completion_popup.show()
        self.formula_input.set_popup_state(True, explicit_choice=False)

    def _hide_popup(self) -> None:
        if self._completion_popup.isVisible():
            self._completion_popup.hide()
        self.formula_input.set_popup_state(False, explicit_choice=False)

    def _move_popup_selection(self, delta: int) -> None:
        count = self._completion_popup.count()
        if count == 0:
            return
        cur = self._completion_popup.currentRow()
        nxt = (cur + delta) % count
        self._completion_popup.setCurrentRow(nxt)
        self.formula_input.set_popup_state(True, explicit_choice=True)

    def _on_popup_item_clicked(self, item: QListWidgetItem) -> None:
        fn_name = str(item.data(Qt.ItemDataRole.UserRole))
        self._apply_completion(fn_name)

    def _accept_popup_selection(self) -> None:
        item = self._completion_popup.currentItem()
        if item is None:
            return
        fn_name = str(item.data(Qt.ItemDataRole.UserRole))
        self._apply_completion(fn_name)

    def _apply_completion(self, fn_name: str) -> None:
        text = self.formula_input.text()
        pos = self.formula_input.cursorPosition()
        start = max(1, min(self._token_start, pos))
        inserted = f"{fn_name}("
        new_text = text[:start] + inserted + text[pos:]
        self.formula_input.setText(new_text)
        self.formula_input.setFocus()
        self.formula_input.setCursorPosition(start + len(inserted))
        self._hide_popup()
        self._update_syntax_hint()

    def _on_return_pressed(self) -> None:
        self._hide_popup()
        text = self.formula_input.text()
        self._original_text = text
        self.commitRequested.emit(text)

    def _on_escape_pressed(self) -> None:
        self._hide_popup()
        self.formula_input.setText(self._original_text)
        self._update_syntax_hint()
        self.cancelRequested.emit()
