"""Boîtes de dialogue de gestion, d'enregistrement et d'édition des macros."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QColorDialog,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSpinBox,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from mini_excel.core.command_log import CommandHistoryEntry, CommandHistoryStore
from mini_excel.core.macro_runner import parse_range_ref
from mini_excel.core.macros import (
    MACRO_STEP_TYPES,
    MAX_MACRO_REPEAT,
    MacroDefinition,
    MacroError,
    MacroStep,
    PersonalMacroLibrary,
    export_macro_to_json,
    import_macro_from_json,
)
from mini_excel.core.workbook import Workbook, col_index_to_letter, letter_to_col_index

_SHORTCUT_PRESETS: tuple[str, ...] = (
    "",
    "Ctrl+Shift+1",
    "Ctrl+Shift+2",
    "Ctrl+Shift+3",
    "Ctrl+Shift+4",
    "Ctrl+Shift+5",
    "Ctrl+Shift+6",
    "Ctrl+Shift+7",
    "Ctrl+Shift+8",
    "Ctrl+Shift+9",
)


class RecordMacroDialog(QDialog):
    """Dialogue de configuration avant le démarrage de l'enregistrement d'une macro."""

    def __init__(self, suggested_name: str = "Macro_1", parent: Any = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Enregistrer une macro")
        self.resize(450, 250)

        layout = QVBoxLayout(self)
        form = QFormLayout()

        self.name_edit = QLineEdit(suggested_name)
        self.name_edit.setToolTip(
            "Saisissez un nom clair pour retrouver facilement votre macro dans la liste."
        )
        self.name_edit.selectAll()
        form.addRow("Nom de la macro :", self.name_edit)

        self.shortcut_combo = QComboBox()
        self.shortcut_combo.setToolTip(
            "Choisissez un raccourci clavier pour lancer la macro, ou laissez « (Aucun) »."
        )
        self.shortcut_combo.setEditable(True)
        for sc in _SHORTCUT_PRESETS:
            self.shortcut_combo.addItem(sc or "(Aucun)", sc)
        form.addRow("Raccourci clavier :", self.shortcut_combo)

        self.scope_combo = QComboBox()
        self.scope_combo.setToolTip(
            "Choisissez si la macro est enregistrée dans ce classeur ou dans votre bibliothèque personnelle."
        )
        self.scope_combo.addItem("Classeur actif (.mxl)", "workbook")
        self.scope_combo.addItem("Bibliothèque personnelle (tous les classeurs)", "global")
        form.addRow("Enregistrer dans :", self.scope_combo)

        self.relative_chk = QCheckBox(
            "Utiliser les références relatives (déplacement par rapport à la cellule active)"
        )
        self.relative_chk.setToolTip(
            "Cochez pour enregistrer les déplacements par rapport à la cellule active, et non en adresses fixes."
        )
        form.addRow("", self.relative_chk)

        self.desc_edit = QLineEdit()
        self.desc_edit.setToolTip(
            "Décrivez brièvement ce que fait la macro ; cette description est optionnelle."
        )
        self.desc_edit.setPlaceholderText("Description optionnelle de la tâche automatisée...")
        form.addRow("Description :", self.desc_edit)

        layout.addLayout(form)

        note = QLabel(
            "Toutes vos saisies, formules, mises en forme, insertions et tris seront enregistrés "
            "jusqu'au clic sur « Arrêter l'enregistrement »."
        )
        note.setWordWrap(True)
        note.setStyleSheet("color: #475569; font-size: 11px;")
        layout.addWidget(note)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        buttons.button(QDialogButtonBox.StandardButton.Ok).setText("Démarrer l'enregistrement")
        buttons.accepted.connect(self._validate_accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _validate_accept(self) -> None:
        if not self.name_edit.text().strip():
            QMessageBox.warning(self, "Nom requis", "Veuillez saisir un nom pour la macro.")
            self.name_edit.setFocus()
            return
        self.accept()

    def record_params(self) -> tuple[str, str, str, str, bool]:
        sc = self.shortcut_combo.currentData()
        if sc is None:
            sc_text = self.shortcut_combo.currentText().strip()
            shortcut = "" if sc_text == "(Aucun)" else sc_text
        else:
            shortcut = str(sc).strip()
        return (
            self.name_edit.text().strip(),
            self.desc_edit.text().strip(),
            shortcut,
            str(self.scope_combo.currentData()),
            self.relative_chk.isChecked(),
        )


class MacroStepDialog(QDialog):
    """Dialogue d'ajout ou de modification d'une étape de macro."""

    def __init__(self, step: MacroStep | None = None, parent: Any = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Étape de macro" if step is None else "Modifier l'étape")
        self.resize(520, 420)
        self._step = step.clone() if step is not None else MacroStep("set_cell", {"target": "SELECTION", "value": ""})
        self._text_color: str | None = self._step.params.get("text_color")
        self._bg_color: str | None = self._step.params.get("bg_color")

        layout = QVBoxLayout(self)

        top_form = QFormLayout()
        self.kind_combo = QComboBox()
        self.kind_combo.setToolTip(
            "Choisissez l'action que cette étape réalisera sur la feuille de calcul."
        )
        for kind_code, label in MACRO_STEP_TYPES:
            self.kind_combo.addItem(label, kind_code)
        idx = self.kind_combo.findData(self._step.kind)
        if idx >= 0:
            self.kind_combo.setCurrentIndex(idx)
        self.kind_combo.currentIndexChanged.connect(self._sync_kind_page)
        top_form.addRow("Action :", self.kind_combo)

        self.enabled_chk = QCheckBox("Étape active lors de l'exécution")
        self.enabled_chk.setToolTip(
            "Décochez pour conserver l'étape dans la macro sans l'exécuter."
        )
        self.enabled_chk.setChecked(self._step.enabled)
        top_form.addRow("", self.enabled_chk)
        layout.addLayout(top_form)

        # Zone cible commune pour la majorité des étapes
        self.target_group = QGroupBox("Cellule ou plage cible")
        target_form = QFormLayout(self.target_group)

        tgt_row = QHBoxLayout()
        self.target_edit = QLineEdit(str(self._step.params.get("target", "SELECTION") or "SELECTION"))
        self.target_edit.setToolTip(
            "Indiquez la cellule ou plage concernée : SELECTION, B2 ou A1:D10."
        )
        self.target_edit.setPlaceholderText("SELECTION, B2 ou A1:D10")
        btn_sel = QPushButton("Sélection active")
        btn_sel.setToolTip(
            "Remplit la cible avec la sélection active de la feuille."
        )
        btn_sel.clicked.connect(lambda: self.target_edit.setText("SELECTION"))
        tgt_row.addWidget(self.target_edit, stretch=1)
        tgt_row.addWidget(btn_sel)
        target_form.addRow("Cible :", tgt_row)

        self.relative_chk = QCheckBox("Coordonnées relatives au curseur courant")
        self.relative_chk.setToolTip(
            "Cochez pour viser une cellule décalée par rapport à la cellule active au moment de l'exécution."
        )
        self.relative_chk.setChecked(bool(self._step.params.get("relative", False)))
        self.relative_chk.toggled.connect(self._toggle_relative_fields)
        target_form.addRow("", self.relative_chk)

        offset_row = QHBoxLayout()
        self.row_offset_spin = QSpinBox()
        self.row_offset_spin.setToolTip(
            "Décalage vertical par rapport à la cellule active ; négatif pour remonter."
        )
        self.row_offset_spin.setRange(-500, 500)
        self.row_offset_spin.setValue(int(self._step.params.get("row_offset", 0)))
        self.col_offset_spin = QSpinBox()
        self.col_offset_spin.setToolTip(
            "Décalage horizontal par rapport à la cellule active ; négatif vers la gauche."
        )
        self.col_offset_spin.setRange(-200, 200)
        self.col_offset_spin.setValue(int(self._step.params.get("col_offset", 0)))
        offset_row.addWidget(QLabel("Δ ligne :"))
        offset_row.addWidget(self.row_offset_spin)
        offset_row.addWidget(QLabel("Δ colonne :"))
        offset_row.addWidget(self.col_offset_spin)
        target_form.addRow("Décalage :", offset_row)
        layout.addWidget(self.target_group)

        # Paramètres spécifiques par type d'étape
        self.stack = QStackedWidget()
        self._page_map: dict[str, int] = {}
        self._build_pages()
        layout.addWidget(self.stack, stretch=1)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        buttons.accepted.connect(self._validate_accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

        self._toggle_relative_fields(self.relative_chk.isChecked())
        self._sync_kind_page()

    def _build_pages(self) -> None:
        p = self._step.params

        # 0: set_cell
        pg_set = QWidget()
        f_set = QFormLayout(pg_set)
        self.value_edit = QLineEdit(str(p.get("value", "")))
        self.value_edit.setToolTip(
            "Valeur, texte ou formule à placer dans la cellule cible, par exemple =SOMME(A1:A10)."
        )
        self.value_edit.setPlaceholderText("Valeur, texte ou formule (=SOMME(A1:A10))")
        f_set.addRow("Valeur / Formule :", self.value_edit)
        self._page_map["set_cell"] = self.stack.addWidget(pg_set)

        # 1: vide / aucune option additionnelle
        pg_empty = QWidget()
        f_empty = QFormLayout(pg_empty)
        f_empty.addRow(QLabel("Cette action s'applique directement sur la cible ci-dessus."))
        idx_empty = self.stack.addWidget(pg_empty)
        for k in ("clear_range", "clear_formatting", "merge_cells", "unmerge_cells", "move_cursor", "clear_filters"):
            self._page_map[k] = idx_empty

        # 2: autofill
        pg_auto = QWidget()
        f_auto = QFormLayout(pg_auto)
        self.auto_source_edit = QLineEdit(str(p.get("source", "SELECTION")))
        self.auto_source_edit.setToolTip(
            "Plage contenant les données à recopier, par exemple A1:A10."
        )
        self.auto_rows_down_spin = QSpinBox()
        self.auto_rows_down_spin.setToolTip(
            "Nombre de lignes à remplir vers le bas ; laissez 0 pour recopier sur la plage cible."
        )
        self.auto_rows_down_spin.setRange(0, 1000)
        self.auto_rows_down_spin.setValue(int(p.get("rows_down", 0)))
        self.auto_rows_down_spin.setSpecialValueText("Utiliser plage cible")
        self.auto_copy_only_chk = QCheckBox("Recopier sans incrémenter (+0)")
        self.auto_copy_only_chk.setToolTip(
            "Cochez pour recopier les valeurs à l'identique, sans les incrémenter."
        )
        self.auto_copy_only_chk.setChecked(bool(p.get("copy_only", False)))
        f_auto.addRow("Plage source :", self.auto_source_edit)
        f_auto.addRow("Lignes vers le bas :", self.auto_rows_down_spin)
        f_auto.addRow("", self.auto_copy_only_chk)
        self._page_map["autofill"] = self.stack.addWidget(pg_auto)

        # 3: apply_style
        pg_style = QWidget()
        f_style = QFormLayout(pg_style)
        style_flags = QHBoxLayout()
        self.chk_bold = QCheckBox("Gras")
        self.chk_bold.setToolTip(
            "Cochez pour afficher le texte des cellules cibles en gras."
        )
        self.chk_bold.setChecked(bool(p.get("bold", False)))
        self.chk_italic = QCheckBox("Italique")
        self.chk_italic.setToolTip(
            "Cochez pour afficher le texte des cellules cibles en italique."
        )
        self.chk_italic.setChecked(bool(p.get("italic", False)))
        self.chk_underline = QCheckBox("Souligné")
        self.chk_underline.setToolTip(
            "Cochez pour souligner le texte des cellules cibles."
        )
        self.chk_underline.setChecked(bool(p.get("underline", False)))
        style_flags.addWidget(self.chk_bold)
        style_flags.addWidget(self.chk_italic)
        style_flags.addWidget(self.chk_underline)
        f_style.addRow("Attributs :", style_flags)

        self.h_align_combo = QComboBox()
        self.h_align_combo.setToolTip(
            "Choisissez l'alignement horizontal du texte, ou laissez « (Inchangé) »."
        )
        for code, lbl in (("", "(Inchangé)"), ("left", "Gauche"), ("center", "Centré"), ("right", "Droite")):
            self.h_align_combo.addItem(lbl, code)
        h_idx = self.h_align_combo.findData(str(p.get("h_align") or ""))
        if h_idx >= 0:
            self.h_align_combo.setCurrentIndex(h_idx)
        f_style.addRow("Alignement :", self.h_align_combo)

        colors_row = QHBoxLayout()
        self.btn_tc = QPushButton(f"Texte ({self._text_color or 'auto'})")
        self.btn_tc.setToolTip(
            "Ouvre une palette pour choisir la couleur du texte des cellules cibles."
        )
        self.btn_tc.clicked.connect(self._pick_tc)
        self.btn_bg = QPushButton(f"Fond ({self._bg_color or 'auto'})")
        self.btn_bg.setToolTip(
            "Ouvre une palette pour choisir la couleur de fond des cellules cibles."
        )
        self.btn_bg.clicked.connect(self._pick_bg)
        btn_reset_col = QPushButton("Réinit.")
        btn_reset_col.setToolTip(
            "Réinitialise les couleurs du texte et du fond (valeur automatique)."
        )
        btn_reset_col.clicked.connect(self._reset_colors)
        colors_row.addWidget(self.btn_tc)
        colors_row.addWidget(self.btn_bg)
        colors_row.addWidget(btn_reset_col)
        f_style.addRow("Couleurs :", colors_row)
        self._page_map["apply_style"] = self.stack.addWidget(pg_style)

        # 4: apply_number_format
        pg_num = QWidget()
        f_num = QFormLayout(pg_num)
        self.num_fmt_combo = QComboBox()
        self.num_fmt_combo.setToolTip(
            "Choisissez le format d'affichage des cellules : nombre, monnaie, pourcentage ou date."
        )
        self.num_fmt_combo.setEditable(True)
        for code, lbl in (
            ("", "Standard"),
            ("number_2", "Nombre (1 234,56)"),
            ("currency_eur", "Monétaire (€)"),
            ("percent_2", "Pourcentage (%)"),
            ("date_fr", "Date (JJ/MM/AAAA)"),
        ):
            self.num_fmt_combo.addItem(lbl, code)
        cur_fmt = str(p.get("number_format") or "")
        n_idx = self.num_fmt_combo.findData(cur_fmt)
        if n_idx >= 0:
            self.num_fmt_combo.setCurrentIndex(n_idx)
        elif cur_fmt:
            self.num_fmt_combo.setCurrentText(cur_fmt)
        f_num.addRow("Format :", self.num_fmt_combo)
        self._page_map["apply_number_format"] = self.stack.addWidget(pg_num)

        # 5: apply_border
        pg_brd = QWidget()
        f_brd = QFormLayout(pg_brd)
        self.border_combo = QComboBox()
        self.border_combo.setToolTip(
            "Choisissez le style de bordure à appliquer à la plage cible."
        )
        for code, lbl in (
            ("all", "Toutes les bordures"),
            ("outline", "Contour extérieur"),
            ("bottom", "Bordure inférieure"),
            ("none", "Aucune bordure"),
        ):
            self.border_combo.addItem(lbl, code)
        b_idx = self.border_combo.findData(str(p.get("preset", "all")))
        if b_idx >= 0:
            self.border_combo.setCurrentIndex(b_idx)
        f_brd.addRow("Préréglage :", self.border_combo)
        self._page_map["apply_border"] = self.stack.addWidget(pg_brd)

        # 6: insert/delete row/col
        pg_idx = QWidget()
        f_idx = QFormLayout(pg_idx)
        self.rc_index_spin = QSpinBox()
        self.rc_index_spin.setToolTip(
            "Position de la ligne ou colonne concernée ; 1 correspond à la première."
        )
        self.rc_index_spin.setRange(1, 10000)
        self.rc_index_spin.setValue(int(p.get("index", 0)) + 1)
        f_idx.addRow("Position (1-indexée) :", self.rc_index_spin)
        idx_rc = self.stack.addWidget(pg_idx)
        for k in ("insert_row", "delete_row", "insert_col", "delete_col"):
            self._page_map[k] = idx_rc

        # 7: sheet operations
        pg_sheet = QWidget()
        f_sheet = QFormLayout(pg_sheet)
        self.sheet_name_edit = QLineEdit(str(p.get("name", "")))
        self.sheet_name_edit.setToolTip(
            "Nom de la feuille à ajouter, sélectionner ou renommer, selon l'action choisie."
        )
        self.sheet_name_edit.setPlaceholderText("Nom de la feuille (optionnel pour ajouter)")
        f_sheet.addRow("Nom de feuille :", self.sheet_name_edit)
        idx_sheet = self.stack.addWidget(pg_sheet)
        for k in ("add_sheet", "select_sheet", "rename_sheet"):
            self._page_map[k] = idx_sheet

        # 8: sort
        pg_sort = QWidget()
        f_sort = QFormLayout(pg_sort)
        self.sort_col_edit = QLineEdit(col_index_to_letter(int(p.get("key_col", 0))))
        self.sort_col_edit.setToolTip(
            "Lettre de la colonne servant de clé de tri, par exemple A ou B."
        )
        self.sort_asc_chk = QCheckBox("Tri croissant (A → Z)")
        self.sort_asc_chk.setToolTip(
            "Cochez pour trier de A à Z ; décochez pour trier de Z à A."
        )
        self.sort_asc_chk.setChecked(bool(p.get("ascending", True)))
        self.sort_start_spin = QSpinBox()
        self.sort_start_spin.setToolTip(
            "Première ligne prise en compte par le tri ; les lignes au-dessus ne bougent pas."
        )
        self.sort_start_spin.setRange(1, 10000)
        self.sort_start_spin.setValue(int(p.get("start_row", 1)) + 1)
        f_sort.addRow("Colonne clé (A, B...) :", self.sort_col_edit)
        f_sort.addRow("Première ligne triée :", self.sort_start_spin)
        f_sort.addRow("", self.sort_asc_chk)
        self._page_map["sort"] = self.stack.addWidget(pg_sort)

        # 9: remove_duplicates
        pg_dup = QWidget()
        f_dup = QFormLayout(pg_dup)
        cols_str = ", ".join(col_index_to_letter(int(c)) for c in p.get("key_cols", [0]))
        self.dup_cols_edit = QLineEdit(cols_str)
        self.dup_cols_edit.setToolTip(
            "Colonnes servant à détecter les doublons, séparées par des virgules (ex. A, B)."
        )
        self.dup_start_spin = QSpinBox()
        self.dup_start_spin.setToolTip(
            "Première ligne analysée pour la suppression des doublons."
        )
        self.dup_start_spin.setRange(1, 10000)
        self.dup_start_spin.setValue(int(p.get("start_row", 1)) + 1)
        f_dup.addRow("Colonnes clés (ex. A, B) :", self.dup_cols_edit)
        f_dup.addRow("Première ligne analysée :", self.dup_start_spin)
        self._page_map["remove_duplicates"] = self.stack.addWidget(pg_dup)

    def _pick_tc(self) -> None:
        c = QColorDialog.getColor(QColor(self._text_color or "#0f172a"), self, "Couleur du texte")
        if c.isValid():
            self._text_color = c.name()
            self.btn_tc.setText(f"Texte ({self._text_color})")

    def _pick_bg(self) -> None:
        c = QColorDialog.getColor(QColor(self._bg_color or "#fef08a"), self, "Couleur de fond")
        if c.isValid():
            self._bg_color = c.name()
            self.btn_bg.setText(f"Fond ({self._bg_color})")

    def _reset_colors(self) -> None:
        self._text_color = None
        self._bg_color = None
        self.btn_tc.setText("Texte (auto)")
        self.btn_bg.setText("Fond (auto)")

    def _toggle_relative_fields(self, is_rel: bool) -> None:
        self.target_edit.setEnabled(not is_rel)
        self.row_offset_spin.setEnabled(is_rel)
        self.col_offset_spin.setEnabled(is_rel)

    def _sync_kind_page(self) -> None:
        kind = str(self.kind_combo.currentData())
        needs_target = kind in (
            "set_cell",
            "clear_range",
            "autofill",
            "apply_style",
            "apply_number_format",
            "apply_border",
            "clear_formatting",
            "merge_cells",
            "unmerge_cells",
            "insert_row",
            "delete_row",
            "insert_col",
            "delete_col",
            "move_cursor",
        )
        self.target_group.setVisible(needs_target)
        page_idx = self._page_map.get(kind, 1)
        self.stack.setCurrentIndex(page_idx)

    def _build_step(self) -> MacroStep:
        kind = str(self.kind_combo.currentData())
        params: dict[str, Any] = {}
        is_rel = self.relative_chk.isChecked()
        target_txt = self.target_edit.text().strip() or "SELECTION"

        if target_txt.upper() != "SELECTION" and not is_rel and kind in (
            "set_cell",
            "clear_range",
            "autofill",
            "apply_style",
            "apply_number_format",
            "apply_border",
            "clear_formatting",
            "merge_cells",
            "unmerge_cells",
            "move_cursor",
        ):
            parse_range_ref(target_txt)

        if kind == "set_cell":
            if is_rel:
                params = {
                    "relative": True,
                    "row_offset": self.row_offset_spin.value(),
                    "col_offset": self.col_offset_spin.value(),
                    "value": self.value_edit.text(),
                }
            else:
                params = {"target": target_txt, "value": self.value_edit.text()}
        elif kind in (
            "clear_range",
            "clear_formatting",
            "merge_cells",
            "unmerge_cells",
            "move_cursor",
        ):
            if is_rel:
                params = {
                    "relative": True,
                    "row_offset": self.row_offset_spin.value(),
                    "col_offset": self.col_offset_spin.value(),
                }
            else:
                params = {"target": target_txt}
        elif kind == "autofill":
            rows_down = self.auto_rows_down_spin.value()
            if rows_down > 0:
                params = {
                    "rows_down": rows_down,
                    "copy_only": self.auto_copy_only_chk.isChecked(),
                }
            else:
                src_txt = self.auto_source_edit.text().strip() or "SELECTION"
                if src_txt.upper() != "SELECTION":
                    parse_range_ref(src_txt)
                params = {
                    "source": src_txt,
                    "target": target_txt,
                    "copy_only": self.auto_copy_only_chk.isChecked(),
                }
        elif kind == "apply_style":
            if is_rel:
                params["relative"] = True
                params["row_offset"] = self.row_offset_spin.value()
                params["col_offset"] = self.col_offset_spin.value()
            else:
                params["target"] = target_txt
            if self.chk_bold.isChecked():
                params["bold"] = True
            if self.chk_italic.isChecked():
                params["italic"] = True
            if self.chk_underline.isChecked():
                params["underline"] = True
            h_val = str(self.h_align_combo.currentData() or "")
            if h_val:
                params["h_align"] = h_val
            if self._text_color:
                params["text_color"] = self._text_color
            if self._bg_color:
                params["bg_color"] = self._bg_color
        elif kind == "apply_number_format":
            if is_rel:
                params["relative"] = True
                params["row_offset"] = self.row_offset_spin.value()
                params["col_offset"] = self.col_offset_spin.value()
            else:
                params["target"] = target_txt
            fmt_data = self.num_fmt_combo.currentData()
            fmt_val = (
                str(fmt_data)
                if fmt_data is not None and self.num_fmt_combo.currentText() in ("Standard", "Nombre (1 234,56)", "Monétaire (€)", "Pourcentage (%)", "Date (JJ/MM/AAAA)")
                else self.num_fmt_combo.currentText().strip()
            )
            params["number_format"] = fmt_val or None
        elif kind == "apply_border":
            if is_rel:
                params["relative"] = True
                params["row_offset"] = self.row_offset_spin.value()
                params["col_offset"] = self.col_offset_spin.value()
            else:
                params["target"] = target_txt
            params["preset"] = str(self.border_combo.currentData())
        elif kind in ("insert_row", "delete_row", "insert_col", "delete_col"):
            if is_rel:
                params["relative"] = True
                if "row" in kind:
                    params["row_offset"] = self.row_offset_spin.value()
                else:
                    params["col_offset"] = self.col_offset_spin.value()
            else:
                params["index"] = self.rc_index_spin.value() - 1
        elif kind in ("add_sheet", "select_sheet", "rename_sheet"):
            name = self.sheet_name_edit.text().strip()
            if kind in ("select_sheet", "rename_sheet") and not name:
                raise ValueError("Le nom de la feuille est requis pour cette étape.")
            if name:
                params["name"] = name
        elif kind == "sort":
            col_idx = letter_to_col_index(self.sort_col_edit.text().strip() or "A")
            params = {
                "key_col": col_idx,
                "ascending": self.sort_asc_chk.isChecked(),
                "start_row": self.sort_start_spin.value() - 1,
                "mode": "auto",
            }
        elif kind == "remove_duplicates":
            raw_cols = [c.strip() for c in self.dup_cols_edit.text().split(",") if c.strip()]
            key_cols = [letter_to_col_index(c) for c in raw_cols] if raw_cols else [0]
            params = {
                "key_cols": key_cols,
                "start_row": self.dup_start_spin.value() - 1,
            }

        return MacroStep(kind=kind, params=params, enabled=self.enabled_chk.isChecked())

    def _validate_accept(self) -> None:
        try:
            self._step = self._build_step()
        except (ValueError, MacroError) as exc:
            QMessageBox.warning(self, "Étape invalide", str(exc))
            return
        self.accept()

    def step(self) -> MacroStep:
        return self._step


class _HistoryImportDialog(QDialog):
    """Sélecteur d'entrées de l'historique des commandes à convertir en étapes de macro."""

    def __init__(self, store: CommandHistoryStore, parent: Any = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Importer des commandes depuis l'historique")
        self.resize(680, 380)
        self._entries: list[CommandHistoryEntry] = store.query(limit=200)
        self._chosen: list[MacroStep] = []

        layout = QVBoxLayout(self)
        layout.addWidget(
            QLabel("Sélectionnez une ou plusieurs saisies/formules à ajouter comme étapes :")
        )
        self.list_widget = QListWidget()
        self.list_widget.setToolTip(
            "Sélectionnez une ou plusieurs commandes à convertir en étapes de macro."
        )
        self.list_widget.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        for entry in self._entries:
            if entry.category in ("Formule", "Saisie") and entry.command_text:
                item = QListWidgetItem(
                    f"[{entry.timestamp}] {entry.target or 'A1'} ← {entry.command_text}"
                )
                item.setData(Qt.ItemDataRole.UserRole, entry)
                self.list_widget.addItem(item)
        layout.addWidget(self.list_widget, stretch=1)

        self.relative_chk = QCheckBox(
            "Convertir en saisies sur la sélection active (au lieu des cellules d'origine)"
        )
        self.relative_chk.setToolTip(
            "Cochez pour appliquer les saisies à la sélection active plutôt qu'aux cellules d'origine."
        )
        layout.addWidget(self.relative_chk)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        buttons.accepted.connect(self._on_accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _on_accept(self) -> None:
        use_sel = self.relative_chk.isChecked()
        steps: list[MacroStep] = []
        for item in self.list_widget.selectedItems():
            entry: CommandHistoryEntry = item.data(Qt.ItemDataRole.UserRole)
            tgt = "SELECTION" if use_sel else (entry.target or "SELECTION")
            steps.append(
                MacroStep("set_cell", {"target": tgt, "value": entry.command_text})
            )
        self._chosen = steps
        self.accept()

    def imported_steps(self) -> list[MacroStep]:
        return self._chosen


class MacroEditorDialog(QDialog):
    """Éditeur visuel et JSON d'une macro (métadonnées + séquence d'étapes)."""

    def __init__(
        self,
        macro: MacroDefinition | None = None,
        command_store: CommandHistoryStore | None = None,
        parent: Any = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Nouvelle macro" if macro is None else f"Modifier la macro — {macro.name}")
        self.resize(740, 540)
        self._command_store = command_store
        self._macro = (
            macro.clone()
            if macro is not None
            else MacroDefinition(name="Nouvelle_Macro", steps=[], scope="workbook")
        )
        self._steps: list[MacroStep] = [s.clone() for s in self._macro.steps]

        layout = QVBoxLayout(self)

        meta_form = QFormLayout()
        self.name_edit = QLineEdit(self._macro.name)
        self.name_edit.setToolTip(
            "Saisissez un nom clair pour retrouver facilement votre macro dans la liste."
        )
        meta_form.addRow("Nom de la macro :", self.name_edit)

        row_meta = QHBoxLayout()
        self.scope_combo = QComboBox()
        self.scope_combo.setToolTip(
            "Choisissez si la macro est disponible dans ce classeur ou dans tous vos classeurs."
        )
        self.scope_combo.addItem("Classeur actif (.mxl)", "workbook")
        self.scope_combo.addItem("Bibliothèque personnelle", "global")
        sc_idx = self.scope_combo.findData(self._macro.scope)
        if sc_idx >= 0:
            self.scope_combo.setCurrentIndex(sc_idx)

        self.shortcut_combo = QComboBox()
        self.shortcut_combo.setToolTip(
            "Raccourci clavier pour lancer la macro ; choisissez « (Aucun) » si vous n'en voulez pas."
        )
        self.shortcut_combo.setEditable(True)
        for sc in _SHORTCUT_PRESETS:
            self.shortcut_combo.addItem(sc or "(Aucun)", sc)
        if self._macro.shortcut:
            s_idx = self.shortcut_combo.findData(self._macro.shortcut)
            if s_idx >= 0:
                self.shortcut_combo.setCurrentIndex(s_idx)
            else:
                self.shortcut_combo.setCurrentText(self._macro.shortcut)

        row_meta.addWidget(self.scope_combo, stretch=1)
        row_meta.addWidget(QLabel("Raccourci :"))
        row_meta.addWidget(self.shortcut_combo, stretch=1)
        meta_form.addRow("Portée :", row_meta)

        self.desc_edit = QLineEdit(self._macro.description)
        self.desc_edit.setToolTip(
            "Décrivez brièvement ce que fait la macro ; cette description est optionnelle."
        )
        meta_form.addRow("Description :", self.desc_edit)
        layout.addLayout(meta_form)

        # Onglets Visuel / JSON
        self.tabs = QTabWidget()
        self.tabs.setToolTip(
            "Basculez entre l'édition visuelle des étapes et le mode JSON avancé."
        )
        self.tabs.currentChanged.connect(self._on_tab_changed)

        visual_tab = QWidget()
        v_layout = QVBoxLayout(visual_tab)
        self.steps_list = QListWidget()
        self.steps_list.setToolTip(
            "Étapes de la macro dans l'ordre d'exécution ; double-cliquez pour modifier une étape."
        )
        self.steps_list.itemDoubleClicked.connect(lambda _item: self._edit_selected_step())
        v_layout.addWidget(self.steps_list, stretch=1)

        btn_bar = QHBoxLayout()
        btn_add = QPushButton("Ajouter...")
        btn_add.setToolTip(
            "Ouvre le dialogue pour ajouter une nouvelle étape à la macro."
        )
        btn_add.clicked.connect(self._add_step)
        btn_edit = QPushButton("Modifier...")
        btn_edit.setToolTip(
            "Modifie l'étape actuellement sélectionnée dans la liste."
        )
        btn_edit.clicked.connect(self._edit_selected_step)
        btn_dup = QPushButton("Dupliquer")
        btn_dup.setToolTip(
            "Crée une copie de l'étape sélectionnée, insérée juste en dessous."
        )
        btn_dup.clicked.connect(self._duplicate_step)
        btn_up = QPushButton("Monter")
        btn_up.setToolTip(
            "Déplace l'étape sélectionnée d'un cran vers le haut dans l'ordre d'exécution."
        )
        btn_up.clicked.connect(lambda: self._move_step(-1))
        btn_down = QPushButton("Descendre")
        btn_down.setToolTip(
            "Déplace l'étape sélectionnée d'un cran vers le bas dans l'ordre d'exécution."
        )
        btn_down.clicked.connect(lambda: self._move_step(1))
        btn_del = QPushButton("Supprimer")
        btn_del.setToolTip(
            "Retire définitivement l'étape sélectionnée de la macro."
        )
        btn_del.clicked.connect(self._delete_step)
        btn_bar.addWidget(btn_add)
        btn_bar.addWidget(btn_edit)
        btn_bar.addWidget(btn_dup)
        btn_bar.addWidget(btn_up)
        btn_bar.addWidget(btn_down)
        btn_bar.addWidget(btn_del)
        if self._command_store is not None:
            btn_hist = QPushButton("Depuis l'historique...")
            btn_hist.setToolTip(
                "Importe vos saisies et formules récentes comme étapes de la macro."
            )
            btn_hist.clicked.connect(self._import_from_history)
            btn_bar.addWidget(btn_hist)
        btn_bar.addStretch(1)
        v_layout.addLayout(btn_bar)
        self.tabs.addTab(visual_tab, "Étapes (visuel)")

        json_tab = QWidget()
        j_layout = QVBoxLayout(json_tab)
        j_layout.addWidget(
            QLabel("Format JSON structuré des étapes (aucun eval(), exécution sûre) :")
        )
        self.json_edit = QPlainTextEdit()
        self.json_edit.setToolTip(
            "Définissez les étapes au format JSON, sous forme de liste d'objets ; usage avancé."
        )
        self.json_edit.setStyleSheet("font-family: monospace;")
        j_layout.addWidget(self.json_edit, stretch=1)
        self.tabs.addTab(json_tab, "JSON (avancé)")

        layout.addWidget(self.tabs, stretch=1)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        buttons.accepted.connect(self._validate_accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

        self._refresh_steps_list()
        self._sync_steps_to_json()

    def _refresh_steps_list(self, select_row: int | None = None) -> None:
        self.steps_list.clear()
        for idx, step in enumerate(self._steps, start=1):
            prefix = "" if step.enabled else "[Inactif] "
            item = QListWidgetItem(f"{idx}. {prefix}{step.summary()}")
            if not step.enabled:
                item.setForeground(QColor("#94a3b8"))
            self.steps_list.addItem(item)
        if select_row is not None and 0 <= select_row < self.steps_list.count():
            self.steps_list.setCurrentRow(select_row)

    def _sync_steps_to_json(self) -> None:
        self.json_edit.setPlainText(
            json.dumps([s.to_dict() for s in self._steps], ensure_ascii=False, indent=2)
        )

    def _apply_json_to_steps(self) -> bool:
        try:
            raw = json.loads(self.json_edit.toPlainText() or "[]")
            if not isinstance(raw, list):
                raise MacroError("Le JSON doit être une liste d'étapes.")
            self._steps = [MacroStep.from_dict(item) for item in raw]
            self._refresh_steps_list()
            return True
        except (json.JSONDecodeError, MacroError, TypeError) as exc:
            QMessageBox.warning(self, "JSON invalide", str(exc))
            return False

    def _on_tab_changed(self, idx: int) -> None:
        if idx == 1:
            self._sync_steps_to_json()
        elif idx == 0:
            self._apply_json_to_steps()

    def _add_step(self) -> None:
        dlg = MacroStepDialog(None, self)
        if dlg.exec() == dlg.DialogCode.Accepted:
            self._steps.append(dlg.step())
            self._refresh_steps_list(len(self._steps) - 1)

    def _edit_selected_step(self) -> None:
        row = self.steps_list.currentRow()
        if not 0 <= row < len(self._steps):
            return
        dlg = MacroStepDialog(self._steps[row], self)
        if dlg.exec() == dlg.DialogCode.Accepted:
            self._steps[row] = dlg.step()
            self._refresh_steps_list(row)

    def _duplicate_step(self) -> None:
        row = self.steps_list.currentRow()
        if not 0 <= row < len(self._steps):
            return
        self._steps.insert(row + 1, self._steps[row].clone())
        self._refresh_steps_list(row + 1)

    def _move_step(self, delta: int) -> None:
        row = self.steps_list.currentRow()
        target = row + delta
        if not (0 <= row < len(self._steps) and 0 <= target < len(self._steps)):
            return
        self._steps[row], self._steps[target] = self._steps[target], self._steps[row]
        self._refresh_steps_list(target)

    def _delete_step(self) -> None:
        row = self.steps_list.currentRow()
        if not 0 <= row < len(self._steps):
            return
        self._steps.pop(row)
        self._refresh_steps_list(min(row, len(self._steps) - 1))

    def _import_from_history(self) -> None:
        if self._command_store is None:
            return
        dlg = _HistoryImportDialog(self._command_store, self)
        if dlg.exec() == dlg.DialogCode.Accepted:
            added = dlg.imported_steps()
            if added:
                self._steps.extend(added)
                self._refresh_steps_list(len(self._steps) - 1)

    def _validate_accept(self) -> None:
        if self.tabs.currentIndex() == 1 and not self._apply_json_to_steps():
            return
        name = self.name_edit.text().strip()
        if not name:
            QMessageBox.warning(self, "Nom requis", "Le nom de la macro ne peut pas être vide.")
            self.name_edit.setFocus()
            return
        sc_data = self.shortcut_combo.currentData()
        if sc_data is not None and self.shortcut_combo.currentText() in ("(Aucun)", str(sc_data)):
            shortcut = str(sc_data)
        else:
            raw_sc = self.shortcut_combo.currentText().strip()
            shortcut = "" if raw_sc == "(Aucun)" else raw_sc

        self._macro = MacroDefinition(
            macro_id=self._macro.macro_id,
            name=name,
            description=self.desc_edit.text().strip(),
            shortcut=shortcut,
            scope=str(self.scope_combo.currentData()),
            steps=[s.clone() for s in self._steps],
            created_at=self._macro.created_at,
        )
        self.accept()

    def macro(self) -> MacroDefinition:
        return self._macro


class MacroManagerDialog(QDialog):
    """Gestionnaire principal des macros (classeur actif + bibliothèque personnelle)."""

    def __init__(
        self,
        workbook: Workbook,
        personal_library: PersonalMacroLibrary,
        command_store: CommandHistoryStore | None = None,
        parent: Any = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Gestionnaire de macros")
        self.resize(860, 520)
        self._workbook = workbook
        self._library = personal_library
        self._command_store = command_store
        self._personal_macros: list[MacroDefinition] = self._library.load_macros()
        self._visible_macros: list[MacroDefinition] = []
        self._chosen_action: tuple[str, Any] | None = None
        self.macros_changed = False

        layout = QVBoxLayout(self)

        # Barre de recherche et portée
        top_row = QHBoxLayout()
        self.search_edit = QLineEdit()
        self.search_edit.setToolTip(
            "Tapez un mot pour filtrer les macros par nom ou par description."
        )
        self.search_edit.setPlaceholderText("Rechercher une macro par nom ou description...")
        self.search_edit.setClearButtonEnabled(True)
        self.search_edit.textChanged.connect(self._refresh_table)

        self.scope_filter = QComboBox()
        self.scope_filter.setToolTip(
            "Filtrez la liste : toutes les macros, classeur actif ou bibliothèque personnelle."
        )
        self.scope_filter.addItem("Toutes les macros", "all")
        self.scope_filter.addItem("Classeur actif uniquement", "workbook")
        self.scope_filter.addItem("Bibliothèque personnelle", "global")
        self.scope_filter.currentIndexChanged.connect(self._refresh_table)

        top_row.addWidget(QLabel("Rechercher :"))
        top_row.addWidget(self.search_edit, stretch=1)
        top_row.addWidget(QLabel("Portée :"))
        top_row.addWidget(self.scope_filter)
        layout.addLayout(top_row)

        # Tableau des macros
        self.table = QTableWidget(0, 6, self)
        self.table.setToolTip(
            "Liste des macros disponibles ; double-cliquez sur une ligne pour exécuter la macro."
        )
        self.table.setHorizontalHeaderLabels(
            ["Nom", "Portée", "Raccourci", "Étapes", "Mise à jour", "Description"]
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
        self.table.itemSelectionChanged.connect(self._update_buttons)
        self.table.itemDoubleClicked.connect(lambda _item: self._run_selected())
        layout.addWidget(self.table, stretch=1)

        # Barre d'actions principales + répétition
        run_row = QHBoxLayout()
        self.btn_run = QPushButton("Exécuter")
        self.btn_run.setToolTip(
            "Lance l'exécution de la macro sélectionnée sur la feuille active."
        )
        self.btn_run.setDefault(True)
        self.btn_run.clicked.connect(self._run_selected)

        self.repeat_spin = QSpinBox()
        self.repeat_spin.setRange(1, MAX_MACRO_REPEAT)
        self.repeat_spin.setValue(1)
        self.repeat_spin.setPrefix("× ")
        self.repeat_spin.setToolTip("Nombre d'exécutions consécutives de la macro")

        self.btn_record = QPushButton("Enregistrer une macro...")
        self.btn_record.setToolTip(
            "Démarre l'enregistrement d'une nouvelle macro à partir de vos actions."
        )
        self.btn_record.clicked.connect(self._request_record)

        self.btn_new = QPushButton("Nouvelle...")
        self.btn_new.setToolTip(
            "Crée une macro vide et définissez ses étapes une par une."
        )
        self.btn_new.clicked.connect(self._new_macro)

        self.btn_edit = QPushButton("Modifier...")
        self.btn_edit.setToolTip(
            "Ouvre l'éditeur pour modifier les étapes de la macro sélectionnée."
        )
        self.btn_edit.clicked.connect(self._edit_selected)

        self.btn_dup = QPushButton("Dupliquer")
        self.btn_dup.setToolTip(
            "Crée une copie de la macro sélectionnée sous un nouveau nom."
        )
        self.btn_dup.clicked.connect(self._duplicate_selected)

        self.btn_move_scope = QPushButton("Basculer portée")
        self.btn_move_scope.setToolTip(
            "Déplace la macro entre le classeur actif et votre bibliothèque personnelle."
        )
        self.btn_move_scope.clicked.connect(self._toggle_scope_selected)

        self.btn_delete = QPushButton("Supprimer")
        self.btn_delete.setToolTip(
            "Supprime définitivement la macro sélectionnée après confirmation."
        )
        self.btn_delete.clicked.connect(self._delete_selected)

        run_row.addWidget(self.btn_run)
        run_row.addWidget(self.repeat_spin)
        run_row.addWidget(self.btn_record)
        run_row.addWidget(self.btn_new)
        run_row.addWidget(self.btn_edit)
        run_row.addWidget(self.btn_dup)
        run_row.addWidget(self.btn_move_scope)
        run_row.addWidget(self.btn_delete)
        layout.addLayout(run_row)

        # Barre import/export/fermer
        bottom_row = QHBoxLayout()
        btn_import = QPushButton("Importer (.json)...")
        btn_import.setToolTip(
            "Charge une macro enregistrée dans un fichier JSON."
        )
        btn_import.clicked.connect(self._import_json)
        self.btn_export = QPushButton("Exporter (.json)...")
        self.btn_export.setToolTip(
            "Enregistre la macro sélectionnée dans un fichier JSON réutilisable."
        )
        self.btn_export.clicked.connect(self._export_json)
        self.summary_label = QLabel("")
        self.summary_label.setStyleSheet("color: #475569; font-size: 12px;")
        btn_close = QPushButton("Fermer")
        btn_close.setToolTip(
            "Ferme le gestionnaire sans exécuter de nouvelle macro."
        )
        btn_close.clicked.connect(self.reject)

        bottom_row.addWidget(btn_import)
        bottom_row.addWidget(self.btn_export)
        bottom_row.addWidget(self.summary_label, stretch=1)
        bottom_row.addWidget(btn_close)
        layout.addLayout(bottom_row)

        self._refresh_table()

    def _all_macros(self) -> list[MacroDefinition]:
        return list(self._workbook.macros) + list(self._personal_macros)

    def _refresh_table(self) -> None:
        query = self.search_edit.text().strip().casefold()
        scope_flt = str(self.scope_filter.currentData())
        filtered: list[MacroDefinition] = []
        for macro in self._all_macros():
            if scope_flt != "all" and macro.scope != scope_flt:
                continue
            if query and query not in macro.name.casefold() and query not in macro.description.casefold():
                continue
            filtered.append(macro)

        self._visible_macros = filtered
        self.table.setRowCount(len(filtered))
        for r, macro in enumerate(filtered):
            scope_lbl = "Classeur" if macro.scope == "workbook" else "Personnel"
            vals = [
                macro.name,
                scope_lbl,
                macro.shortcut or "-",
                str(len(macro.steps)),
                macro.updated_at,
                macro.description,
            ]
            for c, val in enumerate(vals):
                self.table.setItem(r, c, QTableWidgetItem(val))

        if filtered:
            self.table.selectRow(0)
        self.summary_label.setText(
            f"{len(self._workbook.macros)} macro(s) dans le classeur • "
            f"{len(self._personal_macros)} macro(s) personnelle(s)"
        )
        self._update_buttons()

    def _selected_macro(self) -> MacroDefinition | None:
        row = self.table.currentRow()
        if 0 <= row < len(self._visible_macros):
            return self._visible_macros[row]
        return None

    def _update_buttons(self) -> None:
        macro = self._selected_macro()
        has = macro is not None
        self.btn_run.setEnabled(has and any(s.enabled for s in macro.steps))
        self.btn_edit.setEnabled(has)
        self.btn_dup.setEnabled(has)
        self.btn_move_scope.setEnabled(has)
        self.btn_delete.setEnabled(has)
        self.btn_export.setEnabled(has)

    def _save_macro(self, macro: MacroDefinition, *, old_scope: str | None = None) -> None:
        if old_scope and old_scope != macro.scope:
            if old_scope == "workbook":
                self._workbook.remove_macro(macro.macro_id)
            else:
                self._library.delete_macro(macro.macro_id)

        if macro.scope == "workbook":
            self._workbook.upsert_macro(macro)
        else:
            self._library.upsert_macro(macro)
        self._personal_macros = self._library.load_macros()
        self.macros_changed = True
        self._refresh_table()

    def _new_macro(self) -> None:
        dlg = MacroEditorDialog(None, self._command_store, self)
        if dlg.exec() == dlg.DialogCode.Accepted:
            self._save_macro(dlg.macro())

    def _edit_selected(self) -> None:
        macro = self._selected_macro()
        if macro is None:
            return
        old_scope = macro.scope
        dlg = MacroEditorDialog(macro, self._command_store, self)
        if dlg.exec() == dlg.DialogCode.Accepted:
            self._save_macro(dlg.macro(), old_scope=old_scope)

    def _duplicate_selected(self) -> None:
        macro = self._selected_macro()
        if macro is None:
            return
        copy_macro = macro.clone(new_name=f"{macro.name}_copie", new_scope=macro.scope)
        copy_macro.shortcut = ""
        self._save_macro(copy_macro)

    def _toggle_scope_selected(self) -> None:
        macro = self._selected_macro()
        if macro is None:
            return
        target_scope = "global" if macro.scope == "workbook" else "workbook"
        moved = macro.clone(new_scope=target_scope)
        self._save_macro(moved, old_scope=macro.scope)

    def _delete_selected(self) -> None:
        macro = self._selected_macro()
        if macro is None:
            return
        reply = QMessageBox.question(
            self,
            "Supprimer la macro",
            f"Supprimer définitivement la macro « {macro.name} » ?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return
        if macro.scope == "workbook":
            self._workbook.remove_macro(macro.macro_id)
        else:
            self._library.delete_macro(macro.macro_id)
            self._personal_macros = self._library.load_macros()
        self.macros_changed = True
        self._refresh_table()

    def _import_json(self) -> None:
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Importer une macro JSON",
            "",
            "Fichier Macro JSON (*.json);;Tous les fichiers (*)",
        )
        if not file_path:
            return
        try:
            macro = import_macro_from_json(Path(file_path))
        except MacroError as exc:
            QMessageBox.warning(self, "Import impossible", str(exc))
            return
        self._save_macro(macro)

    def _export_json(self) -> None:
        macro = self._selected_macro()
        if macro is None:
            return
        file_path, _ = QFileDialog.getSaveFileName(
            self,
            "Exporter la macro",
            f"{macro.name}.json",
            "Fichier Macro JSON (*.json)",
        )
        if not file_path:
            return
        try:
            export_macro_to_json(macro, Path(file_path))
        except OSError as exc:
            QMessageBox.critical(self, "Erreur d'export", str(exc))

    def _run_selected(self) -> None:
        macro = self._selected_macro()
        if macro is None:
            return
        if not any(s.enabled for s in macro.steps):
            QMessageBox.information(
                self,
                "Macro vide",
                f"La macro « {macro.name} » ne contient aucune étape active.",
            )
            return
        self._chosen_action = ("run", (macro.clone(), self.repeat_spin.value()))
        self.accept()

    def _request_record(self) -> None:
        self._chosen_action = ("start_record", None)
        self.accept()

    def chosen_action(self) -> tuple[str, Any] | None:
        return self._chosen_action
