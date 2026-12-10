"""Exécuteur sûr (sans eval()) et enregistreur de macros pour Mini-Excel."""

from __future__ import annotations

from typing import Any

from .clipboard import autofill_range
from .data_tools import clear_all_filters, remove_duplicate_rows, sort_worksheet_rows
from .macros import (
    MAX_MACRO_REPEAT,
    MacroDefinition,
    MacroError,
    MacroExecutionResult,
    MacroStep,
    format_range_label,
    parse_range_ref,
)
from .workbook import Workbook


def _expand_box(r1: int, c1: int, r2: int, c2: int) -> list[tuple[int, int]]:
    return [(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]


def _resolve_box(
    params: dict[str, Any],
    cur_r: int,
    cur_c: int,
    cur_sel: tuple[int, int, int, int],
    max_rows: int,
    max_cols: int,
) -> tuple[int, int, int, int]:
    if params.get("relative"):
        ro = int(params.get("row_offset", 0))
        co = int(params.get("col_offset", 0))
        rows = max(1, int(params.get("rows", 1)))
        cols = max(1, int(params.get("cols", 1)))
        r1 = cur_r + ro
        c1 = cur_c + co
        r2 = r1 + rows - 1
        c2 = c1 + cols - 1
    else:
        target = str(params.get("target", "SELECTION") or "SELECTION").strip()
        if target.upper() == "SELECTION":
            r1, c1, r2, c2 = cur_sel
        else:
            try:
                r1, c1, r2, c2 = parse_range_ref(target)
            except ValueError as exc:
                raise MacroError(str(exc)) from exc

    if r1 < 0 or c1 < 0 or r2 >= max_rows or c2 >= max_cols:
        raise MacroError(
            f"Plage hors des limites de la feuille ({max_rows}×{max_cols}) : "
            f"{format_range_label(max(0, r1), max(0, c1), max(0, r2), max(0, c2))}"
        )
    return r1, c1, r2, c2


def execute_macro(
    workbook: Workbook,
    macro: MacroDefinition,
    *,
    active_cell: tuple[int, int] | None = None,
    selection_bbox: tuple[int, int, int, int] | None = None,
    repeat_count: int = 1,
) -> MacroExecutionResult:
    """Exécute les étapes d'une macro de manière sûre et déterministe sur un classeur."""
    if repeat_count < 1 or repeat_count > MAX_MACRO_REPEAT:
        raise MacroError(
            f"Le nombre de répétitions doit être compris entre 1 et {MAX_MACRO_REPEAT}."
        )

    active_steps = [s for s in macro.steps if s.enabled]
    if not active_steps:
        raise MacroError(f"La macro « {macro.name} » ne contient aucune étape active.")

    sheet = workbook.active_sheet
    cur_r, cur_c = active_cell if active_cell is not None else sheet.active_cell
    cur_r = max(0, min(cur_r, sheet.row_count - 1))
    cur_c = max(0, min(cur_c, sheet.col_count - 1))
    if selection_bbox is not None:
        sr1, sc1, sr2, sc2 = selection_bbox
        cur_sel = (
            max(0, min(sr1, sr2)),
            max(0, min(sc1, sc2)),
            min(sheet.row_count - 1, max(sr1, sr2)),
            min(sheet.col_count - 1, max(sc1, sc2)),
        )
    else:
        cur_sel = (cur_r, cur_c, cur_r, cur_c)

    steps_executed = 0
    sheets_changed = False
    structure_changed = False
    warnings: list[str] = []

    for _iteration in range(repeat_count):
        for step in active_steps:
            sheet = workbook.active_sheet
            p = step.params
            kind = step.kind

            if kind == "set_cell":
                if p.get("relative"):
                    ro = int(p.get("row_offset", 0))
                    co = int(p.get("col_offset", 0))
                    r, c = cur_r + ro, cur_c + co
                    if not (0 <= r < sheet.row_count and 0 <= c < sheet.col_count):
                        raise MacroError(
                            f"Coordonnée relative hors limites : ligne {r + 1}, colonne {c + 1}."
                        )
                    cur_r, cur_c = r, c
                    cur_sel = (r, c, r, c)
                    targets = [(r, c)]
                else:
                    target = str(p.get("target", "SELECTION") or "SELECTION").strip()
                    if target.upper() == "SELECTION":
                        targets = _expand_box(*cur_sel)
                    else:
                        r1, c1, r2, c2 = _resolve_box(
                            {"target": target},
                            cur_r,
                            cur_c,
                            cur_sel,
                            sheet.row_count,
                            sheet.col_count,
                        )
                        targets = _expand_box(r1, c1, r2, c2)
                raw_val = p.get("value", "")
                for tr, tc in targets:
                    workbook.set_cell_input(tr, tc, raw_val)

            elif kind == "clear_range":
                r1, c1, r2, c2 = _resolve_box(
                    p, cur_r, cur_c, cur_sel, sheet.row_count, sheet.col_count
                )
                workbook.clear_cells(_expand_box(r1, c1, r2, c2))
                cur_sel = (r1, c1, r2, c2)

            elif kind == "autofill":
                copy_only = bool(p.get("copy_only", False))
                if p.get("rows_down"):
                    rows_down = max(1, int(p["rows_down"]))
                    if p.get("relative"):
                        sr1, sc1, sr2, sc2 = _resolve_box(
                            p, cur_r, cur_c, cur_sel, sheet.row_count, sheet.col_count
                        )
                        cur_r, cur_c = sr1, sc1
                    else:
                        sr1, sc1, sr2, sc2 = cur_sel
                    dr1, dc1, dr2, dc2 = sr1, sc1, min(sheet.row_count - 1, sr2 + rows_down), sc2
                else:
                    src_txt = str(p.get("source", "SELECTION") or "SELECTION").strip()
                    dst_txt = str(p.get("target", "SELECTION") or "SELECTION").strip()
                    if src_txt.upper() == "SELECTION":
                        sr1, sc1, sr2, sc2 = cur_sel
                    else:
                        sr1, sc1, sr2, sc2 = parse_range_ref(src_txt)
                    if dst_txt.upper() == "SELECTION":
                        dr1, dc1, dr2, dc2 = cur_sel
                    else:
                        dr1, dc1, dr2, dc2 = parse_range_ref(dst_txt)
                    if dr2 >= sheet.row_count or dc2 >= sheet.col_count:
                        raise MacroError("Plage cible d'incrémentation hors limites.")
                autofill_range(
                    workbook,
                    sr1,
                    sc1,
                    sr2,
                    sc2,
                    dr1,
                    dc1,
                    dr2,
                    dc2,
                    copy_only=copy_only,
                )
                cur_sel = (dr1, dc1, dr2, dc2)

            elif kind == "apply_style":
                r1, c1, r2, c2 = _resolve_box(
                    p, cur_r, cur_c, cur_sel, sheet.row_count, sheet.col_count
                )
                style_kwargs = {
                    k: v
                    for k, v in p.items()
                    if k
                    in (
                        "font_family",
                        "font_size",
                        "bold",
                        "italic",
                        "underline",
                        "text_color",
                        "bg_color",
                        "h_align",
                        "v_align",
                        "borders",
                    )
                    and v is not None
                }
                if style_kwargs:
                    workbook.apply_style(_expand_box(r1, c1, r2, c2), **style_kwargs)

            elif kind == "apply_number_format":
                r1, c1, r2, c2 = _resolve_box(
                    p, cur_r, cur_c, cur_sel, sheet.row_count, sheet.col_count
                )
                fmt = p.get("number_format")
                workbook.apply_number_format(_expand_box(r1, c1, r2, c2), fmt)

            elif kind == "apply_border":
                r1, c1, r2, c2 = _resolve_box(
                    p, cur_r, cur_c, cur_sel, sheet.row_count, sheet.col_count
                )
                workbook.apply_border_preset(
                    _expand_box(r1, c1, r2, c2),
                    str(p.get("preset", "all")),
                    color=str(p.get("color", "#1e293b")),
                    line_style=str(p.get("line_style", "thin")),
                )

            elif kind == "clear_formatting":
                r1, c1, r2, c2 = _resolve_box(
                    p, cur_r, cur_c, cur_sel, sheet.row_count, sheet.col_count
                )
                workbook.clear_formatting(_expand_box(r1, c1, r2, c2))

            elif kind == "merge_cells":
                r1, c1, r2, c2 = _resolve_box(
                    p, cur_r, cur_c, cur_sel, sheet.row_count, sheet.col_count
                )
                if r1 != r2 or c1 != c2:
                    sheet.merge_cells(r1, c1, r2, c2)
                    workbook.modified = True
                    structure_changed = True

            elif kind == "unmerge_cells":
                r1, c1, r2, c2 = _resolve_box(
                    p, cur_r, cur_c, cur_sel, sheet.row_count, sheet.col_count
                )
                if sheet.unmerge_cells(r1, c1, r2, c2) > 0:
                    workbook.modified = True
                    structure_changed = True

            elif kind == "insert_row":
                idx = (
                    cur_r + int(p.get("row_offset", 0))
                    if p.get("relative")
                    else int(p.get("index", cur_r))
                )
                idx = max(0, min(idx, sheet.row_count))
                sheet.insert_row(idx)
                workbook.recalculate_all()
                workbook.modified = True
                structure_changed = True

            elif kind == "delete_row":
                idx = (
                    cur_r + int(p.get("row_offset", 0))
                    if p.get("relative")
                    else int(p.get("index", cur_r))
                )
                if sheet.row_count <= 1:
                    warnings.append("Suppression de ligne ignorée : au moins 1 ligne requise.")
                else:
                    idx = max(0, min(idx, sheet.row_count - 1))
                    sheet.delete_row(idx)
                    workbook.recalculate_all()
                    workbook.modified = True
                    cur_r = min(cur_r, sheet.row_count - 1)
                    structure_changed = True

            elif kind == "insert_col":
                idx = (
                    cur_c + int(p.get("col_offset", 0))
                    if p.get("relative")
                    else int(p.get("index", cur_c))
                )
                idx = max(0, min(idx, sheet.col_count))
                sheet.insert_col(idx)
                workbook.recalculate_all()
                workbook.modified = True
                structure_changed = True

            elif kind == "delete_col":
                idx = (
                    cur_c + int(p.get("col_offset", 0))
                    if p.get("relative")
                    else int(p.get("index", cur_c))
                )
                if sheet.col_count <= 1:
                    warnings.append("Suppression de colonne ignorée : au moins 1 colonne requise.")
                else:
                    idx = max(0, min(idx, sheet.col_count - 1))
                    sheet.delete_col(idx)
                    workbook.recalculate_all()
                    workbook.modified = True
                    cur_c = min(cur_c, sheet.col_count - 1)
                    structure_changed = True

            elif kind == "move_cursor":
                if p.get("relative"):
                    ro = int(p.get("row_offset", 0))
                    co = int(p.get("col_offset", 0))
                    cur_r = max(0, min(sheet.row_count - 1, cur_r + ro))
                    cur_c = max(0, min(sheet.col_count - 1, cur_c + co))
                    cur_sel = (cur_r, cur_c, cur_r, cur_c)
                else:
                    r1, c1, r2, c2 = _resolve_box(
                        p, cur_r, cur_c, cur_sel, sheet.row_count, sheet.col_count
                    )
                    cur_r, cur_c = r1, c1
                    cur_sel = (r1, c1, r2, c2)

            elif kind == "add_sheet":
                raw_name = str(p.get("name", "")).strip() or None
                try:
                    workbook.add_sheet(raw_name, activate=True)
                except ValueError:
                    workbook.add_sheet(None, activate=True)
                    warnings.append(f"Feuille '{raw_name}' existait déjà : nom auto attribué.")
                sheets_changed = True
                structure_changed = True
                cur_r, cur_c = 0, 0
                cur_sel = (0, 0, 0, 0)

            elif kind == "select_sheet":
                target_name = str(p.get("name", "")).strip()
                found_idx = next(
                    (
                        i
                        for i, s in enumerate(workbook.sheets)
                        if s.name.casefold() == target_name.casefold()
                    ),
                    None,
                )
                if found_idx is None:
                    raise MacroError(f"Feuille introuvable : « {target_name} ».")
                workbook.set_active_sheet(found_idx)
                sheets_changed = True
                cur_r, cur_c = workbook.active_sheet.active_cell
                cur_sel = (cur_r, cur_c, cur_r, cur_c)

            elif kind == "rename_sheet":
                new_name = str(p.get("name", "")).strip()
                if not new_name:
                    raise MacroError("Le nouveau nom de feuille ne peut pas être vide.")
                try:
                    workbook.rename_sheet(workbook.active_sheet_index, new_name)
                except ValueError as exc:
                    raise MacroError(str(exc)) from exc
                sheets_changed = True

            elif kind == "sort":
                key_col = int(p.get("key_col", cur_c))
                ascending = bool(p.get("ascending", True))
                start_row = int(p.get("start_row", 1))
                end_row = p.get("end_row")
                mode = str(p.get("mode", "auto"))
                sort_worksheet_rows(
                    sheet,
                    key_col,
                    ascending=ascending,
                    start_row=start_row,
                    end_row=int(end_row) if end_row is not None else None,
                    mode=mode,
                )
                workbook.recalculate_all()
                workbook.modified = True
                structure_changed = True

            elif kind == "remove_duplicates":
                key_cols = [int(c) for c in p.get("key_cols", [cur_c])]
                start_row = int(p.get("start_row", 1))
                remove_duplicate_rows(sheet, key_cols, start_row=start_row)
                workbook.recalculate_all()
                workbook.modified = True
                structure_changed = True

            elif kind == "clear_filters":
                clear_all_filters(sheet)
                workbook.modified = True
                structure_changed = True

            else:
                raise MacroError(f"Étape de macro non prise en charge : {kind}")

            steps_executed += 1

    workbook.active_sheet.active_cell = (cur_r, cur_c)
    return MacroExecutionResult(
        macro_name=macro.name,
        steps_executed=steps_executed,
        iterations=repeat_count,
        final_active_cell=(cur_r, cur_c),
        final_selection=cur_sel,
        sheets_changed=sheets_changed,
        structure_changed=structure_changed,
        warnings=warnings,
    )


class MacroRecorder:
    """Enregistreur d'actions utilisateur converties en étapes de macro."""

    def __init__(self) -> None:
        self.active: bool = False
        self.macro_name: str = ""
        self.description: str = ""
        self.shortcut: str = ""
        self.scope: str = "workbook"
        self.relative_mode: bool = False
        self.steps: list[MacroStep] = []
        self._anchor: tuple[int, int] = (0, 0)

    def start(
        self,
        *,
        name: str,
        description: str = "",
        shortcut: str = "",
        scope: str = "workbook",
        relative_mode: bool = False,
        anchor: tuple[int, int] = (0, 0),
    ) -> None:
        clean = name.strip()
        if not clean:
            raise MacroError("Le nom de la macro enregistrée ne peut pas être vide.")
        self.active = True
        self.macro_name = clean
        self.description = description.strip()
        self.shortcut = shortcut.strip()
        self.scope = scope if scope in ("workbook", "global") else "workbook"
        self.relative_mode = relative_mode
        self.steps = []
        self._anchor = anchor

    def stop(self) -> MacroDefinition:
        if not self.active:
            raise MacroError("Aucun enregistrement de macro en cours.")
        macro = MacroDefinition(
            name=self.macro_name,
            description=self.description,
            shortcut=self.shortcut,
            scope=self.scope,
            steps=[s.clone() for s in self.steps],
        )
        self.cancel()
        return macro

    def cancel(self) -> None:
        self.active = False
        self.macro_name = ""
        self.description = ""
        self.shortcut = ""
        self.steps = []

    def record_set_cell(self, row: int, col: int, value: str) -> None:
        if not self.active:
            return
        if self.relative_mode:
            ro = row - self._anchor[0]
            co = col - self._anchor[1]
            self._anchor = (row, col)
            self.steps.append(
                MacroStep(
                    "set_cell",
                    {"relative": True, "row_offset": ro, "col_offset": co, "value": value},
                )
            )
        else:
            ref = format_range_label(row, col, row, col)
            self.steps.append(MacroStep("set_cell", {"target": ref, "value": value}))

    def record_range_action(
        self,
        kind: str,
        coords: list[tuple[int, int]],
        extra_params: dict[str, Any] | None = None,
    ) -> None:
        if not self.active or not coords:
            return
        r1 = min(r for r, _ in coords)
        c1 = min(c for _, c in coords)
        r2 = max(r for r, _ in coords)
        c2 = max(c for _, c in coords)
        params: dict[str, Any] = dict(extra_params or {})
        if self.relative_mode:
            params["relative"] = True
            params["row_offset"] = r1 - self._anchor[0]
            params["col_offset"] = c1 - self._anchor[1]
            params["rows"] = (r2 - r1) + 1
            params["cols"] = (c2 - c1) + 1
            self._anchor = (r1, c1)
        else:
            params["target"] = format_range_label(r1, c1, r2, c2)
        self.steps.append(MacroStep(kind, params))

    def record_autofill(
        self,
        src_r1: int,
        src_c1: int,
        src_r2: int,
        src_c2: int,
        dst_r1: int,
        dst_c1: int,
        dst_r2: int,
        dst_c2: int,
        *,
        copy_only: bool = False,
    ) -> None:
        if not self.active:
            return
        if self.relative_mode and dst_r2 > src_r2 and dst_c1 == src_c1 and dst_c2 == src_c2:
            ro = src_r1 - self._anchor[0]
            co = src_c1 - self._anchor[1]
            self._anchor = (src_r1, src_c1)
            self.steps.append(
                MacroStep(
                    "autofill",
                    {
                        "relative": True,
                        "row_offset": ro,
                        "col_offset": co,
                        "rows": (src_r2 - src_r1) + 1,
                        "cols": (src_c2 - src_c1) + 1,
                        "rows_down": dst_r2 - src_r2,
                        "copy_only": copy_only,
                    },
                )
            )
            return
        self.steps.append(
            MacroStep(
                "autofill",
                {
                    "source": format_range_label(src_r1, src_c1, src_r2, src_c2),
                    "target": format_range_label(dst_r1, dst_c1, dst_r2, dst_c2),
                    "copy_only": copy_only,
                },
            )
        )

    def record_step(self, kind: str, params: dict[str, Any] | None = None) -> None:
        if not self.active:
            return
        self.steps.append(MacroStep(kind, dict(params or {})))
