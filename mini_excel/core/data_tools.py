"""Outils de traitement de données : tri cohérent, filtres, recherche et doublons."""

from __future__ import annotations

from datetime import date, datetime
from typing import TYPE_CHECKING, Any

from mini_excel.core.cell import Cell, CellDataType, FormulaError
from mini_excel.core.formula_parser import (
    FormulaSyntaxError,
    TokenType,
    _col_to_letters,
    parse_cell_ref_token,
    tokenize,
)

if TYPE_CHECKING:
    from mini_excel.core.workbook import Workbook
    from mini_excel.core.worksheet import Worksheet


def _rewrite_same_row_refs(formula: str, old_row: int, new_row: int) -> str:
    """Met à jour les références relatives pointant sur `old_row` vers `new_row` après un tri."""
    if old_row == new_row or not formula.strip().startswith("="):
        return formula
    try:
        tokens = tokenize(formula)
    except FormulaSyntaxError:
        return formula

    src = formula.strip()[1:]
    pieces: list[str] = []
    last_pos = 0
    in_other_sheet = False

    for tok in tokens:
        if tok.kind == TokenType.SHEET_PREFIX:
            in_other_sheet = True
            continue
        if tok.kind != TokenType.CELL_REF:
            in_other_sheet = False
            continue
        if in_other_sheet:
            in_other_sheet = False
            continue

        ref = parse_cell_ref_token(tok.value)
        if not ref.row_abs and ref.row == old_row:
            pieces.append(src[last_pos : tok.position])
            col_prefix = "$" if ref.col_abs else ""
            pieces.append(f"{col_prefix}{_col_to_letters(ref.col)}{new_row + 1}")
            last_pos = tok.position + len(tok.value)

    if last_pos == 0:
        return formula
    pieces.append(src[last_pos:])
    return "=" + "".join(pieces)


def _sort_key_for_cell(cell: Cell | None, mode: str) -> tuple[int, Any]:
    """Construit une clé de tri (0 pour valeur présente, 1 pour vide)."""
    if cell is None or cell.is_empty() or cell.value is None:
        return (1, "")

    val = cell.value
    if isinstance(val, FormulaError):
        return (0, (2, val.code))

    if mode == "numeric":
        if isinstance(val, (int, float)) and not isinstance(val, bool):
            return (0, (0, float(val)))
        if isinstance(val, (date, datetime)):
            return (0, (0, float(val.toordinal())))
        try:
            return (0, (0, float(str(val).strip().replace(",", "."))))
        except ValueError:
            return (0, (1, str(val).casefold()))

    if mode == "alpha":
        return (0, cell.display_text().casefold())

    # mode == "auto"
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return (0, (0, float(val)))
    if isinstance(val, (date, datetime)):
        return (0, (1, val.toordinal()))
    if isinstance(val, bool):
        return (0, (2, 1 if val else 0))
    return (0, (3, cell.display_text().casefold()))


def sort_worksheet_rows(
    sheet: Worksheet,
    key_col: int,
    *,
    ascending: bool = True,
    start_row: int = 0,
    end_row: int | None = None,
    min_col: int = 0,
    max_col: int | None = None,
    mode: str = "auto",
) -> int:
    """Trie les lignes [start_row..end_row] selon `key_col` en gardant la cohérence des lignes.

    Les lignes vides sur la colonne clé restent placées en bas de la plage.
    Retourne le nombre de lignes déplacées.
    """
    used_r, used_c = sheet.used_bounds()
    if used_r < 0:
        return 0

    eff_end_row = used_r if end_row is None else min(end_row, sheet.row_count - 1)
    eff_max_col = max(used_c, key_col) if max_col is None else min(max_col, sheet.col_count - 1)
    if start_row > eff_end_row or key_col < min_col or key_col > eff_max_col:
        return 0

    non_empty_rows: list[tuple[int, tuple[int, Any], dict[int, Cell]]] = []
    empty_rows: list[tuple[int, dict[int, Cell]]] = []

    for r in range(start_row, eff_end_row + 1):
        row_cells: dict[int, Cell] = {}
        for c in range(min_col, eff_max_col + 1):
            cell = sheet.cells.get((r, c))
            if cell is not None:
                row_cells[c] = cell

        key_cell = row_cells.get(key_col)
        sort_k = _sort_key_for_cell(key_cell, mode)
        if sort_k[0] == 1:
            empty_rows.append((r, row_cells))
        else:
            non_empty_rows.append((r, sort_k[1], row_cells))

    non_empty_rows.sort(key=lambda item: item[1], reverse=not ascending)

    ordered: list[tuple[int, dict[int, Cell]]] = [
        (orig_r, cells) for orig_r, _, cells in non_empty_rows
    ] + empty_rows

    # Nettoie la plage avant réécriture
    for r in range(start_row, eff_end_row + 1):
        for c in range(min_col, eff_max_col + 1):
            sheet.cells.pop((r, c), None)

    moved = 0
    for offset, (orig_r, row_cells) in enumerate(ordered):
        new_r = start_row + offset
        if new_r != orig_r:
            moved += 1
        for c, cell in row_cells.items():
            if cell.data_type == CellDataType.FORMULA and isinstance(cell.raw_value, str):
                cell.raw_value = _rewrite_same_row_refs(cell.raw_value, orig_r, new_r)
            sheet.cells[(new_r, c)] = cell

    return moved


def recompute_hidden_rows(sheet: Worksheet) -> set[int]:
    """Recalcule `sheet.hidden_rows` à partir de `sheet.column_filters`."""
    if not sheet.column_filters:
        sheet.hidden_rows.clear()
        return sheet.hidden_rows

    max_row, _ = sheet.used_bounds()
    hidden: set[int] = set()
    if max_row < 0:
        sheet.hidden_rows = hidden
        return hidden

    for r in range(max_row + 1):
        for col_idx, filter_spec in sheet.column_filters.items():
            header_row = int(filter_spec.get("header_row", 0))
            if r <= header_row:
                continue
            cell = sheet.get_cell(r, col_idx)
            disp = cell.display_text() if cell is not None else ""

            allowed = filter_spec.get("allowed_values")
            if allowed is not None and disp not in allowed:
                hidden.add(r)
                break

            contains = filter_spec.get("contains")
            if contains and contains.casefold() not in disp.casefold():
                hidden.add(r)
                break

    sheet.hidden_rows = hidden
    return hidden


def apply_column_filter(
    sheet: Worksheet,
    col: int,
    *,
    allowed_values: set[str] | None = None,
    contains_text: str | None = None,
    header_row: int = 0,
) -> set[int]:
    """Applique un filtre sur la colonne `col` et retourne l'ensemble des lignes masquées."""
    if allowed_values is None and not contains_text:
        sheet.column_filters.pop(col, None)
    else:
        spec: dict[str, Any] = {"header_row": header_row}
        if allowed_values is not None:
            spec["allowed_values"] = sorted(allowed_values)
        if contains_text:
            spec["contains"] = contains_text
        sheet.column_filters[col] = spec
    return recompute_hidden_rows(sheet)


def clear_all_filters(sheet: Worksheet) -> None:
    """Supprime tous les filtres actifs de la feuille."""
    sheet.column_filters.clear()
    sheet.hidden_rows.clear()


def distinct_column_values(sheet: Worksheet, col: int, start_row: int = 1) -> list[str]:
    """Retourne les valeurs affichées distinctes d'une colonne à partir de `start_row`."""
    max_row, _ = sheet.used_bounds()
    if max_row < start_row:
        return []
    values: set[str] = set()
    for r in range(start_row, max_row + 1):
        cell = sheet.get_cell(r, col)
        values.add(cell.display_text() if cell is not None else "")
    return sorted(values, key=lambda s: (s == "", s.casefold()))


def find_cells(
    workbook: Workbook,
    query: str,
    *,
    case_sensitive: bool = False,
    match_entire_cell: bool = False,
    search_all_sheets: bool = False,
) -> list[tuple[int, int, int]]:
    """Recherche une chaîne dans les cellules et retourne [(sheet_idx, row, col)]."""
    if not query:
        return []

    needle = query if case_sensitive else query.casefold()
    results: list[tuple[int, int, int]] = []

    sheet_indices = (
        range(len(workbook.sheets))
        if search_all_sheets
        else [workbook.active_sheet_index]
    )

    for s_idx in sheet_indices:
        sheet = workbook.sheets[s_idx]
        for (r, c), cell in sorted(sheet.cells.items()):
            if cell.is_empty():
                continue
            candidates = [cell.display_text()]
            if cell.is_formula():
                candidates.append(cell.edit_text())

            matched = False
            for text in candidates:
                hay = text if case_sensitive else text.casefold()
                if match_entire_cell:
                    if hay == needle:
                        matched = True
                        break
                elif needle in hay:
                    matched = True
                    break
            if matched:
                results.append((s_idx, r, c))

    return results


def remove_duplicate_rows(
    sheet: Worksheet,
    key_cols: list[int],
    *,
    start_row: int = 0,
    end_row: int | None = None,
) -> int:
    """Supprime les lignes en double sur `key_cols` en conservant la première occurrence.

    Retourne le nombre de lignes supprimées.
    """
    used_r, _ = sheet.used_bounds()
    if used_r < start_row or not key_cols:
        return 0

    eff_end = used_r if end_row is None else min(end_row, sheet.row_count - 1)
    seen: set[tuple[str, ...]] = set()
    rows_to_delete: list[int] = []

    for r in range(start_row, eff_end + 1):
        # Ignore les lignes totalement vides sur les colonnes clés
        key_parts = tuple(sheet.get_display_text(r, c) for c in key_cols)
        if all(part == "" for part in key_parts):
            continue
        if key_parts in seen:
            rows_to_delete.append(r)
        else:
            seen.add(key_parts)

    # Suppression du bas vers le haut pour conserver la validité des indices
    for r in reversed(rows_to_delete):
        sheet.delete_row(r)

    return len(rows_to_delete)
