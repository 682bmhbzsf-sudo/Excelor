"""Gestion du presse-papiers de plages (copier, couper, coller, déplacer) pour Mini-Excel."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, timedelta
import re
from typing import TYPE_CHECKING

from mini_excel.core.cell import Cell, CellDataType, format_scalar_value
from mini_excel.core.formula_parser import shift_formula_by_offset

if TYPE_CHECKING:
    from mini_excel.core.workbook import Workbook
    from mini_excel.core.worksheet import Worksheet


@dataclass(slots=True)
class ClipboardBuffer:
    """Tampon interne conservant cellules, styles, formats et coordonnées d'origine."""

    cells: dict[tuple[int, int], Cell]
    height: int
    width: int
    origin_row: int
    origin_col: int
    source_sheet_index: int
    is_cut: bool = False
    tsv_text: str = ""


def cells_to_tsv(sheet: Worksheet, r1: int, c1: int, r2: int, c2: int) -> str:
    """Sérialise une plage rectangulaire en texte tabulé (TSV) pour le presse-papiers système."""
    r1, r2 = min(r1, r2), max(r1, r2)
    c1, c2 = min(c1, c2), max(c1, c2)
    lines: list[str] = []
    for r in range(r1, r2 + 1):
        row_vals = [sheet.get_display_text(r, c) for c in range(c1, c2 + 1)]
        lines.append("\t".join(row_vals))
    return "\n".join(lines)


def copy_range(
    workbook: Workbook,
    r1: int,
    c1: int,
    r2: int,
    c2: int,
    *,
    sheet_index: int | None = None,
    is_cut: bool = False,
) -> ClipboardBuffer:
    """Copie (ou prépare pour couper) une plage rectangulaire dans un ClipboardBuffer."""
    s_idx = workbook.active_sheet_index if sheet_index is None else sheet_index
    sheet = workbook.sheets[s_idx]
    r1, r2 = min(r1, r2), max(r1, r2)
    c1, c2 = min(c1, c2), max(c1, c2)

    captured: dict[tuple[int, int], Cell] = {}
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = sheet.get_cell(r, c)
            if cell is not None and not cell.is_empty():
                captured[(r - r1, c - c1)] = cell.clone()

    return ClipboardBuffer(
        cells=captured,
        height=r2 - r1 + 1,
        width=c2 - c1 + 1,
        origin_row=r1,
        origin_col=c1,
        source_sheet_index=s_idx,
        is_cut=is_cut,
        tsv_text=cells_to_tsv(sheet, r1, c1, r2, c2),
    )


def cut_range(
    workbook: Workbook,
    r1: int,
    c1: int,
    r2: int,
    c2: int,
    *,
    sheet_index: int | None = None,
) -> ClipboardBuffer:
    """Prépare un découpage de plage (la source est effacée au moment du collage)."""
    return copy_range(workbook, r1, c1, r2, c2, sheet_index=sheet_index, is_cut=True)


def paste_clipboard(
    workbook: Workbook,
    buffer: ClipboardBuffer,
    target_r1: int,
    target_c1: int,
    target_r2: int | None = None,
    target_c2: int | None = None,
    *,
    sheet_index: int | None = None,
) -> list[tuple[int, int]]:
    """Colle un ClipboardBuffer à la destination en décalant les formules relatives.

    - Si le tampon fait 1×1 et que la sélection cible est plus grande, remplit toute la sélection.
    - Si `buffer.is_cut` est True, vide les cellules d'origine et repasse `is_cut` à False.
    """
    dst_idx = workbook.active_sheet_index if sheet_index is None else sheet_index
    dst_sheet = workbook.sheets[dst_idx]
    touched: set[tuple[int, int]] = set()

    # Effacement préalable si couper
    was_cut = buffer.is_cut
    if was_cut:
        src_sheet = workbook.sheets[buffer.source_sheet_index]
        for dr in range(buffer.height):
            for dc in range(buffer.width):
                sr = buffer.origin_row + dr
                sc = buffer.origin_col + dc
                if src_sheet.get_cell(sr, sc) is not None:
                    src_sheet.set_cell(sr, sc, None)
                    if buffer.source_sheet_index == dst_idx:
                        touched.add((sr, sc))
        buffer.is_cut = False

    # Remplissage si copie d'une seule cellule sur une plage multi-cellules
    fill_multi = (
        buffer.height == 1
        and buffer.width == 1
        and target_r2 is not None
        and target_c2 is not None
        and (target_r2 > target_r1 or target_c2 > target_c1)
    )

    if fill_multi:
        assert target_r2 is not None and target_c2 is not None
        r_start, r_end = min(target_r1, target_r2), max(target_r1, target_r2)
        c_start, c_end = min(target_c1, target_c2), max(target_c1, target_c2)
        src_cell = buffer.cells.get((0, 0))
        for dst_r in range(r_start, r_end + 1):
            for dst_c in range(c_start, c_end + 1):
                if src_cell is None:
                    dst_sheet.set_cell(dst_r, dst_c, None)
                else:
                    cloned = src_cell.clone()
                    if (
                        not was_cut
                        and cloned.data_type == CellDataType.FORMULA
                        and isinstance(cloned.raw_value, str)
                    ):
                        cloned.raw_value = shift_formula_by_offset(
                            cloned.raw_value,
                            dst_r - buffer.origin_row,
                            dst_c - buffer.origin_col,
                        )
                    dst_sheet.set_cell(dst_r, dst_c, cloned)
                touched.add((dst_r, dst_c))
    else:
        row_delta = target_r1 - buffer.origin_row
        col_delta = target_c1 - buffer.origin_col
        for dr in range(buffer.height):
            for dc in range(buffer.width):
                dst_r = target_r1 + dr
                dst_c = target_c1 + dc
                src_cell = buffer.cells.get((dr, dc))
                if src_cell is None:
                    dst_sheet.set_cell(dst_r, dst_c, None)
                else:
                    cloned = src_cell.clone()
                    if (
                        not was_cut
                        and cloned.data_type == CellDataType.FORMULA
                        and isinstance(cloned.raw_value, str)
                    ):
                        cloned.raw_value = shift_formula_by_offset(
                            cloned.raw_value,
                            row_delta,
                            col_delta,
                        )
                    dst_sheet.set_cell(dst_r, dst_c, cloned)
                touched.add((dst_r, dst_c))

    workbook.recalculate_all()
    workbook.modified = True
    return sorted(touched)


def paste_tsv_text(
    workbook: Workbook,
    tsv_text: str,
    target_r: int,
    target_c: int,
    *,
    sheet_index: int | None = None,
) -> list[tuple[int, int]]:
    """Colle du texte tabulé provenant d'un presse-papiers externe."""
    if not tsv_text:
        return []
    dst_idx = workbook.active_sheet_index if sheet_index is None else sheet_index
    dst_sheet = workbook.sheets[dst_idx]
    lines = tsv_text.splitlines()
    touched: list[tuple[int, int]] = []
    for dr, line in enumerate(lines):
        cols = line.split("\t")
        for dc, val in enumerate(cols):
            r = target_r + dr
            c = target_c + dc
            dst_sheet.set_cell_input(r, c, val)
            touched.append((r, c))

    workbook.recalculate_all()
    workbook.modified = True
    return touched


def move_range(
    workbook: Workbook,
    src_r1: int,
    src_c1: int,
    src_r2: int,
    src_c2: int,
    dst_r1: int,
    dst_c1: int,
    *,
    sheet_index: int | None = None,
) -> list[tuple[int, int]]:
    """Déplace une plage (glisser-déposer) vers une nouvelle position sur la même feuille."""
    s_idx = workbook.active_sheet_index if sheet_index is None else sheet_index
    buf = cut_range(workbook, src_r1, src_c1, src_r2, src_c2, sheet_index=s_idx)
    return paste_clipboard(workbook, buf, dst_r1, dst_c1, sheet_index=s_idx)


_TRAILING_INT_RE = re.compile(r"^(.*?)(\d+)$")


def _normalize_number(value: float, prefer_int: bool) -> int | float:
    rounded = round(value, 12)
    if prefer_int and float(rounded).is_integer():
        return int(round(rounded))
    if float(rounded).is_integer():
        return int(round(rounded))
    return rounded


def _is_numeric_cell(cell: Cell | None) -> bool:
    return (
        cell is not None
        and cell.data_type == CellDataType.NUMBER
        and isinstance(cell.value, (int, float))
        and not isinstance(cell.value, bool)
    )


def _is_date_cell(cell: Cell | None) -> bool:
    return (
        cell is not None
        and cell.data_type == CellDataType.DATE
        and isinstance(cell.value, date)
    )


def _build_autofill_cell(
    src_cells: list[tuple[int, int, Cell | None]],
    dst_r: int,
    dst_c: int,
    step_offset: int,
    *,
    copy_only: bool = False,
) -> Cell | None:
    """Calcule la cellule cible à l'étape `step_offset` (>0 vers bas/droite, <0 vers haut/gauche)."""
    m = len(src_cells)
    if m == 0 or all(c is None or c.is_empty() for _, _, c in src_cells):
        return None

    idx = (step_offset - 1) % m if step_offset > 0 else step_offset % m
    tmpl_r, tmpl_c, tmpl = src_cells[idx]
    if tmpl is None or tmpl.is_empty():
        return None

    cloned = tmpl.clone()
    row_delta = dst_r - tmpl_r
    col_delta = dst_c - tmpl_c

    if copy_only:
        if cloned.data_type == CellDataType.FORMULA and isinstance(cloned.raw_value, str):
            cloned.raw_value = shift_formula_by_offset(cloned.raw_value, row_delta, col_delta)
        return cloned

    # Série numérique (1 cellule -> +1 par pas ; 2+ cellules -> pas arithmétique détecté)
    if all(_is_numeric_cell(c) for _, _, c in src_cells):
        nums = [float(c.value) for _, _, c in src_cells if c is not None and isinstance(c.value, (int, float))]
        prefer_int = all(
            c is not None and isinstance(c.value, int) and not isinstance(c.value, bool)
            for _, _, c in src_cells
        )
        if m == 1:
            step = 1.0
            base = nums[0]
            new_val = _normalize_number(base + step * step_offset, prefer_int)
        else:
            step = (nums[-1] - nums[0]) / (m - 1)
            anchor = nums[-1] if step_offset > 0 else nums[0]
            new_val = _normalize_number(anchor + step * step_offset, prefer_int and float(step).is_integer())
        cloned.raw_value = new_val
        cloned.value = new_val
        cloned.data_type = CellDataType.NUMBER
        return cloned

    # Série de dates (1 cellule -> +1 jour ; 2+ cellules -> pas détecté en jours)
    if all(_is_date_cell(c) for _, _, c in src_cells):
        dates = [c.value for _, _, c in src_cells if c is not None and isinstance(c.value, date)]
        if m == 1:
            day_step = 1
            anchor_date = dates[0]
        else:
            day_step = round((dates[-1] - dates[0]).days / (m - 1))
            anchor_date = dates[-1] if step_offset > 0 else dates[0]
        new_date = anchor_date + timedelta(days=day_step * step_offset)
        cloned.raw_value = new_date
        cloned.value = new_date
        cloned.data_type = CellDataType.DATE
        return cloned

    # Formule : recopie avec décalage des références relatives
    if cloned.data_type == CellDataType.FORMULA and isinstance(cloned.raw_value, str):
        cloned.raw_value = shift_formula_by_offset(cloned.raw_value, row_delta, col_delta)
        return cloned

    # Texte suffixé par un nombre (ex: "Ligne 1" -> "Ligne 2") pour source unitaire
    if m == 1 and cloned.data_type == CellDataType.TEXT and isinstance(cloned.value, str):
        match = _TRAILING_INT_RE.match(cloned.value)
        if match:
            prefix, digits = match.groups()
            next_num = int(digits) + step_offset
            if next_num >= 0:
                formatted = str(next_num).zfill(len(digits)) if digits.startswith("0") else str(next_num)
                new_text = f"{prefix}{formatted}"
                cloned.raw_value = new_text
                cloned.value = new_text
                return cloned

    return cloned


def autofill_range(
    workbook: Workbook,
    src_r1: int,
    src_c1: int,
    src_r2: int,
    src_c2: int,
    dst_r1: int,
    dst_c1: int,
    dst_r2: int,
    dst_c2: int,
    *,
    sheet_index: int | None = None,
    copy_only: bool = False,
) -> list[tuple[int, int]]:
    """Remplit automatiquement une plage étendue depuis la sélection source.

    - Pour une cellule numérique (ex. 1), tirer vers le bas ou la droite ajoute +1 à chaque cellule.
    - Pour 2+ cellules numériques, prolonge le pas arithmétique détecté.
    - Pour des dates, incrémente par jour (ou pas détecté).
    - Pour des formules, recopie en décalant les références relatives.
    """
    s_idx = workbook.active_sheet_index if sheet_index is None else sheet_index
    sheet = workbook.sheets[s_idx]

    sr1, sr2 = min(src_r1, src_r2), max(src_r1, src_r2)
    sc1, sc2 = min(src_c1, src_c2), max(src_c1, src_c2)
    dr1, dr2 = min(dst_r1, dst_r2), max(dst_r1, dst_r2)
    dc1, dc2 = min(dst_c1, dst_c2), max(dst_c1, dst_c2)

    touched: list[tuple[int, int]] = []

    if dr2 > sr2 and dr1 == sr1 and dc1 == sc1 and dc2 == sc2:
        # Extension vers le bas
        for c in range(sc1, sc2 + 1):
            src_cells = [(r, c, sheet.get_cell(r, c)) for r in range(sr1, sr2 + 1)]
            for step, r in enumerate(range(sr2 + 1, dr2 + 1), start=1):
                new_cell = _build_autofill_cell(src_cells, r, c, step, copy_only=copy_only)
                sheet.set_cell(r, c, new_cell)
                touched.append((r, c))
    elif dr1 < sr1 and dr2 == sr2 and dc1 == sc1 and dc2 == sc2:
        # Extension vers le haut
        for c in range(sc1, sc2 + 1):
            src_cells = [(r, c, sheet.get_cell(r, c)) for r in range(sr1, sr2 + 1)]
            for step, r in enumerate(range(sr1 - 1, dr1 - 1, -1), start=1):
                new_cell = _build_autofill_cell(src_cells, r, c, -step, copy_only=copy_only)
                sheet.set_cell(r, c, new_cell)
                touched.append((r, c))
    elif dc2 > sc2 and dc1 == sc1 and dr1 == sr1 and dr2 == sr2:
        # Extension vers la droite
        for r in range(sr1, sr2 + 1):
            src_cells = [(r, c, sheet.get_cell(r, c)) for c in range(sc1, sc2 + 1)]
            for step, c in enumerate(range(sc2 + 1, dc2 + 1), start=1):
                new_cell = _build_autofill_cell(src_cells, r, c, step, copy_only=copy_only)
                sheet.set_cell(r, c, new_cell)
                touched.append((r, c))
    elif dc1 < sc1 and dc2 == sc2 and dr1 == sr1 and dr2 == sr2:
        # Extension vers la gauche
        for r in range(sr1, sr2 + 1):
            src_cells = [(r, c, sheet.get_cell(r, c)) for c in range(sc1, sc2 + 1)]
            for step, c in enumerate(range(sc1 - 1, dc1 - 1, -1), start=1):
                new_cell = _build_autofill_cell(src_cells, r, c, -step, copy_only=copy_only)
                sheet.set_cell(r, c, new_cell)
                touched.append((r, c))

    if touched:
        workbook.recalculate_all()
        workbook.modified = True
    return sorted(touched)


def preview_autofill_last_value(
    sheet: Worksheet,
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
) -> str | None:
    """Retourne un aperçu texte de la dernière valeur générée lors du glissement."""
    sr1, sr2 = min(src_r1, src_r2), max(src_r1, src_r2)
    sc1, sc2 = min(src_c1, src_c2), max(src_c1, src_c2)
    dr1, dr2 = min(dst_r1, dst_r2), max(dst_r1, dst_r2)
    dc1, dc2 = min(dst_c1, dst_c2), max(dst_c1, dst_c2)

    cell: Cell | None = None
    if dr2 > sr2 and dr1 == sr1 and dc1 == sc1 and dc2 == sc2:
        src_cells = [(r, sc1, sheet.get_cell(r, sc1)) for r in range(sr1, sr2 + 1)]
        cell = _build_autofill_cell(src_cells, dr2, sc1, dr2 - sr2, copy_only=copy_only)
    elif dr1 < sr1 and dr2 == sr2 and dc1 == sc1 and dc2 == sc2:
        src_cells = [(r, sc1, sheet.get_cell(r, sc1)) for r in range(sr1, sr2 + 1)]
        cell = _build_autofill_cell(src_cells, dr1, sc1, -(sr1 - dr1), copy_only=copy_only)
    elif dc2 > sc2 and dc1 == sc1 and dr1 == sr1 and dr2 == sr2:
        src_cells = [(sr1, c, sheet.get_cell(sr1, c)) for c in range(sc1, sc2 + 1)]
        cell = _build_autofill_cell(src_cells, sr1, dc2, dc2 - sc2, copy_only=copy_only)
    elif dc1 < sc1 and dc2 == sc2 and dr1 == sr1 and dr2 == sr2:
        src_cells = [(sr1, c, sheet.get_cell(sr1, c)) for c in range(sc1, sc2 + 1)]
        cell = _build_autofill_cell(src_cells, sr1, dc1, -(sc1 - dc1), copy_only=copy_only)

    if cell is None:
        return None
    if cell.data_type == CellDataType.FORMULA:
        return str(cell.raw_value)
    return format_scalar_value(cell.value)

