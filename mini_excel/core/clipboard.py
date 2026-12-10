"""Gestion du presse-papiers de plages (copier, couper, coller, déplacer) pour Mini-Excel."""

from __future__ import annotations

from dataclasses import dataclass
from typing import TYPE_CHECKING

from mini_excel.core.cell import Cell, CellDataType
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
