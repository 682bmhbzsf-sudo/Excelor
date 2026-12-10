"""Exportation de classeurs Mini-Excel vers Excel (.xlsx) via OpenPyXL."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from mini_excel.core.cell import CellDataType
from mini_excel.core.style import CellStyle
from mini_excel.core.workbook import Workbook, col_index_to_letter
from mini_excel.fileio.xlsx_helpers import (
    XlsxFormatError,
    mini_formula_to_excel,
    mini_numfmt_to_excel,
)


def _import_openpyxl() -> Any:
    try:
        import openpyxl
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    except ImportError as exc:
        raise XlsxFormatError(
            "Le module 'openpyxl' est requis pour exporter au format .xlsx.\n"
            "Installez-le avec : pip install openpyxl"
        ) from exc
    return openpyxl, Alignment, Border, Font, PatternFill, Side


def _hex_to_argb(hex_color: str) -> str:
    clean = hex_color.strip().lstrip("#")
    if len(clean) == 6:
        return f"FF{clean.upper()}"
    return clean.upper()


def export_workbook_to_xlsx(workbook: Workbook, path: str | Path) -> tuple[Path, list[str]]:
    """Exporte un Workbook Mini-Excel au format .xlsx avec formules et styles."""
    openpyxl, Alignment, Border, Font, PatternFill, Side = _import_openpyxl()

    target = Path(path)
    if target.suffix.lower() != ".xlsx":
        target = target.with_suffix(".xlsx")
    target.parent.mkdir(parents=True, exist_ok=True)

    xl_wb = openpyxl.Workbook()
    # Supprime la feuille par défaut pour la recréer proprement
    default_ws = xl_wb.active
    xl_wb.remove(default_ws)

    warnings: list[str] = []

    for sheet in workbook.sheets:
        xl_ws = xl_wb.create_sheet(title=sheet.name[:31])
        if len(sheet.name) > 31:
            warnings.append(
                f"Nom de feuille tronqué à 31 caractères pour Excel : '{sheet.name}'."
            )

        for col_idx, width_px in sheet.col_widths.items():
            col_letter = col_index_to_letter(col_idx)
            xl_ws.column_dimensions[col_letter].width = max(5.0, round(width_px / 8.0, 2))

        for row_idx, height_px in sheet.row_heights.items():
            xl_ws.row_dimensions[row_idx + 1].height = max(12.0, round(height_px / 1.33, 2))

        for (r_idx, c_idx), cell in sheet.cells.items():
            if cell.is_empty():
                continue

            xl_cell = xl_ws.cell(row=r_idx + 1, column=c_idx + 1)

            if cell.data_type == CellDataType.FORMULA and isinstance(cell.raw_value, str):
                xl_cell.value = mini_formula_to_excel(cell.raw_value)
            elif cell.data_type != CellDataType.EMPTY:
                xl_cell.value = cell.raw_value

            style = CellStyle.from_dict(cell.style)
            if (
                style.font_family
                or style.font_size
                or style.bold
                or style.italic
                or style.underline
                or style.text_color
            ):
                xl_cell.font = Font(
                    name=style.font_family or "Calibri",
                    size=style.font_size or 11,
                    bold=style.bold,
                    italic=style.italic,
                    underline="single" if style.underline else None,
                    color=_hex_to_argb(style.text_color) if style.text_color else None,
                )

            if style.bg_color:
                argb = _hex_to_argb(style.bg_color)
                xl_cell.fill = PatternFill(
                    fill_type="solid",
                    start_color=argb,
                    end_color=argb,
                )

            if style.h_align or style.v_align:
                xl_cell.alignment = Alignment(
                    horizontal=style.h_align,
                    vertical="center" if style.v_align == "middle" else style.v_align,
                )

            if style.borders:
                sides: dict[str, Any] = {}
                for side_name in ("top", "bottom", "left", "right"):
                    spec = style.borders.get(side_name)
                    if spec:
                        st = spec.get("style", "thin")
                        xl_st = "medium" if st == "medium" else ("dashed" if st == "dashed" else "thin")
                        sides[side_name] = Side(
                            style=xl_st,
                            color=_hex_to_argb(spec.get("color", "#1e293b")),
                        )
                xl_cell.border = Border(**sides)

            if cell.number_format:
                xl_cell.number_format = mini_numfmt_to_excel(cell.number_format)

    try:
        xl_wb.save(str(target))
    except OSError as exc:
        raise XlsxFormatError(f"Impossible d'enregistrer '{target}' : {exc}") from exc

    return target, warnings
