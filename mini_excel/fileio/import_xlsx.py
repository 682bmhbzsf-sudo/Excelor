"""Importation de classeurs Excel (.xlsx) via OpenPyXL."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from mini_excel.core.style import CellStyle
from mini_excel.core.workbook import Workbook
from mini_excel.core.worksheet import Worksheet
from mini_excel.fileio.xlsx_helpers import (
    XlsxFormatError,
    excel_color_to_hex,
    excel_formula_to_mini,
    excel_numfmt_to_mini,
)


def _import_openpyxl() -> Any:
    try:
        import openpyxl
    except ImportError as exc:
        raise XlsxFormatError(
            "Le module 'openpyxl' est requis pour importer des fichiers .xlsx.\n"
            "Installez-le avec : pip install openpyxl"
        ) from exc
    return openpyxl


def _extract_border_side(side: Any) -> dict[str, str] | None:
    if side is None or not getattr(side, "style", None):
        return None
    raw_style = str(side.style).lower()
    if raw_style in ("medium", "thick", "double"):
        mapped_style = "medium"
    elif raw_style in ("dashed", "dotted", "dashdot", "hair"):
        mapped_style = "dashed"
    else:
        mapped_style = "thin"
    color = excel_color_to_hex(getattr(side, "color", None)) or "#1e293b"
    return {"style": mapped_style, "color": color}


def import_xlsx_to_workbook(path: str | Path) -> tuple[Workbook, list[str]]:
    """Importe un fichier .xlsx dans un Workbook Mini-Excel.

    Retourne `(workbook, warnings)` en signalant clairement les fonctionnalités
    Excel non prises en charge (cellules fusionnées, graphiques externes, etc.).
    """
    openpyxl = _import_openpyxl()
    source = Path(path)
    if not source.exists():
        raise XlsxFormatError(f"Le fichier '{source}' est introuvable.")

    try:
        xl_wb = openpyxl.load_workbook(filename=str(source), data_only=False)
    except Exception as exc:
        raise XlsxFormatError(f"Impossible d'ouvrir le fichier XLSX '{source.name}' : {exc}") from exc

    warnings_set: set[str] = set()
    sheets: list[Worksheet] = []

    for xl_ws in xl_wb.worksheets:
        max_r = max(xl_ws.max_row or 1, 1)
        max_c = max(xl_ws.max_column or 1, 1)
        ws = Worksheet(
            name=xl_ws.title or f"Feuille {len(sheets) + 1}",
            row_count=max(Worksheet.DEFAULT_ROW_COUNT, max_r + 20),
            col_count=max(Worksheet.DEFAULT_COL_COUNT, max_c + 10),
        )

        # Signaler éléments non encore supportés
        if getattr(xl_ws, "merged_cells", None) and len(xl_ws.merged_cells.ranges) > 0:
            warnings_set.add(
                f"Feuille '{ws.name}' : {len(xl_ws.merged_cells.ranges)} plage(s) fusionnée(s) ignorée(s)."
            )
        if getattr(xl_ws, "_charts", None):
            warnings_set.add(
                f"Feuille '{ws.name}' : graphiques Excel non importés."
            )
        if getattr(xl_ws, "conditional_formatting", None) and len(xl_ws.conditional_formatting) > 0:
            warnings_set.add(
                f"Feuille '{ws.name}' : mises en forme conditionnelles ignorées (prévues à l'étape 5)."
            )

        # Largeurs de colonnes (approximation caractères Excel -> pixels)
        for col_letter, dim in xl_ws.column_dimensions.items():
            if dim.width:
                try:
                    col_idx = openpyxl.utils.column_index_from_string(col_letter) - 1
                    ws.set_col_width(col_idx, max(36, int(dim.width * 8)))
                except ValueError:
                    pass

        # Hauteurs de lignes (points -> pixels)
        for row_num, dim in xl_ws.row_dimensions.items():
            if dim.height:
                ws.set_row_height(int(row_num) - 1, max(18, int(dim.height * 1.33)))

        for xl_row in xl_ws.iter_rows():
            for xl_cell in xl_row:
                r_idx = xl_cell.row - 1
                c_idx = xl_cell.column - 1
                val = xl_cell.value

                if isinstance(val, str) and val.startswith("="):
                    converted_formula, f_warnings = excel_formula_to_mini(val)
                    warnings_set.update(f_warnings)
                    ws.set_cell_input(r_idx, c_idx, converted_formula)
                elif val is not None:
                    ws.set_cell_input(r_idx, c_idx, val)

                # Extraction des styles compatibles
                font = xl_cell.font
                fill = xl_cell.fill
                align = xl_cell.alignment
                border = xl_cell.border

                style = CellStyle()
                if font is not None:
                    if font.name:
                        style.font_family = str(font.name)
                    if font.size:
                        style.font_size = int(round(float(font.size)))
                    style.bold = bool(font.bold)
                    style.italic = bool(font.italic)
                    style.underline = bool(font.underline)
                    style.text_color = excel_color_to_hex(font.color)

                if fill is not None and getattr(fill, "fill_type", None) == "solid":
                    style.bg_color = excel_color_to_hex(fill.fgColor) or excel_color_to_hex(
                        fill.start_color
                    )

                if align is not None:
                    if align.horizontal in ("left", "center", "right"):
                        style.h_align = align.horizontal
                    if align.vertical in ("top", "center", "bottom"):
                        style.v_align = "middle" if align.vertical == "center" else align.vertical

                if border is not None:
                    borders: dict[str, dict[str, str]] = {}
                    for side_name in ("top", "bottom", "left", "right"):
                        spec = _extract_border_side(getattr(border, side_name, None))
                        if spec is not None:
                            borders[side_name] = spec
                    style.borders = borders

                num_fmt = excel_numfmt_to_mini(xl_cell.number_format)
                style_dict = style.to_dict()
                if style_dict:
                    ws.update_cell_style(r_idx, c_idx, **style_dict)
                if num_fmt is not None:
                    ws.set_cell_number_format(r_idx, c_idx, num_fmt)

        sheets.append(ws)

    xl_wb.close()

    workbook = Workbook()
    if sheets:
        workbook.sheets = sheets
    workbook.active_sheet_index = 0
    workbook.recalculate_all()
    workbook.file_path = None
    workbook.modified = False
    return workbook, sorted(warnings_set)
