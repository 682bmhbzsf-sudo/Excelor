"""Lecture et écriture du format natif Mini-Excel (.mxl).

Structure d'une archive .mxl (ZIP) :
- manifest.json : métadonnées du classeur, version du format, ordre des feuilles
- sheets/sheet_<index>.json : données clairsemées, dimensions et métadonnées par feuille
"""

from __future__ import annotations

from datetime import datetime, timezone
import json
import os
from pathlib import Path
import tempfile
from typing import Any
import zipfile

from mini_excel.charts.chart_manager import ChartSpec
from mini_excel.core.cell import Cell
from mini_excel.core.conditional_format import ConditionalRule
from mini_excel.core.data_tools import recompute_hidden_rows
from mini_excel.core.macros import MacroDefinition
from mini_excel.core.workbook import Workbook
from mini_excel.core.worksheet import Worksheet

NATIVE_EXTENSION = ".mxl"
NATIVE_FORMAT_VERSION = "1.0"


class NativeFormatError(Exception):
    """Erreur levée lors de la lecture ou de l'écriture d'un fichier .mxl."""


def _serialize_sheet(sheet: Worksheet) -> dict[str, Any]:
    cells_payload: list[dict[str, Any]] = []
    for (row, col), cell in sorted(sheet.cells.items()):
        if cell.is_empty():
            continue
        entry = cell.to_dict()
        entry["row"] = row
        entry["col"] = col
        cells_payload.append(entry)

    payload: dict[str, Any] = {
        "name": sheet.name,
        "row_count": sheet.row_count,
        "col_count": sheet.col_count,
        "active_cell": list(sheet.active_cell),
        "col_widths": {str(k): v for k, v in sorted(sheet.col_widths.items())},
        "row_heights": {str(k): v for k, v in sorted(sheet.row_heights.items())},
        "cells": cells_payload,
    }
    if sheet.charts:
        payload["charts"] = [ch.to_dict() for ch in sheet.charts]
    if sheet.conditional_formats:
        payload["conditional_formats"] = [r.to_dict() for r in sheet.conditional_formats]
    if sheet.column_filters:
        payload["column_filters"] = {
            str(k): v for k, v in sorted(sheet.column_filters.items())
        }
    if sheet.merged_ranges:
        payload["merged_ranges"] = [list(rng) for rng in sheet.merged_ranges]
    return payload


def _deserialize_sheet(payload: dict[str, Any]) -> Worksheet:
    name = payload.get("name")
    if not isinstance(name, str) or not name.strip():
        raise NativeFormatError("Nom de feuille invalide dans l'archive.")

    row_count = int(payload.get("row_count", Worksheet.DEFAULT_ROW_COUNT))
    col_count = int(payload.get("col_count", Worksheet.DEFAULT_COL_COUNT))
    sheet = Worksheet(name=name, row_count=max(1, row_count), col_count=max(1, col_count))

    active_raw = payload.get("active_cell", [0, 0])
    if isinstance(active_raw, list) and len(active_raw) == 2:
        r, c = int(active_raw[0]), int(active_raw[1])
        sheet.active_cell = (max(0, min(r, sheet.row_count - 1)), max(0, min(c, sheet.col_count - 1)))

    for col_key, width in payload.get("col_widths", {}).items():
        sheet.set_col_width(int(col_key), int(width))

    for row_key, height in payload.get("row_heights", {}).items():
        sheet.set_row_height(int(row_key), int(height))

    for cell_entry in payload.get("cells", []):
        row = int(cell_entry["row"])
        col = int(cell_entry["col"])
        cell = Cell.from_dict(cell_entry)
        sheet.set_cell(row, col, cell)

    for chart_entry in payload.get("charts", []):
        sheet.charts.append(ChartSpec.from_dict(chart_entry))

    for cf_entry in payload.get("conditional_formats", []):
        sheet.conditional_formats.append(ConditionalRule.from_dict(cf_entry))

    for col_key, filter_spec in payload.get("column_filters", {}).items():
        if isinstance(filter_spec, dict):
            sheet.column_filters[int(col_key)] = dict(filter_spec)

    if sheet.column_filters:
        recompute_hidden_rows(sheet)

    for mr in payload.get("merged_ranges", []):
        if isinstance(mr, list) and len(mr) == 4:
            sheet.merged_ranges.append((int(mr[0]), int(mr[1]), int(mr[2]), int(mr[3])))

    return sheet


def save_workbook(workbook: Workbook, path: str | Path) -> Path:
    """Enregistre un classeur au format natif .mxl de manière atomique."""
    target = Path(path)
    if not target.suffix:
        target = target.with_suffix(NATIVE_EXTENSION)

    target.parent.mkdir(parents=True, exist_ok=True)

    sheet_entries: list[str] = []
    manifest = {
        "application": "Mini-Excel",
        "format_version": NATIVE_FORMAT_VERSION,
        "saved_at": datetime.now(timezone.utc).isoformat(),
        "active_sheet_index": workbook.active_sheet_index,
        "sheet_files": sheet_entries,
    }

    tmp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="wb",
            dir=str(target.parent),
            prefix=".mxl_tmp_",
            suffix=".zip",
            delete=False,
        ) as tmp_file:
            tmp_path = Path(tmp_file.name)

        with zipfile.ZipFile(tmp_path, mode="w", compression=zipfile.ZIP_DEFLATED) as archive:
            for idx, sheet in enumerate(workbook.sheets):
                sheet_rel_path = f"sheets/sheet_{idx}.json"
                sheet_entries.append(sheet_rel_path)
                sheet_json = json.dumps(_serialize_sheet(sheet), ensure_ascii=False, indent=2)
                archive.writestr(sheet_rel_path, sheet_json.encode("utf-8"))

            if workbook.macros:
                macros_payload = [m.to_dict() for m in workbook.macros]
                macros_json = json.dumps(macros_payload, ensure_ascii=False, indent=2)
                archive.writestr("macros.json", macros_json.encode("utf-8"))
                manifest["macros_file"] = "macros.json"

            manifest_json = json.dumps(manifest, ensure_ascii=False, indent=2)
            archive.writestr("manifest.json", manifest_json.encode("utf-8"))

        os.replace(tmp_path, target)
        tmp_path = None
    except OSError as exc:
        raise NativeFormatError(f"Impossible d'enregistrer le fichier '{target}': {exc}") from exc
    finally:
        if tmp_path is not None and tmp_path.exists():
            tmp_path.unlink(missing_ok=True)

    workbook.file_path = target
    workbook.modified = False
    return target


def load_workbook(path: str | Path) -> Workbook:
    """Charge un classeur depuis une archive .mxl."""
    source = Path(path)
    if not source.exists():
        raise NativeFormatError(f"Le fichier '{source}' est introuvable.")

    try:
        with zipfile.ZipFile(source, mode="r") as archive:
            if "manifest.json" not in archive.namelist():
                raise NativeFormatError("Archive .mxl invalide : manifest.json manquant.")

            manifest = json.loads(archive.read("manifest.json").decode("utf-8"))
            version = manifest.get("format_version")
            if version != NATIVE_FORMAT_VERSION:
                raise NativeFormatError(
                    f"Version de format non prise en charge : {version!r}."
                )

            sheet_files = manifest.get("sheet_files")
            if not isinstance(sheet_files, list) or not sheet_files:
                raise NativeFormatError("Aucune feuille trouvée dans le classeur.")

            sheets: list[Worksheet] = []
            for sheet_rel_path in sheet_files:
                if sheet_rel_path not in archive.namelist():
                    raise NativeFormatError(
                        f"Fichier de feuille manquant dans l'archive : {sheet_rel_path}"
                    )
                sheet_payload = json.loads(archive.read(sheet_rel_path).decode("utf-8"))
                sheets.append(_deserialize_sheet(sheet_payload))

            workbook = Workbook()
            workbook.sheets = sheets
            active_idx = int(manifest.get("active_sheet_index", 0))
            workbook.active_sheet_index = max(0, min(active_idx, len(sheets) - 1))
            macros_rel = manifest.get("macros_file") or (
                "macros.json" if "macros.json" in archive.namelist() else None
            )
            if macros_rel and macros_rel in archive.namelist():
                raw_macros = json.loads(archive.read(macros_rel).decode("utf-8"))
                if isinstance(raw_macros, list):
                    workbook.macros = [
                        MacroDefinition.from_dict(item)
                        for item in raw_macros
                        if isinstance(item, dict)
                    ]
            workbook.recalculate_all()
            workbook.file_path = source
            workbook.modified = False
            return workbook
    except zipfile.BadZipFile as exc:
        raise NativeFormatError(f"Le fichier '{source}' n'est pas une archive .mxl valide.") from exc
    except (KeyError, ValueError, TypeError, json.JSONDecodeError) as exc:
        raise NativeFormatError(f"Structure de fichier .mxl corrompue : {exc}") from exc
