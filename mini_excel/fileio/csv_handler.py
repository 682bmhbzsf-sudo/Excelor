"""Importation et exportation CSV avec gestion des séparateurs, encodages et guillemets."""

from __future__ import annotations

import csv
from dataclasses import dataclass
import io
from pathlib import Path

from mini_excel.core.workbook import Workbook
from mini_excel.core.worksheet import Worksheet


class CsvFormatError(Exception):
    """Erreur levée lors de l'importation ou l'exportation d'un fichier CSV."""


@dataclass(frozen=True, slots=True)
class CsvOptions:
    """Options d'importation / exportation CSV."""

    delimiter: str = "auto"  # "auto", ";", ",", "\t"
    encoding: str = "auto"   # "auto", "utf-8-sig", "utf-8", "cp1252", "latin-1"
    export_formulas: bool = False


_CANDIDATE_ENCODINGS = ("utf-8-sig", "utf-8", "cp1252", "latin-1")


def _read_text_with_encoding(path: Path, encoding: str) -> tuple[str, str]:
    if encoding != "auto":
        try:
            return path.read_text(encoding=encoding), encoding
        except (OSError, UnicodeDecodeError) as exc:
            raise CsvFormatError(
                f"Impossible de lire '{path.name}' avec l'encodage {encoding} : {exc}"
            ) from exc

    try:
        raw = path.read_bytes()
    except OSError as exc:
        raise CsvFormatError(f"Impossible d'ouvrir '{path}' : {exc}") from exc

    for enc in _CANDIDATE_ENCODINGS:
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError:
            continue
    raise CsvFormatError(f"Encodage du fichier '{path.name}' non reconnu.")


def detect_csv_delimiter(sample_text: str) -> str:
    """Détecte le séparateur le plus probable (';', ',' ou '\\t')."""
    if not sample_text.strip():
        return ";"
    try:
        dialect = csv.Sniffer().sniff(sample_text[:4096], delimiters=";,\t")
        if dialect.delimiter in (";", ",", "\t"):
            return dialect.delimiter
    except csv.Error:
        pass

    first_lines = [line for line in sample_text.splitlines()[:10] if line.strip()]
    sample = "\n".join(first_lines)
    counts = {sep: sample.count(sep) for sep in (";", ",", "\t")}
    best_sep = max(counts, key=lambda k: counts[k])
    return best_sep if counts[best_sep] > 0 else ";"


def import_csv_to_workbook(
    path: str | Path,
    options: CsvOptions | None = None,
) -> tuple[Workbook, list[str]]:
    """Importe un fichier CSV dans un nouveau classeur et retourne (Workbook, warnings)."""
    opts = options or CsvOptions()
    source = Path(path)
    if not source.exists():
        raise CsvFormatError(f"Le fichier CSV '{source}' est introuvable.")

    text, used_encoding = _read_text_with_encoding(source, opts.encoding)
    delimiter = (
        detect_csv_delimiter(text) if opts.delimiter == "auto" else opts.delimiter
    )

    wb = Workbook(initial_sheet_name=source.stem or "Feuille 1")
    sheet = wb.active_sheet
    warnings: list[str] = []

    reader = csv.reader(io.StringIO(text), delimiter=delimiter, quotechar='"')
    rows_data = list(reader)
    max_cols = max((len(r) for r in rows_data), default=1)
    sheet.row_count = max(Worksheet.DEFAULT_ROW_COUNT, len(rows_data) + 10)
    sheet.col_count = max(Worksheet.DEFAULT_COL_COUNT, max_cols + 5)

    for r_idx, row_values in enumerate(rows_data):
        for c_idx, raw_cell in enumerate(row_values):
            if raw_cell != "":
                sheet.set_cell_input(r_idx, c_idx, raw_cell)

    wb.recalculate_all()
    wb.modified = False
    wb.file_path = None
    if opts.encoding == "auto":
        warnings.append(
            f"Import CSV effectué (encodage : {used_encoding}, séparateur : {delimiter!r})."
        )
    return wb, warnings


def export_sheet_to_csv(
    sheet: Worksheet,
    path: str | Path,
    options: CsvOptions | None = None,
) -> Path:
    """Exporte une feuille vers un fichier CSV en respectant séparateur, encodage et guillemets."""
    opts = options or CsvOptions()
    target = Path(path)
    if not target.suffix:
        target = target.with_suffix(".csv")

    delimiter = ";" if opts.delimiter == "auto" else opts.delimiter
    encoding = "utf-8-sig" if opts.encoding == "auto" else opts.encoding

    max_row, max_col = sheet.used_bounds()
    target.parent.mkdir(parents=True, exist_ok=True)

    try:
        with target.open("w", encoding=encoding, newline="") as fh:
            writer = csv.writer(
                fh,
                delimiter=delimiter,
                quotechar='"',
                quoting=csv.QUOTE_MINIMAL,
                lineterminator="\n",
            )
            if max_row >= 0 and max_col >= 0:
                for r in range(max_row + 1):
                    row_out: list[str] = []
                    for c in range(max_col + 1):
                        cell = sheet.get_cell(r, c)
                        if cell is None:
                            row_out.append("")
                        elif opts.export_formulas and cell.is_formula():
                            row_out.append(str(cell.raw_value))
                        else:
                            row_out.append(cell.display_text())
                    writer.writerow(row_out)
    except (OSError, UnicodeEncodeError) as exc:
        raise CsvFormatError(f"Impossible d'exporter en CSV vers '{target}' : {exc}") from exc

    return target
