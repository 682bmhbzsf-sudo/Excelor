"""Modèle de cellule, détection de type et représentation des erreurs de formule."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime
from enum import Enum
import re
from typing import Any


class CellDataType(str, Enum):
    """Types de contenu pris en charge par une cellule."""

    EMPTY = "empty"
    NUMBER = "number"
    TEXT = "text"
    BOOLEAN = "boolean"
    DATE = "date"
    FORMULA = "formula"


@dataclass(frozen=True, slots=True)
class FormulaError:
    """Représente une erreur d'évaluation de formule (sans exception fatale)."""

    code: str
    message: str

    def __str__(self) -> str:
        return self.code


CellScalar = int | float | str | bool | date | FormulaError | None

_INT_RE = re.compile(r"^[+-]?\d+$")
_FLOAT_DOT_RE = re.compile(r"^[+-]?(?:\d+\.\d*|\.\d+|\d+(?:[eE][+-]?\d+)|\d+\.\d+[eE][+-]?\d+)$")
_FLOAT_COMMA_RE = re.compile(r"^[+-]?(?:\d+,\d+|,\d+)$")
_ISO_DATE_RE = re.compile(r"^(\d{4})-(\d{2})-(\d{2})$")
_FR_DATE_RE = re.compile(r"^(\d{2})/(\d{2})/(\d{4})$")


def parse_input_value(raw_input: Any) -> tuple[CellScalar, CellDataType]:
    """Convertit une saisie brute en valeur typée et type de cellule."""
    if raw_input is None:
        return None, CellDataType.EMPTY

    if isinstance(raw_input, FormulaError):
        return raw_input, CellDataType.FORMULA

    if isinstance(raw_input, bool):
        return raw_input, CellDataType.BOOLEAN

    if isinstance(raw_input, (int, float)):
        return raw_input, CellDataType.NUMBER

    if isinstance(raw_input, datetime):
        return raw_input.date(), CellDataType.DATE

    if isinstance(raw_input, date):
        return raw_input, CellDataType.DATE

    text = str(raw_input)
    if text == "":
        return None, CellDataType.EMPTY

    stripped = text.strip()
    if stripped == "":
        return None, CellDataType.EMPTY

    if stripped.startswith("="):
        return text, CellDataType.FORMULA

    upper = stripped.upper()
    if upper in ("VRAI", "TRUE"):
        return True, CellDataType.BOOLEAN
    if upper in ("FAUX", "FALSE"):
        return False, CellDataType.BOOLEAN

    if _INT_RE.match(stripped):
        return int(stripped), CellDataType.NUMBER

    if _FLOAT_DOT_RE.match(stripped):
        return float(stripped), CellDataType.NUMBER

    if _FLOAT_COMMA_RE.match(stripped):
        return float(stripped.replace(",", ".")), CellDataType.NUMBER

    iso_match = _ISO_DATE_RE.match(stripped)
    if iso_match:
        year, month, day = map(int, iso_match.groups())
        try:
            return date(year, month, day), CellDataType.DATE
        except ValueError:
            pass

    fr_match = _FR_DATE_RE.match(stripped)
    if fr_match:
        day, month, year = map(int, fr_match.groups())
        try:
            return date(year, month, day), CellDataType.DATE
        except ValueError:
            pass

    return text, CellDataType.TEXT


def format_scalar_value(value: CellScalar) -> str:
    """Formate une valeur scalaire (littérale ou calculée) pour l'affichage."""
    if value is None:
        return ""
    if isinstance(value, FormulaError):
        return value.code
    if isinstance(value, bool):
        return "VRAI" if value else "FAUX"
    if isinstance(value, datetime):
        return value.date().strftime("%d/%m/%Y")
    if isinstance(value, date):
        return value.strftime("%d/%m/%Y")
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return f"{value:g}"
    return str(value)


@dataclass(slots=True)
class Cell:
    """Représente une cellule dans une feuille de calcul."""

    raw_value: CellScalar = None
    value: CellScalar = None
    data_type: CellDataType = CellDataType.EMPTY
    number_format: str | None = None
    style: dict[str, Any] = field(default_factory=dict)

    @classmethod
    def from_input(cls, raw_input: Any) -> Cell:
        """Construit une cellule à partir d'une saisie utilisateur."""
        parsed_value, data_type = parse_input_value(raw_input)
        return cls(
            raw_value=parsed_value,
            value=parsed_value,
            data_type=data_type,
        )

    def is_empty(self) -> bool:
        """Indique si la cellule est vide et sans style personnalisé."""
        return (
            self.data_type == CellDataType.EMPTY
            and self.raw_value is None
            and not self.style
            and self.number_format is None
        )

    def is_formula(self) -> bool:
        """Indique si la cellule contient une formule."""
        return self.data_type == CellDataType.FORMULA

    def error_message(self) -> str | None:
        """Retourne le message d'erreur si la valeur calculée est une FormulaError."""
        if isinstance(self.value, FormulaError):
            return self.value.message
        return None

    def display_text(self) -> str:
        """Texte affiché dans la grille du tableur."""
        if self.data_type == CellDataType.EMPTY or self.value is None:
            return ""
        from mini_excel.core.style import format_cell_value

        return format_cell_value(self.value, self.number_format)

    def edit_text(self) -> str:
        """Texte brut affiché lors de l'édition et dans la barre de formule."""
        if self.data_type == CellDataType.EMPTY or self.raw_value is None:
            return ""
        if self.data_type == CellDataType.FORMULA:
            return str(self.raw_value)
        return format_scalar_value(self.raw_value)

    def clone(self) -> Cell:
        """Retourne une copie indépendante de la cellule."""
        return Cell(
            raw_value=self.raw_value,
            value=self.value,
            data_type=self.data_type,
            number_format=self.number_format,
            style=dict(self.style),
        )

    def to_dict(self) -> dict[str, Any]:
        """Sérialise la cellule en dictionnaire compatible JSON."""
        serialized_raw: Any = self.raw_value
        if isinstance(self.raw_value, date):
            serialized_raw = self.raw_value.isoformat()
        elif isinstance(self.raw_value, FormulaError):
            serialized_raw = self.raw_value.code
        data: dict[str, Any] = {
            "raw_value": serialized_raw,
            "data_type": self.data_type.value,
        }
        if self.number_format is not None:
            data["number_format"] = self.number_format
        if self.style:
            data["style"] = dict(self.style)
        return data

    @classmethod
    def from_dict(cls, payload: dict[str, Any]) -> Cell:
        """Reconstruit une cellule depuis un dictionnaire sérialisé."""
        dtype_raw = payload.get("data_type", CellDataType.EMPTY.value)
        data_type = CellDataType(dtype_raw)
        raw_value = payload.get("raw_value")

        if data_type == CellDataType.DATE and isinstance(raw_value, str):
            raw_value = date.fromisoformat(raw_value)
        elif data_type == CellDataType.EMPTY:
            raw_value = None

        return cls(
            raw_value=raw_value,
            value=raw_value,
            data_type=data_type,
            number_format=payload.get("number_format"),
            style=dict(payload.get("style", {})),
        )
