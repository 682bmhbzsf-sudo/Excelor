"""Règles et évaluation de mise en forme conditionnelle (MFC)."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any

from mini_excel.core.cell import CellScalar, FormulaError, format_scalar_value

VALID_CF_OPERATORS: list[tuple[str, str]] = [
    ("gt", "Supérieur à (>)"),
    ("gte", "Supérieur ou égal à (>=)"),
    ("lt", "Inférieur à (<)"),
    ("lte", "Inférieur ou égal à (<=)"),
    ("eq", "Égal à (=)"),
    ("neq", "Différent de (<>)"),
    ("between", "Compris entre"),
    ("contains", "Contient le texte"),
    ("not_contains", "Ne contient pas"),
    ("equals_text", "Texte exactement égal à"),
]


def _try_float(val: Any) -> float | None:
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return float(val)
    if isinstance(val, str):
        cleaned = val.strip().replace(",", ".")
        if cleaned:
            try:
                return float(cleaned)
            except ValueError:
                return None
    return None


@dataclass(slots=True)
class ConditionalRule:
    """Règle de mise en forme conditionnelle associée à une plage de cellules."""

    r1: int
    c1: int
    r2: int
    c2: int
    operator: str
    value1: str
    value2: str | None = None
    bg_color: str | None = "#fef08a"
    text_color: str | None = "#854d0e"
    bold: bool = False
    italic: bool = False

    def __post_init__(self) -> None:
        self.r1, self.r2 = min(self.r1, self.r2), max(self.r1, self.r2)
        self.c1, self.c2 = min(self.c1, self.c2), max(self.c1, self.c2)

    def covers(self, row: int, col: int) -> bool:
        return self.r1 <= row <= self.r2 and self.c1 <= col <= self.c2

    def matches(self, cell_value: CellScalar) -> bool:
        if cell_value is None or isinstance(cell_value, FormulaError):
            return False

        op = self.operator
        if op in ("contains", "not_contains", "equals_text"):
            cell_txt = format_scalar_value(cell_value).casefold()
            needle = self.value1.casefold()
            if op == "contains":
                return needle in cell_txt
            if op == "not_contains":
                return needle not in cell_txt
            return cell_txt == needle

        num_cell = _try_float(cell_value)
        num_v1 = _try_float(self.value1)

        if op == "between":
            num_v2 = _try_float(self.value2)
            if num_cell is None or num_v1 is None or num_v2 is None:
                return False
            low, high = min(num_v1, num_v2), max(num_v1, num_v2)
            return low <= num_cell <= high

        if num_cell is not None and num_v1 is not None:
            if op == "gt":
                return num_cell > num_v1
            if op == "gte":
                return num_cell >= num_v1
            if op == "lt":
                return num_cell < num_v1
            if op == "lte":
                return num_cell <= num_v1
            if op == "eq":
                return num_cell == num_v1
            if op == "neq":
                return num_cell != num_v1
            return False

        # Repli textuel pour eq / neq
        txt_cell = format_scalar_value(cell_value).casefold()
        txt_v1 = self.value1.casefold()
        if op == "eq":
            return txt_cell == txt_v1
        if op == "neq":
            return txt_cell != txt_v1
        return False

    def to_dict(self) -> dict[str, Any]:
        return {
            "r1": self.r1,
            "c1": self.c1,
            "r2": self.r2,
            "c2": self.c2,
            "operator": self.operator,
            "value1": self.value1,
            "value2": self.value2,
            "bg_color": self.bg_color,
            "text_color": self.text_color,
            "bold": self.bold,
            "italic": self.italic,
        }

    @classmethod
    def from_dict(cls, payload: dict[str, Any]) -> ConditionalRule:
        return cls(
            r1=int(payload["r1"]),
            c1=int(payload["c1"]),
            r2=int(payload["r2"]),
            c2=int(payload["c2"]),
            operator=str(payload["operator"]),
            value1=str(payload.get("value1", "")),
            value2=payload.get("value2"),
            bg_color=payload.get("bg_color"),
            text_color=payload.get("text_color"),
            bold=bool(payload.get("bold", False)),
            italic=bool(payload.get("italic", False)),
        )


def evaluate_conditional_overrides(
    rules: list[ConditionalRule],
    row: int,
    col: int,
    cell_value: CellScalar,
) -> dict[str, Any]:
    """Retourne les surcharges de style issues des règles MFC actives pour (row, col)."""
    overrides: dict[str, Any] = {}
    for rule in rules:
        if rule.covers(row, col) and rule.matches(cell_value):
            if rule.bg_color:
                overrides["bg_color"] = rule.bg_color
            if rule.text_color:
                overrides["text_color"] = rule.text_color
            if rule.bold:
                overrides["bold"] = True
            if rule.italic:
                overrides["italic"] = True
    return overrides
