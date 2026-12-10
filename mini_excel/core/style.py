"""Gestion des styles de cellule et du formatage numérique, monétaire et de dates."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime
import re
from typing import Any

from mini_excel.core.cell import CellScalar, FormulaError, format_scalar_value

VALID_H_ALIGN = ("left", "center", "right")
VALID_V_ALIGN = ("top", "middle", "bottom")
VALID_BORDER_SIDES = ("top", "bottom", "left", "right")
VALID_BORDER_STYLES = ("thin", "medium", "dashed")

_FRENCH_MONTHS_SHORT = (
    "",
    "janv.",
    "févr.",
    "mars",
    "avr.",
    "mai",
    "juin",
    "juil.",
    "août",
    "sept.",
    "oct.",
    "nov.",
    "déc.",
)

BUILTIN_NUMBER_FORMATS: list[tuple[str, str]] = [
    ("general", "Standard"),
    ("number_0", "Nombre entier (1 235)"),
    ("number_2", "Nombre (1 234,56)"),
    ("currency_eur", "Monétaire (1 234,56 €)"),
    ("currency_usd", "Monétaire ($1 234,56)"),
    ("percent_0", "Pourcentage (25 %)"),
    ("percent_2", "Pourcentage (25,00 %)"),
    ("date_fr", "Date (JJ/MM/AAAA)"),
    ("date_iso", "Date ISO (AAAA-MM-JJ)"),
    ("date_short", "Date courte (JJ/MM/AA)"),
    ("date_text", "Date longue (10 déc. 2026)"),
    ("@", "Texte brut (@)"),
]


@dataclass(slots=True)
class CellStyle:
    """Représente la mise en forme visuelle d'une cellule."""

    font_family: str | None = None
    font_size: int | None = None
    bold: bool = False
    italic: bool = False
    underline: bool = False
    text_color: str | None = None
    bg_color: str | None = None
    h_align: str | None = None
    v_align: str | None = None
    borders: dict[str, dict[str, str]] = field(default_factory=dict)

    def is_default(self) -> bool:
        return (
            self.font_family is None
            and self.font_size is None
            and not self.bold
            and not self.italic
            and not self.underline
            and self.text_color is None
            and self.bg_color is None
            and self.h_align is None
            and self.v_align is None
            and not self.borders
        )

    def to_dict(self) -> dict[str, Any]:
        """Sérialise uniquement les attributs non par défaut (compact pour JSON)."""
        data: dict[str, Any] = {}
        if self.font_family:
            data["font_family"] = self.font_family
        if self.font_size is not None:
            data["font_size"] = int(self.font_size)
        if self.bold:
            data["bold"] = True
        if self.italic:
            data["italic"] = True
        if self.underline:
            data["underline"] = True
        if self.text_color:
            data["text_color"] = self.text_color
        if self.bg_color:
            data["bg_color"] = self.bg_color
        if self.h_align in VALID_H_ALIGN:
            data["h_align"] = self.h_align
        if self.v_align in VALID_V_ALIGN:
            data["v_align"] = self.v_align
        if self.borders:
            data["borders"] = {
                side: dict(spec)
                for side, spec in self.borders.items()
                if side in VALID_BORDER_SIDES and spec
            }
        return data

    @classmethod
    def from_dict(cls, payload: dict[str, Any] | None) -> CellStyle:
        """Construit un CellStyle depuis un dictionnaire."""
        if not payload:
            return cls()
        borders_raw = payload.get("borders", {})
        borders: dict[str, dict[str, str]] = {}
        if isinstance(borders_raw, dict):
            for side, spec in borders_raw.items():
                if side in VALID_BORDER_SIDES and isinstance(spec, dict):
                    style_name = str(spec.get("style", "thin"))
                    if style_name not in VALID_BORDER_STYLES:
                        style_name = "thin"
                    color = str(spec.get("color", "#1e293b"))
                    borders[side] = {"style": style_name, "color": color}
        h_align = payload.get("h_align")
        v_align = payload.get("v_align")
        return cls(
            font_family=payload.get("font_family"),
            font_size=int(payload["font_size"]) if payload.get("font_size") else None,
            bold=bool(payload.get("bold", False)),
            italic=bool(payload.get("italic", False)),
            underline=bool(payload.get("underline", False)),
            text_color=payload.get("text_color"),
            bg_color=payload.get("bg_color"),
            h_align=h_align if h_align in VALID_H_ALIGN else None,
            v_align=v_align if v_align in VALID_V_ALIGN else None,
            borders=borders,
        )


def _format_number_fr(
    num: float,
    decimals: int = 2,
    grouping: bool = True,
) -> str:
    """Formate un nombre avec séparateur de milliers espace et virgule décimale."""
    sign = "-" if num < 0 else ""
    abs_num = abs(num)
    formatted = f"{abs_num:,.{decimals}f}"
    int_part, _, dec_part = formatted.partition(".")
    if grouping:
        int_part = int_part.replace(",", " ")
    else:
        int_part = int_part.replace(",", "")
    if decimals > 0:
        return f"{sign}{int_part},{dec_part}"
    return f"{sign}{int_part}"


def _format_date_pattern(d: date, pattern: str) -> str:
    low = pattern.strip().lower()
    if low in ("date_fr", "dd/mm/yyyy", "jj/mm/aaaa"):
        return d.strftime("%d/%m/%Y")
    if low in ("date_iso", "yyyy-mm-dd", "aaaa-mm-jj"):
        return d.strftime("%Y-%m-%d")
    if low in ("date_short", "dd/mm/yy", "jj/mm/aa"):
        return d.strftime("%d/%m/%y")
    if low in ("date_text", "dd mmm yyyy"):
        return f"{d.day:02d} {_FRENCH_MONTHS_SHORT[d.month]} {d.year}"

    # Remplacement générique de motifs de date courants
    out = pattern
    replacements = [
        ("yyyy", f"{d.year:04d}"),
        ("aaaa", f"{d.year:04d}"),
        ("yy", f"{d.year % 100:02d}"),
        ("aa", f"{d.year % 100:02d}"),
        ("mmm", _FRENCH_MONTHS_SHORT[d.month]),
        ("mm", f"{d.month:02d}"),
        ("dd", f"{d.day:02d}"),
        ("jj", f"{d.day:02d}"),
    ]
    for token, val in replacements:
        out = re.sub(token, val, out, flags=re.IGNORECASE)
    return out


_CUSTOM_NUM_TOKEN_RE = re.compile(r"[#0,\s]+\.?[#0]*")


def _format_custom_numeric(num: float, pattern: str) -> str:
    clean = pattern.replace('"', "")
    if "%" in clean:
        scaled = num * 100.0
        dec_match = re.search(r"\.([0#]+)", clean)
        decimals = len(dec_match.group(1)) if dec_match else 0
        grouping = "," in clean.split(".")[0] or " " in clean.split(".")[0]
        num_str = _format_number_fr(scaled, decimals=decimals, grouping=grouping)
        return re.sub(_CUSTOM_NUM_TOKEN_RE, num_str, clean, count=1)

    dec_match = re.search(r"\.([0#]+)", clean)
    decimals = len(dec_match.group(1)) if dec_match else 0
    grouping = "," in clean.split(".")[0]
    num_str = _format_number_fr(num, decimals=decimals, grouping=grouping)
    if _CUSTOM_NUM_TOKEN_RE.search(clean):
        return re.sub(_CUSTOM_NUM_TOKEN_RE, num_str, clean, count=1)
    return f"{num_str} {clean}".strip()


def format_cell_value(value: CellScalar, number_format: str | None) -> str:
    """Formate une valeur scalaire en tenant compte du format de cellule."""
    if value is None:
        return ""
    if isinstance(value, FormulaError):
        return value.code

    if not number_format or number_format == "general":
        return format_scalar_value(value)

    if number_format == "@":
        return format_scalar_value(value)

    if isinstance(value, datetime):
        value = value.date()

    if isinstance(value, date):
        return _format_date_pattern(value, number_format)

    if isinstance(value, (int, float)) and not isinstance(value, bool):
        num = float(value)
        if number_format == "number_0":
            return _format_number_fr(num, decimals=0, grouping=True)
        if number_format == "number_2":
            return _format_number_fr(num, decimals=2, grouping=True)
        if number_format == "currency_eur":
            return f"{_format_number_fr(num, decimals=2, grouping=True)} €"
        if number_format == "currency_usd":
            return f"${_format_number_fr(num, decimals=2, grouping=True)}"
        if number_format == "percent_0":
            return f"{_format_number_fr(num * 100.0, decimals=0, grouping=False)} %"
        if number_format == "percent_2":
            return f"{_format_number_fr(num * 100.0, decimals=2, grouping=False)} %"
        return _format_custom_numeric(num, number_format)

    return format_scalar_value(value)
