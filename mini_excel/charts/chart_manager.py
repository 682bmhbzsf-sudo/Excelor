"""Modèle de graphique et rendu Matplotlib indépendant pour Mini-Excel."""

from __future__ import annotations

from dataclasses import dataclass, field
import re
from typing import TYPE_CHECKING, Any
import uuid

from mini_excel.core.formula_parser import FormulaSyntaxError, parse_cell_ref_token
from mini_excel.core.workbook import cell_ref

if TYPE_CHECKING:
    from mini_excel.core.worksheet import Worksheet

CHART_TYPES: list[tuple[str, str]] = [
    ("column", "Colonnes (vertical)"),
    ("bar", "Barres (horizontal)"),
    ("line", "Courbes"),
    ("pie", "Secteurs"),
]

_RANGE_RE = re.compile(r"^\s*([^:]+?)(?::([^:]+?))?\s*$")


@dataclass(slots=True)
class ChartSpec:
    """Définition sérialisable d'un graphique intégré à une feuille."""

    chart_id: str = field(default_factory=lambda: uuid.uuid4().hex[:8])
    chart_type: str = "column"  # "column", "bar", "line", "pie"
    title: str = "Graphique"
    categories_range: str | None = None
    series: list[dict[str, str]] = field(default_factory=list)
    show_legend: bool = True

    def to_dict(self) -> dict[str, Any]:
        return {
            "chart_id": self.chart_id,
            "chart_type": self.chart_type,
            "title": self.title,
            "categories_range": self.categories_range,
            "series": [dict(s) for s in self.series],
            "show_legend": self.show_legend,
        }

    @classmethod
    def from_dict(cls, payload: dict[str, Any]) -> ChartSpec:
        ctype = str(payload.get("chart_type", "column"))
        if ctype not in ("column", "bar", "line", "pie"):
            ctype = "column"
        series_raw = payload.get("series", [])
        series = [
            {"name": str(s.get("name", "Série")), "range": str(s.get("range", ""))}
            for s in series_raw
            if isinstance(s, dict) and s.get("range")
        ]
        return cls(
            chart_id=str(payload.get("chart_id") or uuid.uuid4().hex[:8]),
            chart_type=ctype,
            title=str(payload.get("title", "Graphique")),
            categories_range=payload.get("categories_range"),
            series=series,
            show_legend=bool(payload.get("show_legend", True)),
        )


def _parse_range_bounds(range_str: str) -> tuple[int, int, int, int] | None:
    if not range_str or not range_str.strip():
        return None
    m = _RANGE_RE.match(range_str.strip())
    if not m:
        return None
    left_txt, right_txt = m.groups()
    try:
        start = parse_cell_ref_token(left_txt.strip())
        end = parse_cell_ref_token(right_txt.strip()) if right_txt else start
    except FormulaSyntaxError:
        return None
    return (
        min(start.row, end.row),
        min(start.col, end.col),
        max(start.row, end.row),
        max(start.col, end.col),
    )


def _read_range_flat(sheet: Worksheet, range_str: str) -> list[Any]:
    bounds = _parse_range_bounds(range_str)
    if bounds is None:
        return []
    r1, c1, r2, c2 = bounds
    values: list[Any] = []
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = sheet.get_cell(r, c)
            values.append(cell.value if cell is not None else None)
    return values


def _to_float_or_zero(val: Any) -> float:
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return float(val)
    if isinstance(val, str):
        try:
            return float(val.strip().replace(",", "."))
        except ValueError:
            return 0.0
    return 0.0


def extract_chart_data(
    sheet: Worksheet,
    spec: ChartSpec,
) -> tuple[list[str], list[tuple[str, list[float]]]]:
    """Extrait les catégories et séries numériques depuis une feuille."""
    series_data: list[tuple[str, list[float]]] = []
    max_len = 0

    for item in spec.series:
        name = item.get("name") or "Série"
        rng = item.get("range", "")
        raw_vals = _read_range_flat(sheet, rng)
        nums = [_to_float_or_zero(v) for v in raw_vals]
        max_len = max(max_len, len(nums))
        series_data.append((name, nums))

    if spec.categories_range:
        bounds = _parse_range_bounds(spec.categories_range)
        categories: list[str] = []
        if bounds is not None:
            r1, c1, r2, c2 = bounds
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    categories.append(sheet.get_display_text(r, c) or f"#{len(categories) + 1}")
    else:
        categories = [str(i + 1) for i in range(max_len)]

    if len(categories) < max_len:
        categories.extend(str(i + 1) for i in range(len(categories), max_len))

    return categories[:max_len] if max_len else categories, series_data


def build_chart_spec_from_selection(
    sheet: Worksheet,
    r1: int,
    c1: int,
    r2: int,
    c2: int,
    *,
    chart_type: str = "column",
    title: str = "Graphique",
) -> ChartSpec:
    """Construit automatiquement un ChartSpec cohérent depuis une sélection rectangulaire."""
    r1, r2 = min(r1, r2), max(r1, r2)
    c1, c2 = min(c1, c2), max(c1, c2)

    # Si >= 2 colonnes et colonne de gauche textuelle -> catégories dans c1
    has_categories_col = False
    if c2 > c1:
        first_col_cell = sheet.get_cell(min(r1 + 1, r2), c1)
        if first_col_cell is not None and isinstance(first_col_cell.value, str):
            has_categories_col = True

    # Si >= 2 lignes et première ligne textuelle -> en-têtes de séries dans r1
    has_header_row = False
    if r2 > r1:
        test_c = c1 + 1 if has_categories_col else c1
        hdr_cell = sheet.get_cell(r1, test_c)
        if hdr_cell is not None and isinstance(hdr_cell.value, str):
            has_header_row = True

    data_r1 = r1 + 1 if has_header_row else r1
    cat_range = (
        f"{cell_ref(data_r1, c1)}:{cell_ref(r2, c1)}" if has_categories_col else None
    )

    series_start_c = c1 + 1 if has_categories_col else c1
    series: list[dict[str, str]] = []
    for c in range(series_start_c, c2 + 1):
        s_name = (
            sheet.get_display_text(r1, c)
            if has_header_row and sheet.get_display_text(r1, c)
            else f"Série {len(series) + 1}"
        )
        s_range = f"{cell_ref(data_r1, c)}:{cell_ref(r2, c)}"
        series.append({"name": s_name, "range": s_range})

    return ChartSpec(
        chart_type=chart_type,
        title=title,
        categories_range=cat_range,
        series=series,
        show_legend=True,
    )


def render_chart_on_figure(
    sheet: Worksheet,
    spec: ChartSpec,
    figure: Any,
) -> None:
    """Dessine un graphique ChartSpec sur une Figure Matplotlib."""
    figure.clear()
    ax = figure.add_subplot(111)

    categories, series_list = extract_chart_data(sheet, spec)
    if not series_list or not any(vals for _, vals in series_list):
        ax.text(
            0.5,
            0.5,
            "Aucune donnée numérique à afficher",
            ha="center",
            va="center",
            color="#64748b",
        )
        ax.set_axis_off()
        figure.tight_layout()
        return

    n_cats = len(categories)
    x_positions = list(range(n_cats))
    n_series = len(series_list)

    if spec.chart_type == "column":
        bar_w = 0.8 / max(1, n_series)
        for s_idx, (s_name, vals) in enumerate(series_list):
            padded = vals + [0.0] * (n_cats - len(vals))
            offsets = [x + (s_idx - (n_series - 1) / 2.0) * bar_w for x in x_positions]
            ax.bar(offsets, padded, width=bar_w, label=s_name)
        ax.set_xticks(x_positions)
        ax.set_xticklabels(categories, rotation=20 if n_cats > 5 else 0, ha="right" if n_cats > 5 else "center")
        ax.grid(axis="y", linestyle="--", alpha=0.4)

    elif spec.chart_type == "bar":
        bar_h = 0.8 / max(1, n_series)
        for s_idx, (s_name, vals) in enumerate(series_list):
            padded = vals + [0.0] * (n_cats - len(vals))
            offsets = [y + (s_idx - (n_series - 1) / 2.0) * bar_h for y in x_positions]
            ax.barh(offsets, padded, height=bar_h, label=s_name)
        ax.set_yticks(x_positions)
        ax.set_yticklabels(categories)
        ax.invert_yaxis()
        ax.grid(axis="x", linestyle="--", alpha=0.4)

    elif spec.chart_type == "line":
        for s_name, vals in series_list:
            padded = vals + [0.0] * (n_cats - len(vals))
            ax.plot(x_positions, padded, marker="o", linewidth=2, label=s_name)
        ax.set_xticks(x_positions)
        ax.set_xticklabels(categories, rotation=20 if n_cats > 5 else 0, ha="right" if n_cats > 5 else "center")
        ax.grid(True, linestyle="--", alpha=0.4)

    elif spec.chart_type == "pie":
        s_name, vals = series_list[0]
        positive_pairs = [
            (cat, max(0.0, v)) for cat, v in zip(categories, vals) if v > 0
        ]
        if not positive_pairs:
            ax.text(
                0.5,
                0.5,
                "Le graphique en secteurs requiert des valeurs positives.",
                ha="center",
                va="center",
                color="#64748b",
            )
            ax.set_axis_off()
        else:
            labels_p, vals_p = zip(*positive_pairs)
            wedges, _, _ = ax.pie(vals_p, labels=labels_p, autopct="%1.1f%%", startangle=90)
            ax.axis("equal")
            if spec.show_legend:
                ax.legend(wedges, labels_p, loc="best", fontsize=8)

    ax.set_title(spec.title or "Graphique", fontsize=11, fontweight="bold")
    if spec.show_legend and spec.chart_type != "pie":
        ax.legend(loc="best", fontsize=8)

    figure.tight_layout()
