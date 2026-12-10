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


@dataclass(frozen=True, slots=True)
class ChartSelectionInfo:
    """Informations de sélection d'un élément du graphique et cellules correspondantes."""

    series_index: int
    series_name: str
    point_index: int | None
    highlight_ranges: list[tuple[int, int, int, int]]
    focus_coord: tuple[int, int] | None
    summary: str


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


def _read_range_coords(range_str: str) -> list[tuple[int, int]]:
    bounds = _parse_range_bounds(range_str)
    if bounds is None:
        return []
    r1, c1, r2, c2 = bounds
    coords: list[tuple[int, int]] = []
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            coords.append((r, c))
    return coords


def _read_range_flat(sheet: Worksheet, range_str: str) -> list[Any]:
    return [
        (cell.value if (cell := sheet.get_cell(r, c)) is not None else None)
        for r, c in _read_range_coords(range_str)
    ]


def resolve_chart_selection(
    sheet: Worksheet,
    spec: ChartSpec,
    series_index: int,
    point_index: int | None = None,
) -> ChartSelectionInfo | None:
    """Retourne les plages/cellules du tableau associées à une barre, série ou point du graphique."""
    if not (0 <= series_index < len(spec.series)):
        return None

    item = spec.series[series_index]
    s_name = item.get("name") or f"Série {series_index + 1}"
    rng_str = item.get("range", "")
    series_bounds = _parse_range_bounds(rng_str)
    series_coords = _read_range_coords(rng_str)
    cat_coords = _read_range_coords(spec.categories_range) if spec.categories_range else []

    highlight_ranges: list[tuple[int, int, int, int]] = []
    focus_coord: tuple[int, int] | None = None

    if point_index is not None and 0 <= point_index < len(series_coords):
        pt_r, pt_c = series_coords[point_index]
        highlight_ranges.append((pt_r, pt_c, pt_r, pt_c))
        if series_bounds is not None and (
            series_bounds[0] != series_bounds[2] or series_bounds[1] != series_bounds[3]
        ):
            highlight_ranges.append(series_bounds)
        if 0 <= point_index < len(cat_coords):
            cat_r, cat_c = cat_coords[point_index]
            cat_box = (cat_r, cat_c, cat_r, cat_c)
            if cat_box not in highlight_ranges:
                highlight_ranges.append(cat_box)
        focus_coord = (pt_r, pt_c)
        val_txt = sheet.get_display_text(pt_r, pt_c) or "(vide)"
        summary = f"{s_name} • {cell_ref(pt_r, pt_c)} = {val_txt}"
        if rng_str:
            summary += f" (colonne {rng_str})"
    else:
        if series_bounds is not None:
            highlight_ranges.append(series_bounds)
            focus_coord = (series_bounds[0], series_bounds[1])
        summary = f"{s_name} ({rng_str})" if rng_str else s_name

    return ChartSelectionInfo(
        series_index=series_index,
        series_name=s_name,
        point_index=point_index,
        highlight_ranges=highlight_ranges,
        focus_coord=focus_coord,
        summary=summary,
    )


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
    selected: tuple[int, int | None] | None = None,
) -> None:
    """Dessine un graphique ChartSpec sur une Figure Matplotlib avec métadonnées cliquables."""
    figure.clear()
    figure._mini_excel_bar_slots = []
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
    bar_slots: list[tuple[str, float, float, int, int]] = []

    if spec.chart_type == "column":
        bar_w = 0.8 / max(1, n_series)
        for s_idx, (s_name, vals) in enumerate(series_list):
            padded = vals + [0.0] * (n_cats - len(vals))
            offsets = [x + (s_idx - (n_series - 1) / 2.0) * bar_w for x in x_positions]
            bars = ax.bar(offsets, padded, width=bar_w, label=s_name)
            for pt_idx, rect in enumerate(bars):
                rect._mini_excel_hit = (s_idx, pt_idx)
                bar_slots.append(
                    ("v", rect.get_x(), rect.get_x() + rect.get_width(), s_idx, pt_idx)
                )
                if selected is not None:
                    is_sel = selected[0] == s_idx and (
                        selected[1] is None or selected[1] == pt_idx
                    )
                    if is_sel:
                        rect.set_edgecolor("#0f172a")
                        rect.set_linewidth(2.0)
                        rect.set_alpha(1.0)
                        rect.set_zorder(4)
                    else:
                        rect.set_alpha(0.35)
        ax.set_xticks(x_positions)
        ax.set_xticklabels(categories, rotation=20 if n_cats > 5 else 0, ha="right" if n_cats > 5 else "center")
        ax.grid(axis="y", linestyle="--", alpha=0.4)

    elif spec.chart_type == "bar":
        bar_h = 0.8 / max(1, n_series)
        for s_idx, (s_name, vals) in enumerate(series_list):
            padded = vals + [0.0] * (n_cats - len(vals))
            offsets = [y + (s_idx - (n_series - 1) / 2.0) * bar_h for y in x_positions]
            bars = ax.barh(offsets, padded, height=bar_h, label=s_name)
            for pt_idx, rect in enumerate(bars):
                rect._mini_excel_hit = (s_idx, pt_idx)
                bar_slots.append(
                    ("h", rect.get_y(), rect.get_y() + rect.get_height(), s_idx, pt_idx)
                )
                if selected is not None:
                    is_sel = selected[0] == s_idx and (
                        selected[1] is None or selected[1] == pt_idx
                    )
                    if is_sel:
                        rect.set_edgecolor("#0f172a")
                        rect.set_linewidth(2.0)
                        rect.set_alpha(1.0)
                        rect.set_zorder(4)
                    else:
                        rect.set_alpha(0.35)
        ax.set_yticks(x_positions)
        ax.set_yticklabels(categories)
        ax.invert_yaxis()
        ax.grid(axis="x", linestyle="--", alpha=0.4)

    elif spec.chart_type == "line":
        for s_idx, (s_name, vals) in enumerate(series_list):
            padded = vals + [0.0] * (n_cats - len(vals))
            lines = ax.plot(x_positions, padded, marker="o", linewidth=2, label=s_name)
            for line in lines:
                line._mini_excel_hit = (s_idx, None)
                line.set_pickradius(8)
                if selected is not None:
                    if selected[0] == s_idx:
                        line.set_linewidth(3.0)
                        line.set_alpha(1.0)
                        line.set_zorder(4)
                        if selected[1] is not None and 0 <= selected[1] < len(padded):
                            ax.scatter(
                                [x_positions[selected[1]]],
                                [padded[selected[1]]],
                                s=90,
                                facecolors="none",
                                edgecolors="#0f172a",
                                linewidths=2.0,
                                zorder=5,
                            )
                    else:
                        line.set_alpha(0.35)
        ax.set_xticks(x_positions)
        ax.set_xticklabels(categories, rotation=20 if n_cats > 5 else 0, ha="right" if n_cats > 5 else "center")
        ax.grid(True, linestyle="--", alpha=0.4)

    elif spec.chart_type == "pie":
        _s_name, vals = series_list[0]
        positive_items = [
            (orig_idx, cat, max(0.0, v))
            for orig_idx, (cat, v) in enumerate(zip(categories, vals))
            if v > 0
        ]
        if not positive_items:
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
            orig_indices, labels_p, vals_p = zip(*positive_items)
            explode = [
                0.06 if (selected is not None and selected[0] == 0 and selected[1] == oi) else 0.0
                for oi in orig_indices
            ]
            wedges, _, _ = ax.pie(
                vals_p,
                labels=labels_p,
                autopct="%1.1f%%",
                startangle=90,
                explode=explode,
            )
            for oi, wedge in zip(orig_indices, wedges):
                wedge._mini_excel_hit = (0, oi)
                if selected is not None:
                    if selected[0] == 0 and (selected[1] is None or selected[1] == oi):
                        wedge.set_edgecolor("#0f172a")
                        wedge.set_linewidth(2.0)
                        wedge.set_alpha(1.0)
                    else:
                        wedge.set_alpha(0.4)
            ax.axis("equal")
            if spec.show_legend:
                leg = ax.legend(wedges, labels_p, loc="best", fontsize=8)
                handles = getattr(leg, "legend_handles", getattr(leg, "legendHandles", []))
                for oi, h, txt in zip(orig_indices, handles, leg.get_texts()):
                    h._mini_excel_hit = (0, oi)
                    txt._mini_excel_hit = (0, oi)

    ax.set_title(spec.title or "Graphique", fontsize=11, fontweight="bold")
    if spec.show_legend and spec.chart_type != "pie":
        leg = ax.legend(loc="best", fontsize=8)
        handles = getattr(leg, "legend_handles", getattr(leg, "legendHandles", []))
        for s_idx, (h, txt) in enumerate(zip(handles, leg.get_texts())):
            h._mini_excel_hit = (s_idx, None)
            txt._mini_excel_hit = (s_idx, None)

    figure._mini_excel_bar_slots = bar_slots
    figure.tight_layout()
