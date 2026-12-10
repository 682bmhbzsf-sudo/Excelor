"""Noyau métier de Mini-Excel (indépendant de l'interface graphique)."""

from .calculation import CalculationEngine
from .cell import Cell, CellDataType, FormulaError, parse_input_value
from .conditional_format import (
    VALID_CF_OPERATORS,
    ConditionalRule,
    evaluate_conditional_overrides,
)
from .data_tools import (
    apply_column_filter,
    clear_all_filters,
    distinct_column_values,
    find_cells,
    recompute_hidden_rows,
    remove_duplicate_rows,
    sort_worksheet_rows,
)
from .formula_engine import FormulaEngine, FunctionRegistry
from .formula_parser import FormulaSyntaxError, parse_formula
from .style import BUILTIN_NUMBER_FORMATS, CellStyle, format_cell_value
from .workbook import Workbook, cell_ref, col_index_to_letter, letter_to_col_index
from .worksheet import Worksheet

__all__ = [
    "BUILTIN_NUMBER_FORMATS",
    "CalculationEngine",
    "Cell",
    "CellDataType",
    "CellStyle",
    "ConditionalRule",
    "FormulaEngine",
    "FormulaError",
    "FormulaSyntaxError",
    "FunctionRegistry",
    "VALID_CF_OPERATORS",
    "Workbook",
    "Worksheet",
    "apply_column_filter",
    "cell_ref",
    "clear_all_filters",
    "col_index_to_letter",
    "distinct_column_values",
    "evaluate_conditional_overrides",
    "find_cells",
    "format_cell_value",
    "letter_to_col_index",
    "parse_formula",
    "parse_input_value",
    "recompute_hidden_rows",
    "remove_duplicate_rows",
    "sort_worksheet_rows",
]
