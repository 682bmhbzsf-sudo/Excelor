"""Noyau métier de Mini-Excel (indépendant de l'interface graphique)."""

from .calculation import CalculationEngine
from .cell import Cell, CellDataType, FormulaError, parse_input_value
from .clipboard import (
    ClipboardBuffer,
    autofill_range,
    cells_to_tsv,
    copy_range,
    cut_range,
    move_range,
    paste_clipboard,
    paste_tsv_text,
    preview_autofill_last_value,
)
from .command_log import (
    CommandHistoryEntry,
    CommandHistoryStore,
    default_history_db_path,
)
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
from .formula_engine import (
    FormulaEngine,
    FunctionDoc,
    FunctionRegistry,
    analyze_formula_cursor,
)
from .formula_parser import (
    FormulaReferenceSpan,
    FormulaSyntaxError,
    extract_formula_references,
    parse_formula,
    shift_formula_by_offset,
)
from .history import HistoryManager
from .macro_runner import MacroRecorder, execute_macro
from .macros import (
    MACRO_STEP_TYPES,
    MacroDefinition,
    MacroError,
    MacroExecutionResult,
    MacroStep,
    PersonalMacroLibrary,
    default_macro_library_path,
    export_macro_to_json,
    import_macro_from_json,
)
from .style import BUILTIN_NUMBER_FORMATS, CellStyle, format_cell_value
from .workbook import Workbook, cell_ref, col_index_to_letter, letter_to_col_index
from .worksheet import Worksheet

__all__ = [
    "BUILTIN_NUMBER_FORMATS",
    "CalculationEngine",
    "Cell",
    "CellDataType",
    "CellStyle",
    "ClipboardBuffer",
    "CommandHistoryEntry",
    "CommandHistoryStore",
    "ConditionalRule",
    "FormulaEngine",
    "FormulaError",
    "FormulaReferenceSpan",
    "FormulaSyntaxError",
    "FunctionDoc",
    "FunctionRegistry",
    "HistoryManager",
    "MACRO_STEP_TYPES",
    "MacroDefinition",
    "MacroError",
    "MacroExecutionResult",
    "MacroRecorder",
    "MacroStep",
    "PersonalMacroLibrary",
    "VALID_CF_OPERATORS",
    "Workbook",
    "Worksheet",
    "analyze_formula_cursor",
    "apply_column_filter",
    "autofill_range",
    "cell_ref",
    "cells_to_tsv",
    "clear_all_filters",
    "col_index_to_letter",
    "copy_range",
    "cut_range",
    "default_history_db_path",
    "default_macro_library_path",
    "distinct_column_values",
    "evaluate_conditional_overrides",
    "execute_macro",
    "export_macro_to_json",
    "extract_formula_references",
    "find_cells",
    "format_cell_value",
    "import_macro_from_json",
    "letter_to_col_index",
    "move_range",
    "parse_formula",
    "parse_input_value",
    "paste_clipboard",
    "paste_tsv_text",
    "preview_autofill_last_value",
    "recompute_hidden_rows",
    "remove_duplicate_rows",
    "shift_formula_by_offset",
    "sort_worksheet_rows",
]
