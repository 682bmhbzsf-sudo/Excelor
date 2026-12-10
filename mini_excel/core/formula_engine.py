"""Moteur d'évaluation des formules et registre extensible de fonctions."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
import operator
import re
from typing import Any, Callable, Protocol

from mini_excel.core.cell import CellScalar, FormulaError
from mini_excel.core.formula_parser import (
    ASTNode,
    BinaryOpNode,
    BoolNode,
    CellRefNode,
    FormulaSyntaxError,
    FunctionCallNode,
    NumberNode,
    RangeNode,
    StringNode,
    UnaryOpNode,
    parse_formula,
)


class CellValueResolver(Protocol):
    """Interface abstraite permettant au moteur de lire les cellules d'un classeur."""

    def get_cell_value(self, sheet_name: str, row: int, col: int) -> CellScalar:
        ...

    def get_range_values(
        self,
        sheet_name: str,
        r1: int,
        c1: int,
        r2: int,
        c2: int,
    ) -> list[list[CellScalar]]:
        ...

    def sheet_exists(self, sheet_name: str) -> bool:
        ...

    def is_valid_coord(self, sheet_name: str, row: int, col: int) -> bool:
        ...


class FormulaEvalError(Exception):
    """Exception interne transportant une FormulaError structurée."""

    def __init__(self, error: FormulaError) -> None:
        super().__init__(error.message)
        self.error = error


@dataclass(frozen=True, slots=True)
class RangeValue:
    """Représente une plage de cellules évaluée."""

    sheet_name: str
    r1: int
    c1: int
    r2: int
    c2: int
    rows: list[list[CellScalar]]

    def flatten(self) -> list[CellScalar]:
        return [val for row in self.rows for val in row]


EvalValue = CellScalar | RangeValue
EvalContextFn = Callable[[ASTNode], EvalValue]
BuiltinFn = Callable[..., CellScalar]


@dataclass(frozen=True, slots=True)
class RegisteredFunction:
    func: BuiltinFn
    lazy: bool = False


class FunctionRegistry:
    """Registre extensible permettant d'enregistrer et d'appeler des fonctions."""

    def __init__(self) -> None:
        self._functions: dict[str, RegisteredFunction] = {}

    def register(self, name: str, func: BuiltinFn, *, lazy: bool = False) -> None:
        self._functions[name.upper()] = RegisteredFunction(func=func, lazy=lazy)

    def register_aliases(self, names: list[str], func: BuiltinFn, *, lazy: bool = False) -> None:
        for name in names:
            self.register(name, func, lazy=lazy)

    def get(self, name: str) -> RegisteredFunction | None:
        return self._functions.get(name.upper())

    def registered_names(self) -> list[str]:
        return sorted(self._functions.keys())


def _propagate_error(val: Any) -> None:
    if isinstance(val, FormulaError):
        raise FormulaEvalError(val)


def _to_number(val: CellScalar, *, allow_empty: bool = True) -> float:
    _propagate_error(val)
    if val is None:
        if allow_empty:
            return 0.0
        raise FormulaEvalError(FormulaError("#VALEUR!", "Cellule vide non numérique."))
    if isinstance(val, bool):
        return 1.0 if val else 0.0
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, date):
        return float(val.toordinal())
    if isinstance(val, str):
        cleaned = val.strip().replace(",", ".")
        if cleaned == "":
            return 0.0
        try:
            return float(cleaned)
        except ValueError as exc:
            raise FormulaEvalError(
                FormulaError("#VALEUR!", f"Valeur texte non numérique : {val!r}")
            ) from exc
    raise FormulaEvalError(FormulaError("#VALEUR!", f"Type non numérique : {val!r}"))


def _to_bool(val: CellScalar) -> bool:
    _propagate_error(val)
    if val is None:
        return False
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return val != 0
    if isinstance(val, str):
        upper = val.strip().upper()
        if upper in ("VRAI", "TRUE"):
            return True
        if upper in ("FAUX", "FALSE", ""):
            return False
    raise FormulaEvalError(
        FormulaError("#VALEUR!", f"Impossible de convertir {val!r} en booléen.")
    )


def _to_text(val: CellScalar) -> str:
    _propagate_error(val)
    if val is None:
        return ""
    if isinstance(val, bool):
        return "VRAI" if val else "FAUX"
    if isinstance(val, datetime):
        return val.date().strftime("%d/%m/%Y")
    if isinstance(val, date):
        return val.strftime("%d/%m/%Y")
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val)


def _normalize_number(num: float) -> int | float:
    if num.is_integer():
        return int(num)
    return num


def _iter_numeric_values(args: tuple[EvalValue, ...]) -> list[float]:
    """Extrait les nombres d'arguments scalaires et de plages."""
    numbers: list[float] = []
    for arg in args:
        if isinstance(arg, RangeValue):
            for cell_val in arg.flatten():
                _propagate_error(cell_val)
                if isinstance(cell_val, (int, float)) and not isinstance(cell_val, bool):
                    numbers.append(float(cell_val))
        else:
            _propagate_error(arg)
            if arg is None:
                continue
            if isinstance(arg, (int, float, bool)):
                numbers.append(1.0 if arg is True else (0.0 if arg is False else float(arg)))
            elif isinstance(arg, str):
                numbers.append(_to_number(arg))
    return numbers


def _iter_all_scalars(args: tuple[EvalValue, ...]) -> list[CellScalar]:
    items: list[CellScalar] = []
    for arg in args:
        if isinstance(arg, RangeValue):
            items.extend(arg.flatten())
        else:
            items.append(arg)
    return items


# ---------------------------------------------------------------------------
# Fonctions intégrées
# ---------------------------------------------------------------------------

def _fn_somme(*args: EvalValue) -> int | float:
    if not args:
        raise FormulaEvalError(FormulaError("#ARG!", "SOMME requiert au moins 1 argument."))
    return _normalize_number(sum(_iter_numeric_values(args)))


def _fn_moyenne(*args: EvalValue) -> int | float:
    if not args:
        raise FormulaEvalError(FormulaError("#ARG!", "MOYENNE requiert au moins 1 argument."))
    nums = _iter_numeric_values(args)
    if not nums:
        raise FormulaEvalError(FormulaError("#DIV/0!", "Aucune valeur numérique pour MOYENNE."))
    return _normalize_number(sum(nums) / len(nums))


def _fn_min(*args: EvalValue) -> int | float:
    if not args:
        raise FormulaEvalError(FormulaError("#ARG!", "MIN requiert au moins 1 argument."))
    nums = _iter_numeric_values(args)
    return _normalize_number(min(nums)) if nums else 0


def _fn_max(*args: EvalValue) -> int | float:
    if not args:
        raise FormulaEvalError(FormulaError("#ARG!", "MAX requiert au moins 1 argument."))
    nums = _iter_numeric_values(args)
    return _normalize_number(max(nums)) if nums else 0


def _fn_nb(*args: EvalValue) -> int:
    if not args:
        raise FormulaEvalError(FormulaError("#ARG!", "NB requiert au moins 1 argument."))
    count = 0
    for arg in args:
        if isinstance(arg, RangeValue):
            for val in arg.flatten():
                _propagate_error(val)
                if isinstance(val, (int, float, date)) and not isinstance(val, bool):
                    count += 1
        else:
            _propagate_error(arg)
            if isinstance(arg, (int, float, date)) and not isinstance(arg, bool):
                count += 1
    return count


def _fn_nbval(*args: EvalValue) -> int:
    if not args:
        raise FormulaEvalError(FormulaError("#ARG!", "NBVAL requiert au moins 1 argument."))
    count = 0
    for val in _iter_all_scalars(args):
        _propagate_error(val)
        if val is not None and val != "":
            count += 1
    return count


def _fn_si_lazy(eval_node: EvalContextFn, args: tuple[ASTNode, ...]) -> CellScalar:
    if not 2 <= len(args) <= 3:
        raise FormulaEvalError(FormulaError("#ARG!", "SI attend 2 ou 3 arguments."))
    cond_val = eval_node(args[0])
    if isinstance(cond_val, RangeValue):
        raise FormulaEvalError(FormulaError("#VALEUR!", "La condition de SI doit être scalaire."))
    cond = _to_bool(cond_val)
    if cond:
        res = eval_node(args[1])
    elif len(args) == 3:
        res = eval_node(args[2])
    else:
        return False
    if isinstance(res, RangeValue):
        raise FormulaEvalError(FormulaError("#VALEUR!", "SI ne peut pas retourner une plage."))
    return res


def _fn_et(*args: EvalValue) -> bool:
    if not args:
        raise FormulaEvalError(FormulaError("#ARG!", "ET requiert au moins 1 argument."))
    saw_value = False
    for val in _iter_all_scalars(args):
        _propagate_error(val)
        if val is None:
            continue
        saw_value = True
        if not _to_bool(val):
            return False
    if not saw_value:
        raise FormulaEvalError(FormulaError("#VALEUR!", "ET n'a trouvé aucune valeur logique."))
    return True


def _fn_ou(*args: EvalValue) -> bool:
    if not args:
        raise FormulaEvalError(FormulaError("#ARG!", "OU requiert au moins 1 argument."))
    saw_value = False
    for val in _iter_all_scalars(args):
        _propagate_error(val)
        if val is None:
            continue
        saw_value = True
        if _to_bool(val):
            return True
    if not saw_value:
        raise FormulaEvalError(FormulaError("#VALEUR!", "OU n'a trouvé aucune valeur logique."))
    return False


_CRITERIA_OP_RE = re.compile(r"^(<=|>=|<>|!=|=|<|>)(.*)$")


def _matches_criteria(cell_val: CellScalar, criteria: CellScalar) -> bool:
    if isinstance(cell_val, FormulaError):
        return False
    _propagate_error(criteria)

    if isinstance(criteria, (int, float)) and not isinstance(criteria, bool):
        if isinstance(cell_val, (int, float)) and not isinstance(cell_val, bool):
            return float(cell_val) == float(criteria)
        return False

    if isinstance(criteria, bool):
        return isinstance(cell_val, bool) and cell_val == criteria

    crit_str = _to_text(criteria)
    op_match = _CRITERIA_OP_RE.match(crit_str)
    if op_match:
        op_sym, rhs_str = op_match.groups()
        rhs_str = rhs_str.strip()
        op_map = {
            "=": operator.eq,
            "<>": operator.ne,
            "!=": operator.ne,
            "<": operator.lt,
            "<=": operator.le,
            ">": operator.gt,
            ">=": operator.ge,
        }
        cmp_fn = op_map[op_sym]
        # Tentative numérique si possible
        try:
            rhs_num = float(rhs_str.replace(",", "."))
            if isinstance(cell_val, (int, float)) and not isinstance(cell_val, bool):
                return cmp_fn(float(cell_val), rhs_num)
            if op_sym in ("<>", "!="):
                return True
            return False
        except ValueError:
            cell_txt = "" if cell_val is None else _to_text(cell_val).casefold()
            return cmp_fn(cell_txt, rhs_str.casefold())

    if cell_val is None:
        return crit_str == ""
    if isinstance(cell_val, (int, float)) and not isinstance(cell_val, bool):
        try:
            return float(cell_val) == float(crit_str.replace(",", "."))
        except ValueError:
            return False
    return _to_text(cell_val).casefold() == crit_str.casefold()


def _fn_nb_si(*args: EvalValue) -> int:
    if len(args) != 2:
        raise FormulaEvalError(FormulaError("#ARG!", "NB.SI attend exactement 2 arguments."))
    range_arg, criteria = args
    if isinstance(criteria, RangeValue):
        raise FormulaEvalError(FormulaError("#VALEUR!", "Le critère de NB.SI doit être scalaire."))
    items = range_arg.flatten() if isinstance(range_arg, RangeValue) else [range_arg]
    return sum(1 for item in items if _matches_criteria(item, criteria))


def _fn_somme_si(*args: EvalValue) -> int | float:
    if not 2 <= len(args) <= 3:
        raise FormulaEvalError(FormulaError("#ARG!", "SOMME.SI attend 2 ou 3 arguments."))
    crit_range = args[0]
    criteria = args[1]
    sum_range = args[2] if len(args) == 3 else crit_range

    if isinstance(criteria, RangeValue):
        raise FormulaEvalError(FormulaError("#VALEUR!", "Le critère de SOMME.SI doit être scalaire."))

    crit_items = crit_range.flatten() if isinstance(crit_range, RangeValue) else [crit_range]
    sum_items = sum_range.flatten() if isinstance(sum_range, RangeValue) else [sum_range]

    total = 0.0
    for idx, crit_val in enumerate(crit_items):
        if idx >= len(sum_items):
            break
        if _matches_criteria(crit_val, criteria):
            target = sum_items[idx]
            _propagate_error(target)
            if isinstance(target, (int, float)) and not isinstance(target, bool):
                total += float(target)
    return _normalize_number(total)


def _fn_arrondi(*args: EvalValue) -> int | float:
    if len(args) != 2:
        raise FormulaEvalError(FormulaError("#ARG!", "ARRONDI attend exactement 2 arguments."))
    num_arg, digits_arg = args
    if isinstance(num_arg, RangeValue) or isinstance(digits_arg, RangeValue):
        raise FormulaEvalError(FormulaError("#VALEUR!", "ARRONDI n'accepte pas de plage."))
    num = _to_number(num_arg)
    digits = int(_to_number(digits_arg))
    result = round(num, digits)
    return _normalize_number(float(result))


def _fn_aujourdhui(*args: EvalValue) -> date:
    if args:
        raise FormulaEvalError(FormulaError("#ARG!", "AUJOURDHUI n'attend aucun argument."))
    return date.today()


def _fn_concat(*args: EvalValue) -> str:
    if not args:
        raise FormulaEvalError(FormulaError("#ARG!", "CONCAT requiert au moins 1 argument."))
    return "".join(_to_text(val) for val in _iter_all_scalars(args))


def create_default_registry() -> FunctionRegistry:
    """Crée le registre par défaut avec les 14 fonctions de Mini-Excel."""
    reg = FunctionRegistry()
    reg.register_aliases(["SOMME", "SUM"], _fn_somme)
    reg.register_aliases(["MOYENNE", "AVERAGE"], _fn_moyenne)
    reg.register("MIN", _fn_min)
    reg.register("MAX", _fn_max)
    reg.register_aliases(["NB", "COUNT"], _fn_nb)
    reg.register_aliases(["NBVAL", "COUNTA"], _fn_nbval)
    reg.register_aliases(["SI", "IF"], _fn_si_lazy, lazy=True)
    reg.register_aliases(["ET", "AND"], _fn_et)
    reg.register_aliases(["OU", "OR"], _fn_ou)
    reg.register_aliases(["SOMME.SI", "SUMIF"], _fn_somme_si)
    reg.register_aliases(["NB.SI", "COUNTIF"], _fn_nb_si)
    reg.register_aliases(["ARRONDI", "ROUND"], _fn_arrondi)
    reg.register_aliases(["AUJOURDHUI", "TODAY"], _fn_aujourdhui)
    reg.register_aliases(["CONCAT", "CONCATENER", "CONCATENATE"], _fn_concat)
    return reg


class FormulaEngine:
    """Évaluateur AST indépendant de toute interface graphique."""

    def __init__(self, registry: FunctionRegistry | None = None) -> None:
        self.registry = registry or create_default_registry()

    def evaluate_formula(
        self,
        formula: str,
        resolver: CellValueResolver,
        current_sheet: str,
    ) -> CellScalar:
        """Analyse et évalue une formule textuelle en retournant un scalaire ou une FormulaError."""
        try:
            ast = parse_formula(formula)
            return self.evaluate_ast(ast, resolver, current_sheet)
        except FormulaSyntaxError as exc:
            return FormulaError("#SYNTAXE!", str(exc))
        except FormulaEvalError as exc:
            return exc.error

    def evaluate_ast(
        self,
        ast: ASTNode,
        resolver: CellValueResolver,
        current_sheet: str,
    ) -> CellScalar:
        """Évalue un AST déjà analysé."""
        try:
            result = self._eval_node(ast, resolver, current_sheet)
            if isinstance(result, RangeValue):
                raise FormulaEvalError(
                    FormulaError("#VALEUR!", "Une plage ne peut pas être affichée directement.")
                )
            return result
        except FormulaEvalError as exc:
            return exc.error

    def _eval_node(
        self,
        node: ASTNode,
        resolver: CellValueResolver,
        current_sheet: str,
    ) -> EvalValue:
        if isinstance(node, NumberNode):
            return node.value

        if isinstance(node, StringNode):
            return node.value

        if isinstance(node, BoolNode):
            return node.value

        if isinstance(node, CellRefNode):
            sheet = node.sheet_name or current_sheet
            if not resolver.sheet_exists(sheet):
                raise FormulaEvalError(
                    FormulaError("#REF!", f"Feuille introuvable : {sheet!r}")
                )
            if not resolver.is_valid_coord(sheet, node.row, node.col):
                raise FormulaEvalError(FormulaError("#REF!", "Référence hors limites."))
            val = resolver.get_cell_value(sheet, node.row, node.col)
            _propagate_error(val)
            return val

        if isinstance(node, RangeNode):
            sheet = node.sheet_name or node.start.sheet_name or current_sheet
            if not resolver.sheet_exists(sheet):
                raise FormulaEvalError(
                    FormulaError("#REF!", f"Feuille introuvable : {sheet!r}")
                )
            r1 = min(node.start.row, node.end.row)
            r2 = max(node.start.row, node.end.row)
            c1 = min(node.start.col, node.end.col)
            c2 = max(node.start.col, node.end.col)
            if not resolver.is_valid_coord(sheet, r1, c1) or not resolver.is_valid_coord(
                sheet, r2, c2
            ):
                raise FormulaEvalError(FormulaError("#REF!", "Plage de cellules hors limites."))
            rows = resolver.get_range_values(sheet, r1, c1, r2, c2)
            return RangeValue(sheet_name=sheet, r1=r1, c1=c1, r2=r2, c2=c2, rows=rows)

        if isinstance(node, UnaryOpNode):
            operand = self._eval_scalar(node.operand, resolver, current_sheet)
            num = _to_number(operand)
            if node.op == "-":
                return _normalize_number(-num)
            return _normalize_number(num)

        if isinstance(node, BinaryOpNode):
            return self._eval_binary(node, resolver, current_sheet)

        if isinstance(node, FunctionCallNode):
            entry = self.registry.get(node.name)
            if entry is None:
                raise FormulaEvalError(
                    FormulaError("#NOM?", f"Fonction inconnue : {node.name}")
                )
            if entry.lazy:
                return entry.func(
                    lambda child: self._eval_node(child, resolver, current_sheet),
                    node.args,
                )
            evaluated_args = tuple(
                self._eval_node(arg, resolver, current_sheet) for arg in node.args
            )
            return entry.func(*evaluated_args)

        raise FormulaEvalError(FormulaError("#SYNTAXE!", "Noeud d'expression inconnu."))

    def _eval_scalar(
        self,
        node: ASTNode,
        resolver: CellValueResolver,
        current_sheet: str,
    ) -> CellScalar:
        val = self._eval_node(node, resolver, current_sheet)
        if isinstance(val, RangeValue):
            raise FormulaEvalError(
                FormulaError("#VALEUR!", "Une plage n'est pas autorisée dans cette opération.")
            )
        return val

    def _eval_binary(
        self,
        node: BinaryOpNode,
        resolver: CellValueResolver,
        current_sheet: str,
    ) -> CellScalar:
        left = self._eval_scalar(node.left, resolver, current_sheet)
        right = self._eval_scalar(node.right, resolver, current_sheet)
        _propagate_error(left)
        _propagate_error(right)

        op = node.op
        if op == "&":
            return _to_text(left) + _to_text(right)

        if op in ("+", "-", "*", "/", "^"):
            lnum = _to_number(left)
            rnum = _to_number(right)
            if op == "+":
                return _normalize_number(lnum + rnum)
            if op == "-":
                return _normalize_number(lnum - rnum)
            if op == "*":
                return _normalize_number(lnum * rnum)
            if op == "/":
                if rnum == 0:
                    raise FormulaEvalError(FormulaError("#DIV/0!", "Division par zéro."))
                return _normalize_number(lnum / rnum)
            if op == "^":
                return _normalize_number(lnum**rnum)

        if op in ("=", "<>", "!=", "<", "<=", ">", ">="):
            return self._compare_values(op, left, right)

        raise FormulaEvalError(FormulaError("#SYNTAXE!", f"Opérateur inconnu : {op}"))

    @staticmethod
    def _compare_values(op: str, left: CellScalar, right: CellScalar) -> bool:
        # Normalisation si l'une des valeurs est None
        if left is None and right is None:
            return op in ("=", "<=", ">=")
        if left is None:
            left = 0 if isinstance(right, (int, float)) else ""
        if right is None:
            right = 0 if isinstance(left, (int, float)) else ""

        # Comparaison numérique homogène
        if (
            isinstance(left, (int, float))
            and not isinstance(left, bool)
            and isinstance(right, (int, float))
            and not isinstance(right, bool)
        ):
            lval, rval = float(left), float(right)
        elif isinstance(left, date) and isinstance(right, date):
            lval, rval = left, right
        elif isinstance(left, bool) and isinstance(right, bool):
            lval, rval = left, right
        else:
            lval = _to_text(left).casefold()
            rval = _to_text(right).casefold()

        if op == "=":
            return lval == rval
        if op in ("<>", "!="):
            return lval != rval
        if op == "<":
            return lval < rval  # type: ignore[operator]
        if op == "<=":
            return lval <= rval  # type: ignore[operator]
        if op == ">":
            return lval > rval  # type: ignore[operator]
        if op == ">=":
            return lval >= rval  # type: ignore[operator]
        raise FormulaEvalError(FormulaError("#SYNTAXE!", f"Comparateur inconnu : {op}"))
