"""Analyseur lexical et syntaxique sécurisé (sans eval) pour les formules."""

from __future__ import annotations

from dataclasses import dataclass
from enum import Enum
import re
from typing import Union


class FormulaSyntaxError(Exception):
    """Erreur levée lorsqu'une formule est syntaxiquement incorrecte."""


class TokenType(str, Enum):
    NUMBER = "NUMBER"
    STRING = "STRING"
    BOOL = "BOOL"
    CELL_REF = "CELL_REF"
    IDENT = "IDENT"
    SHEET_PREFIX = "SHEET_PREFIX"
    OP = "OP"
    LPAREN = "LPAREN"
    RPAREN = "RPAREN"
    SEMICOLON = "SEMICOLON"
    COLON = "COLON"
    EOF = "EOF"


@dataclass(frozen=True, slots=True)
class Token:
    kind: TokenType
    value: str
    position: int


@dataclass(frozen=True, slots=True)
class NumberNode:
    value: int | float


@dataclass(frozen=True, slots=True)
class StringNode:
    value: str


@dataclass(frozen=True, slots=True)
class BoolNode:
    value: bool


@dataclass(frozen=True, slots=True)
class CellRefNode:
    row: int
    col: int
    row_abs: bool
    col_abs: bool
    sheet_name: str | None = None


@dataclass(frozen=True, slots=True)
class RangeNode:
    start: CellRefNode
    end: CellRefNode
    sheet_name: str | None = None


@dataclass(frozen=True, slots=True)
class UnaryOpNode:
    op: str
    operand: ASTNode


@dataclass(frozen=True, slots=True)
class BinaryOpNode:
    op: str
    left: ASTNode
    right: ASTNode


@dataclass(frozen=True, slots=True)
class FunctionCallNode:
    name: str
    args: tuple[ASTNode, ...]


ASTNode = Union[
    NumberNode,
    StringNode,
    BoolNode,
    CellRefNode,
    RangeNode,
    UnaryOpNode,
    BinaryOpNode,
    FunctionCallNode,
]

_CELL_REF_RE = re.compile(r"^(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d*)$")
_NUMBER_RE = re.compile(r"(?:\d+(?:[.,]\d*)?|[.,]\d+)(?:[eE][+-]?\d+)?")
_IDENT_RE = re.compile(r"[A-Za-zÀ-ÖØ-öø-ÿ_][A-Za-zÀ-ÖØ-öø-ÿ0-9_.]*")


def _letters_to_col(letters: str) -> int:
    idx = 0
    for ch in letters.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _col_to_letters(col_idx: int) -> str:
    result: list[str] = []
    n = col_idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        result.append(chr(ord("A") + rem))
    return "".join(reversed(result))


def parse_cell_ref_token(text: str, sheet_name: str | None = None) -> CellRefNode:
    """Convertit un jeton de référence (ex: '$B$12') en CellRefNode."""
    match = _CELL_REF_RE.match(text)
    if not match:
        raise FormulaSyntaxError(f"Référence de cellule invalide : {text}")
    col_dollar, col_letters, row_dollar, row_digits = match.groups()
    col = _letters_to_col(col_letters)
    row = int(row_digits) - 1
    return CellRefNode(
        row=row,
        col=col,
        row_abs=bool(row_dollar),
        col_abs=bool(col_dollar),
        sheet_name=sheet_name,
    )


def tokenize(formula: str) -> list[Token]:
    """Découpe une formule (avec ou sans '=' initial) en jetons."""
    src = formula.strip()
    if src.startswith("="):
        src = src[1:]
    if not src.strip():
        raise FormulaSyntaxError("La formule est vide.")

    tokens: list[Token] = []
    i = 0
    length = len(src)

    while i < length:
        ch = src[i]
        if ch.isspace():
            i += 1
            continue

        # Chaîne entre guillemets doubles ("" échappe un guillemet)
        if ch == '"':
            start = i
            i += 1
            chars: list[str] = []
            closed = False
            while i < length:
                if src[i] == '"':
                    if i + 1 < length and src[i + 1] == '"':
                        chars.append('"')
                        i += 2
                    else:
                        i += 1
                        closed = True
                        break
                else:
                    chars.append(src[i])
                    i += 1
            if not closed:
                raise FormulaSyntaxError("Guillemet fermant manquant dans la formule.")
            tokens.append(Token(TokenType.STRING, "".join(chars), start))
            continue

        # Nom de feuille entre apostrophes : 'Feuille 2'!
        if ch == "'":
            start = i
            i += 1
            chars = []
            closed = False
            while i < length:
                if src[i] == "'":
                    if i + 1 < length and src[i + 1] == "'":
                        chars.append("'")
                        i += 2
                    else:
                        i += 1
                        closed = True
                        break
                else:
                    chars.append(src[i])
                    i += 1
            if not closed or i >= length or src[i] != "!":
                raise FormulaSyntaxError("Référence de feuille mal formée.")
            i += 1  # consomme '!'
            tokens.append(Token(TokenType.SHEET_PREFIX, "".join(chars), start))
            continue

        # Opérateurs à 2 caractères
        two = src[i : i + 2]
        if two in ("<=", ">=", "<>", "!="):
            tokens.append(Token(TokenType.OP, two, i))
            i += 2
            continue

        # Délimiteurs et opérateurs à 1 caractère
        if ch in "+-*/^=<>&":
            tokens.append(Token(TokenType.OP, ch, i))
            i += 1
            continue
        if ch == "(":
            tokens.append(Token(TokenType.LPAREN, ch, i))
            i += 1
            continue
        if ch == ")":
            tokens.append(Token(TokenType.RPAREN, ch, i))
            i += 1
            continue
        if ch == ";":
            tokens.append(Token(TokenType.SEMICOLON, ch, i))
            i += 1
            continue
        if ch == ":":
            tokens.append(Token(TokenType.COLON, ch, i))
            i += 1
            continue

        # Nombres littéraux (entiers ou décimaux avec '.' ou ',')
        num_match = _NUMBER_RE.match(src, i)
        if num_match and (ch.isdigit() or (ch in ".," and i + 1 < length and src[i + 1].isdigit())):
            raw_num = num_match.group(0)
            tokens.append(Token(TokenType.NUMBER, raw_num, i))
            i = num_match.end()
            continue

        # Références commençant par '$' ($A1, $A$1)
        if ch == "$":
            ref_match = re.match(r"\$[A-Za-z]{1,3}\$?[1-9]\d*", src[i:])
            if not ref_match:
                raise FormulaSyntaxError(f"Référence absolue invalide en position {i + 1}.")
            tokens.append(Token(TokenType.CELL_REF, ref_match.group(0), i))
            i += len(ref_match.group(0))
            continue

        # Identifiant, nom de fonction, booléen, feuille non quotée ou référence
        ident_match = _IDENT_RE.match(src, i)
        if ident_match:
            word = ident_match.group(0)
            end_pos = ident_match.end()
            # Vérifie préfixe de feuille non quoté : Feuille2!A1
            if end_pos < length and src[end_pos] == "!":
                tokens.append(Token(TokenType.SHEET_PREFIX, word, i))
                i = end_pos + 1
                continue

            # Vérifie référence mixte avec '$' devant la ligne (ex: A$1)
            if end_pos < length and src[end_pos] == "$":
                mixed_match = re.match(r"[A-Za-z]{1,3}\$[1-9]\d*", src[i:])
                if mixed_match:
                    tokens.append(Token(TokenType.CELL_REF, mixed_match.group(0), i))
                    i += len(mixed_match.group(0))
                    continue

            upper = word.upper()
            if upper in ("VRAI", "FAUX", "TRUE", "FALSE") and (
                end_pos >= length or src[end_pos] != "("
            ):
                tokens.append(Token(TokenType.BOOL, upper, i))
            elif _CELL_REF_RE.match(word) and (end_pos >= length or src[end_pos] != "("):
                tokens.append(Token(TokenType.CELL_REF, word, i))
            else:
                tokens.append(Token(TokenType.IDENT, word, i))
            i = end_pos
            continue

        raise FormulaSyntaxError(f"Caractère inattendu '{ch}' en position {i + 1}.")

    tokens.append(Token(TokenType.EOF, "", length))
    return tokens


class _Parser:
    """Parseur récursif descendant générant un AST."""

    def __init__(self, tokens: list[Token]) -> None:
        self.tokens = tokens
        self.pos = 0

    @property
    def current(self) -> Token:
        return self.tokens[self.pos]

    def _consume(self, kind: TokenType | None = None) -> Token:
        tok = self.current
        if kind is not None and tok.kind != kind:
            raise FormulaSyntaxError(
                f"Jeton attendu {kind.value}, reçu {tok.kind.value} ({tok.value!r})."
            )
        self.pos += 1
        return tok

    def parse(self) -> ASTNode:
        node = self._parse_comparison()
        if self.current.kind != TokenType.EOF:
            raise FormulaSyntaxError(
                f"Jeton inattendu '{self.current.value}' en fin de formule."
            )
        return node

    def _parse_comparison(self) -> ASTNode:
        node = self._parse_concat()
        while self.current.kind == TokenType.OP and self.current.value in (
            "=",
            "<>",
            "!=",
            "<",
            "<=",
            ">",
            ">=",
        ):
            op = self._consume().value
            right = self._parse_concat()
            node = BinaryOpNode(op, node, right)
        return node

    def _parse_concat(self) -> ASTNode:
        node = self._parse_additive()
        while self.current.kind == TokenType.OP and self.current.value == "&":
            op = self._consume().value
            right = self._parse_additive()
            node = BinaryOpNode(op, node, right)
        return node

    def _parse_additive(self) -> ASTNode:
        node = self._parse_multiplicative()
        while self.current.kind == TokenType.OP and self.current.value in ("+", "-"):
            op = self._consume().value
            right = self._parse_multiplicative()
            node = BinaryOpNode(op, node, right)
        return node

    def _parse_multiplicative(self) -> ASTNode:
        node = self._parse_power()
        while self.current.kind == TokenType.OP and self.current.value in ("*", "/"):
            op = self._consume().value
            right = self._parse_power()
            node = BinaryOpNode(op, node, right)
        return node

    def _parse_power(self) -> ASTNode:
        node = self._parse_unary()
        if self.current.kind == TokenType.OP and self.current.value == "^":
            op = self._consume().value
            right = self._parse_power()  # associativité à droite
            return BinaryOpNode(op, node, right)
        return node

    def _parse_unary(self) -> ASTNode:
        if self.current.kind == TokenType.OP and self.current.value in ("+", "-"):
            op = self._consume().value
            return UnaryOpNode(op, self._parse_unary())
        return self._parse_primary()

    def _parse_primary(self) -> ASTNode:
        tok = self.current

        if tok.kind == TokenType.NUMBER:
            self._consume()
            normalized = tok.value.replace(",", ".")
            if "." not in normalized and "e" not in normalized.lower():
                return NumberNode(int(normalized))
            return NumberNode(float(normalized))

        if tok.kind == TokenType.STRING:
            self._consume()
            return StringNode(tok.value)

        if tok.kind == TokenType.BOOL:
            self._consume()
            return BoolNode(tok.value in ("VRAI", "TRUE"))

        if tok.kind == TokenType.SHEET_PREFIX:
            sheet_name = self._consume().value
            return self._parse_reference_or_range(sheet_name)

        if tok.kind == TokenType.CELL_REF:
            return self._parse_reference_or_range(None)

        if tok.kind == TokenType.IDENT:
            ident = self._consume().value
            if self.current.kind != TokenType.LPAREN:
                raise FormulaSyntaxError(
                    f"Identifiant ou référence invalide : '{ident}'."
                )
            self._consume(TokenType.LPAREN)
            args: list[ASTNode] = []
            if self.current.kind != TokenType.RPAREN:
                args.append(self._parse_comparison())
                while self.current.kind == TokenType.SEMICOLON:
                    self._consume(TokenType.SEMICOLON)
                    args.append(self._parse_comparison())
            self._consume(TokenType.RPAREN)
            return FunctionCallNode(ident.upper(), tuple(args))

        if tok.kind == TokenType.LPAREN:
            self._consume(TokenType.LPAREN)
            inner = self._parse_comparison()
            self._consume(TokenType.RPAREN)
            return inner

        raise FormulaSyntaxError(f"Expression inattendue près de '{tok.value}'.")

    def _parse_reference_or_range(self, sheet_name: str | None) -> CellRefNode | RangeNode:
        first_tok = self._consume(TokenType.CELL_REF)
        start_ref = parse_cell_ref_token(first_tok.value, sheet_name=sheet_name)
        if self.current.kind == TokenType.COLON:
            self._consume(TokenType.COLON)
            if self.current.kind == TokenType.SHEET_PREFIX:
                end_sheet = self._consume().value
                if sheet_name is not None and end_sheet != sheet_name:
                    raise FormulaSyntaxError("Une plage ne peut pas couvrir deux feuilles.")
                sheet_name = end_sheet
            second_tok = self._consume(TokenType.CELL_REF)
            end_ref = parse_cell_ref_token(second_tok.value, sheet_name=sheet_name)
            return RangeNode(start=start_ref, end=end_ref, sheet_name=sheet_name)
        return start_ref


def parse_formula(formula: str) -> ASTNode:
    """Analyse une formule et retourne son arbre syntaxique abstrait (AST)."""
    tokens = tokenize(formula)
    return _Parser(tokens).parse()


def extract_dependencies(
    node: ASTNode,
    default_sheet: str,
) -> tuple[set[tuple[str, int, int]], list[tuple[str, int, int, int, int]]]:
    """Extrait les références directes et les plages référencées par un AST."""
    cells: set[tuple[str, int, int]] = set()
    ranges: list[tuple[str, int, int, int, int]] = []

    def visit(cur: ASTNode) -> None:
        if isinstance(cur, CellRefNode):
            target_sheet = cur.sheet_name or default_sheet
            cells.add((target_sheet, cur.row, cur.col))
        elif isinstance(cur, RangeNode):
            target_sheet = cur.sheet_name or cur.start.sheet_name or default_sheet
            r1 = min(cur.start.row, cur.end.row)
            r2 = max(cur.start.row, cur.end.row)
            c1 = min(cur.start.col, cur.end.col)
            c2 = max(cur.start.col, cur.end.col)
            ranges.append((target_sheet, r1, c1, r2, c2))
        elif isinstance(cur, UnaryOpNode):
            visit(cur.operand)
        elif isinstance(cur, BinaryOpNode):
            visit(cur.left)
            visit(cur.right)
        elif isinstance(cur, FunctionCallNode):
            for arg in cur.args:
                visit(arg)

    visit(node)
    return cells, ranges


def shift_formula_references(
    formula: str,
    axis: str,
    at_index: int,
    delta: int,
) -> str:
    """Décale les références relatives/mixtes lors d'insertion/suppression de ligne ou colonne.

    Les références absolues ($A ou $1) ne sont pas modifiées sur l'axe verrouillé.
    Les références inter-feuilles ne sont pas modifiées sur la feuille courante.
    """
    if not formula.strip().startswith("="):
        return formula

    try:
        tokens = tokenize(formula)
    except FormulaSyntaxError:
        return formula

    src = formula.strip()[1:]
    pieces: list[str] = []
    last_pos = 0
    in_other_sheet = False

    for tok in tokens:
        if tok.kind == TokenType.SHEET_PREFIX:
            in_other_sheet = True
            continue
        if tok.kind != TokenType.CELL_REF:
            in_other_sheet = False
            continue
        if in_other_sheet:
            in_other_sheet = False
            continue

        ref = parse_cell_ref_token(tok.value)
        new_row, new_col = ref.row, ref.col
        invalidated = False

        if axis == "row" and not ref.row_abs:
            if delta > 0 and ref.row >= at_index:
                new_row += delta
            elif delta < 0:
                if ref.row == at_index:
                    invalidated = True
                elif ref.row > at_index:
                    new_row += delta
        elif axis == "col" and not ref.col_abs:
            if delta > 0 and ref.col >= at_index:
                new_col += delta
            elif delta < 0:
                if ref.col == at_index:
                    invalidated = True
                elif ref.col > at_index:
                    new_col += delta

        if new_row < 0 or new_col < 0:
            invalidated = True

        if new_row != ref.row or new_col != ref.col or invalidated:
            pieces.append(src[last_pos : tok.position])
            if invalidated:
                pieces.append("#REF!")
            else:
                col_prefix = "$" if ref.col_abs else ""
                row_prefix = "$" if ref.row_abs else ""
                pieces.append(f"{col_prefix}{_col_to_letters(new_col)}{row_prefix}{new_row + 1}")
            last_pos = tok.position + len(tok.value)

    if last_pos == 0:
        return formula
    pieces.append(src[last_pos:])
    return "=" + "".join(pieces)


def shift_formula_by_offset(
    formula: str,
    row_delta: int,
    col_delta: int,
) -> str:
    """Décale les références relatives/mixtes d'une formule lors d'un copier-coller.

    - Les références absolues ($A ou $1) restent figées sur l'axe verrouillé.
    - Un décalage produisant des coordonnées négatives devient '#REF!'.
    """
    if (row_delta == 0 and col_delta == 0) or not formula.strip().startswith("="):
        return formula

    try:
        tokens = tokenize(formula)
    except FormulaSyntaxError:
        return formula

    src = formula.strip()[1:]
    pieces: list[str] = []
    last_pos = 0

    for tok in tokens:
        if tok.kind != TokenType.CELL_REF:
            continue

        ref = parse_cell_ref_token(tok.value)
        new_row = ref.row if ref.row_abs else ref.row + row_delta
        new_col = ref.col if ref.col_abs else ref.col + col_delta
        invalidated = new_row < 0 or new_col < 0

        if new_row != ref.row or new_col != ref.col or invalidated:
            pieces.append(src[last_pos : tok.position])
            if invalidated:
                pieces.append("#REF!")
            else:
                col_prefix = "$" if ref.col_abs else ""
                row_prefix = "$" if ref.row_abs else ""
                pieces.append(f"{col_prefix}{_col_to_letters(new_col)}{row_prefix}{new_row + 1}")
            last_pos = tok.position + len(tok.value)

    if last_pos == 0:
        return formula
    pieces.append(src[last_pos:])
    return "=" + "".join(pieces)

