"""Utilitaires de conversion de formules, couleurs et formats entre Mini-Excel et XLSX."""

from __future__ import annotations

from typing import Any

from mini_excel.core.formula_engine import create_default_registry
from mini_excel.core.formula_parser import FormulaSyntaxError, TokenType, tokenize

_SUPPORTED_FUNCTIONS = set(create_default_registry().registered_names())

_FR_TO_EN_FUNCTIONS: dict[str, str] = {
    "SOMME": "SUM",
    "MOYENNE": "AVERAGE",
    "MIN": "MIN",
    "MAX": "MAX",
    "NB": "COUNT",
    "NBVAL": "COUNTA",
    "SI": "IF",
    "ET": "AND",
    "OU": "OR",
    "SOMME.SI": "SUMIF",
    "NB.SI": "COUNTIF",
    "ARRONDI": "ROUND",
    "AUJOURDHUI": "TODAY",
    "CONCAT": "CONCATENATE",
    "CONCATENER": "CONCATENATE",
}


class XlsxFormatError(Exception):
    """Erreur levée lors de l'importation ou l'exportation d'un fichier XLSX."""


def excel_formula_to_mini(formula: str) -> tuple[str, list[str]]:
    """Convertit une formule stockée dans un fichier XLSX vers la syntaxe Mini-Excel.

    Dans le XML OpenXML (.xlsx), Excel stocke les noms de fonctions en anglais
    (éventuellement préfixés par `_xlfn.`) et utilise la virgule `,` comme
    séparateur d'arguments.
    """
    warnings: list[str] = []
    if not formula.startswith("="):
        return formula, warnings

    # Remplace ',' hors chaînes/apostrophes par ';' et supprime '_xlfn.'
    out: list[str] = ["="]
    in_double = False
    in_single = False
    src = formula[1:]
    i = 0
    while i < len(src):
        ch = src[i]
        if ch == '"' and not in_single:
            in_double = not in_double
            out.append(ch)
            i += 1
            continue
        if ch == "'" and not in_double:
            in_single = not in_single
            out.append(ch)
            i += 1
            continue
        if not in_double and not in_single:
            if src[i : i + 6].lower() == "_xlfn.":
                i += 6
                continue
            if ch == ",":
                out.append(";")
                i += 1
                continue
        out.append(ch)
        i += 1

    converted = "".join(out)
    try:
        tokens = tokenize(converted)
        for tok in tokens:
            if tok.kind == TokenType.IDENT:
                if tok.value.upper() not in _SUPPORTED_FUNCTIONS:
                    warnings.append(
                        f"Fonction Excel non prise en charge : {tok.value.upper()}"
                    )
    except FormulaSyntaxError:
        warnings.append(f"Formule Excel non reconnue : {formula}")

    return converted, warnings


def mini_formula_to_excel(formula: str) -> str:
    """Convertit une formule Mini-Excel vers la syntaxe OpenXML (.xlsx)."""
    if not formula.strip().startswith("="):
        return formula

    try:
        tokens = tokenize(formula)
    except FormulaSyntaxError:
        return formula

    src = formula.strip()[1:]
    pieces: list[str] = ["="]
    cursor = 0

    for tok in tokens:
        if tok.kind == TokenType.EOF:
            break
        pieces.append(src[cursor : tok.position])
        if tok.kind == TokenType.SEMICOLON:
            pieces.append(",")
        elif tok.kind == TokenType.IDENT:
            pieces.append(_FR_TO_EN_FUNCTIONS.get(tok.value.upper(), tok.value.upper()))
        elif tok.kind == TokenType.NUMBER:
            pieces.append(tok.value.replace(",", "."))
        elif tok.kind == TokenType.BOOL:
            pieces.append("TRUE" if tok.value in ("VRAI", "TRUE") else "FALSE")
        else:
            pieces.append(src[tok.position : tok.position + len(tok.value)])
        cursor = tok.position + len(tok.value)

    pieces.append(src[cursor:])
    return "".join(pieces)


def excel_numfmt_to_mini(fmt: str | None) -> str | None:
    """Traduit un format numérique Excel vers le code interne Mini-Excel."""
    if not fmt or fmt.strip().lower() == "general":
        return None
    clean = fmt.strip()
    low = clean.lower().replace("\\", "").replace('"', "")

    if clean in ("0", "#,##0"):
        return "number_0"
    if clean in ("0.00", "#,##0.00"):
        return "number_2"
    if "€" in clean:
        return "currency_eur"
    if clean.startswith("$") or "[$" in low:
        return "currency_usd"
    if clean == "0%":
        return "percent_0"
    if clean in ("0.00%", "0.0%"):
        return "percent_2" if "0.00" in clean else "0.0%"
    if low in ("dd/mm/yyyy", "dd/mm/yyyy;@", "jj/mm/aaaa"):
        return "date_fr"
    if low in ("yyyy-mm-dd", "aaaa-mm-jj"):
        return "date_iso"
    if low in ("dd/mm/yy", "jj/mm/aa"):
        return "date_short"
    if clean == "@":
        return "@"
    return clean


def mini_numfmt_to_excel(fmt: str | None) -> str:
    """Traduit un code de format Mini-Excel vers un format OpenPyXL."""
    mapping = {
        None: "General",
        "general": "General",
        "number_0": "#,##0",
        "number_2": "#,##0.00",
        "currency_eur": '#,##0.00 "€"',
        "currency_usd": "$#,##0.00",
        "percent_0": "0%",
        "percent_2": "0.00%",
        "date_fr": "dd/mm/yyyy",
        "date_iso": "yyyy-mm-dd",
        "date_short": "dd/mm/yy",
        "date_text": "dd mmm yyyy",
        "@": "@",
    }
    return mapping.get(fmt, fmt or "General")


def excel_color_to_hex(color_obj: Any) -> str | None:
    """Extrait un code hex #RRGGBB depuis un objet Color d'OpenPyXL."""
    if color_obj is None:
        return None
    color_type = getattr(color_obj, "type", None)
    rgb = getattr(color_obj, "rgb", None)
    if color_type == "rgb" and isinstance(rgb, str):
        hex_str = rgb.strip()
        if len(hex_str) == 8:
            if hex_str.upper() == "00000000":
                return None
            return f"#{hex_str[2:].lower()}"
        if len(hex_str) == 6:
            return f"#{hex_str.lower()}"
    return None
