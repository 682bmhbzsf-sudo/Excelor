"""Modèles de macros, bibliothèque personnelle et utilitaires (sans eval() ni Qt)."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime, timezone
import json
import os
from pathlib import Path
import re
from typing import Any
import uuid

MAX_MACRO_REPEAT = 500
VALID_MACRO_SCOPES = ("workbook", "global")

MACRO_STEP_TYPES: tuple[tuple[str, str], ...] = (
    ("set_cell", "Saisir une valeur ou formule"),
    ("clear_range", "Effacer le contenu d'une plage"),
    ("autofill", "Incrémenter / recopier une série"),
    ("apply_style", "Appliquer un style (gras, couleurs, alignement)"),
    ("apply_number_format", "Appliquer un format de nombre"),
    ("apply_border", "Appliquer des bordures"),
    ("clear_formatting", "Effacer la mise en forme"),
    ("merge_cells", "Fusionner les cellules"),
    ("unmerge_cells", "Scinder les cellules"),
    ("insert_row", "Insérer une ligne"),
    ("delete_row", "Supprimer une ligne"),
    ("insert_col", "Insérer une colonne"),
    ("delete_col", "Supprimer une colonne"),
    ("move_cursor", "Sélectionner / déplacer le curseur"),
    ("add_sheet", "Ajouter une feuille"),
    ("select_sheet", "Activer une feuille"),
    ("rename_sheet", "Renommer la feuille active"),
    ("sort", "Trier les données"),
    ("remove_duplicates", "Supprimer les doublons"),
    ("clear_filters", "Effacer tous les filtres"),
)

_STEP_LABEL_MAP: dict[str, str] = dict(MACRO_STEP_TYPES)
_CELL_RE = re.compile(r"^\$?([A-Za-z]{1,4})\$?([1-9][0-9]*)$")


def default_macro_library_path() -> Path:
    """Retourne le chemin XDG du fichier JSON des macros personnelles."""
    xdg_data = os.environ.get("XDG_DATA_HOME")
    base = Path(xdg_data) if xdg_data else Path.home() / ".local" / "share"
    return base / "Mini-Excel" / "macros.json"


def _utc_now_iso() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")


def _col_letters_to_idx(letters: str) -> int:
    idx = 0
    for ch in letters.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _idx_to_col_letters(col_idx: int) -> str:
    if col_idx < 0:
        return "A"
    chars: list[str] = []
    n = col_idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        chars.append(chr(ord("A") + rem))
    return "".join(reversed(chars))


def parse_cell_coord(ref_text: str) -> tuple[int, int]:
    """Convertit une référence 'B3' ou '$B$3' en (row, col) 0-indexé."""
    match = _CELL_RE.match(ref_text.strip())
    if match is None:
        raise ValueError(f"Référence de cellule invalide : {ref_text!r}")
    col_letters, row_str = match.group(1), match.group(2)
    return int(row_str) - 1, _col_letters_to_idx(col_letters)


def parse_range_ref(ref_text: str) -> tuple[int, int, int, int]:
    """Convertit 'A1:C5' ou 'B2' en (r1, c1, r2, c2) normalisé."""
    clean = ref_text.strip()
    if not clean:
        raise ValueError("La référence de plage ne peut pas être vide.")
    if ":" in clean:
        left, right = clean.split(":", 1)
        r1, c1 = parse_cell_coord(left)
        r2, c2 = parse_cell_coord(right)
        return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)
    r, c = parse_cell_coord(clean)
    return r, c, r, c


def format_range_label(r1: int, c1: int, r2: int, c2: int) -> str:
    """Formate (r1, c1, r2, c2) en 'A1' ou 'A1:C5'."""
    tl = f"{_idx_to_col_letters(c1)}{r1 + 1}"
    if r1 == r2 and c1 == c2:
        return tl
    br = f"{_idx_to_col_letters(c2)}{r2 + 1}"
    return f"{tl}:{br}"


class MacroError(Exception):
    """Erreur de validation ou d'exécution d'une macro."""


@dataclass(slots=True)
class MacroStep:
    """Une étape atomique, sûre et sérialisable d'une macro."""

    kind: str
    params: dict[str, Any] = field(default_factory=dict)
    enabled: bool = True

    def to_dict(self) -> dict[str, Any]:
        return {
            "kind": self.kind,
            "params": dict(self.params),
            "enabled": bool(self.enabled),
        }

    @classmethod
    def from_dict(cls, payload: dict[str, Any]) -> MacroStep:
        kind = str(payload.get("kind", "")).strip()
        if kind not in _STEP_LABEL_MAP:
            raise MacroError(f"Type d'étape de macro inconnu : {kind!r}")
        raw_params = payload.get("params", {})
        if not isinstance(raw_params, dict):
            raw_params = {}
        return cls(
            kind=kind,
            params=dict(raw_params),
            enabled=bool(payload.get("enabled", True)),
        )

    def clone(self) -> MacroStep:
        return MacroStep.from_dict(self.to_dict())

    def summary(self) -> str:
        """Retourne un résumé lisible en français de cette étape."""
        p = self.params
        target = str(p.get("target", "SELECTION") or "SELECTION")
        if target == "SELECTION":
            target_lbl = "sélection active"
        else:
            target_lbl = target

        if self.kind == "set_cell":
            val = str(p.get("value", ""))
            if p.get("relative"):
                ro = int(p.get("row_offset", 0))
                co = int(p.get("col_offset", 0))
                return f"Saisir « {val} » à (Δlig={ro:+d}, Δcol={co:+d})"
            return f"Saisir « {val} » dans {target_lbl}"
        if self.kind == "clear_range":
            return f"Effacer {target_lbl}"
        if self.kind == "autofill":
            if p.get("rows_down"):
                return f"Incrémenter (+1) vers le bas sur {int(p['rows_down'])} ligne(s)"
            src = str(p.get("source", "SELECTION"))
            mode = "recopier" if p.get("copy_only") else "incrémenter"
            return f"Série ({mode}) de {src} vers {target_lbl}"
        if self.kind == "apply_style":
            attrs = [
                f"{k}={v}"
                for k, v in p.items()
                if k not in ("target", "relative", "row_offset", "col_offset") and v is not None
            ]
            return f"Style ({', '.join(attrs) or 'personnalisé'}) sur {target_lbl}"
        if self.kind == "apply_number_format":
            fmt = p.get("number_format") or "Standard"
            return f"Format numérique « {fmt} » sur {target_lbl}"
        if self.kind == "apply_border":
            return f"Bordures « {p.get('preset', 'all')} » sur {target_lbl}"
        if self.kind == "clear_formatting":
            return f"Effacer la mise en forme sur {target_lbl}"
        if self.kind == "merge_cells":
            return f"Fusionner {target_lbl}"
        if self.kind == "unmerge_cells":
            return f"Scinder les fusions sur {target_lbl}"
        if self.kind == "insert_row":
            if p.get("relative"):
                return f"Insérer une ligne à Δlig={int(p.get('row_offset', 0)):+d}"
            return f"Insérer une ligne en position {int(p.get('index', 0)) + 1}"
        if self.kind == "delete_row":
            if p.get("relative"):
                return f"Supprimer la ligne à Δlig={int(p.get('row_offset', 0)):+d}"
            return f"Supprimer la ligne {int(p.get('index', 0)) + 1}"
        if self.kind == "insert_col":
            if p.get("relative"):
                return f"Insérer une colonne à Δcol={int(p.get('col_offset', 0)):+d}"
            return f"Insérer une colonne ({_idx_to_col_letters(int(p.get('index', 0)))})"
        if self.kind == "delete_col":
            if p.get("relative"):
                return f"Supprimer la colonne à Δcol={int(p.get('col_offset', 0)):+d}"
            return f"Supprimer la colonne {_idx_to_col_letters(int(p.get('index', 0)))}"
        if self.kind == "move_cursor":
            if p.get("relative"):
                return (
                    f"Déplacer le curseur (Δlig={int(p.get('row_offset', 0)):+d}, "
                    f"Δcol={int(p.get('col_offset', 0)):+d})"
                )
            return f"Sélectionner {target_lbl}"
        if self.kind == "add_sheet":
            name = p.get("name")
            return f"Ajouter une feuille « {name} »" if name else "Ajouter une nouvelle feuille"
        if self.kind == "select_sheet":
            return f"Activer la feuille « {p.get('name', '')} »"
        if self.kind == "rename_sheet":
            return f"Renommer la feuille active en « {p.get('name', '')} »"
        if self.kind == "sort":
            col_ltr = _idx_to_col_letters(int(p.get("key_col", 0)))
            sens = "croissant" if p.get("ascending", True) else "décroissant"
            return f"Trier par colonne {col_ltr} ({sens})"
        if self.kind == "remove_duplicates":
            cols = ", ".join(_idx_to_col_letters(int(c)) for c in p.get("key_cols", [0]))
            return f"Supprimer les doublons (colonnes : {cols})"
        if self.kind == "clear_filters":
            return "Effacer tous les filtres"
        return _STEP_LABEL_MAP.get(self.kind, self.kind)


@dataclass(slots=True)
class MacroDefinition:
    """Définition complète d'une macro nommée et réutilisable."""

    name: str
    steps: list[MacroStep] = field(default_factory=list)
    description: str = ""
    shortcut: str = ""
    scope: str = "workbook"
    macro_id: str = field(default_factory=lambda: uuid.uuid4().hex[:12])
    created_at: str = field(default_factory=_utc_now_iso)
    updated_at: str = field(default_factory=_utc_now_iso)

    def __post_init__(self) -> None:
        self.name = self.name.strip()
        if not self.name:
            raise MacroError("Le nom de la macro ne peut pas être vide.")
        if self.scope not in VALID_MACRO_SCOPES:
            self.scope = "workbook"
        self.shortcut = self.shortcut.strip()

    def to_dict(self) -> dict[str, Any]:
        return {
            "macro_id": self.macro_id,
            "name": self.name,
            "description": self.description,
            "shortcut": self.shortcut,
            "scope": self.scope,
            "created_at": self.created_at,
            "updated_at": self.updated_at,
            "steps": [s.to_dict() for s in self.steps],
        }

    @classmethod
    def from_dict(cls, payload: dict[str, Any]) -> MacroDefinition:
        name = str(payload.get("name", "")).strip()
        if not name:
            raise MacroError("Nom de macro manquant.")
        raw_steps = payload.get("steps", [])
        if not isinstance(raw_steps, list):
            raise MacroError(f"Étapes invalides pour la macro {name!r}.")
        steps = [MacroStep.from_dict(item) for item in raw_steps if isinstance(item, dict)]
        now = _utc_now_iso()
        return cls(
            macro_id=str(payload.get("macro_id") or uuid.uuid4().hex[:12]),
            name=name,
            description=str(payload.get("description", "")),
            shortcut=str(payload.get("shortcut", "")),
            scope=str(payload.get("scope", "workbook")),
            steps=steps,
            created_at=str(payload.get("created_at") or now),
            updated_at=str(payload.get("updated_at") or now),
        )

    def clone(self, new_name: str | None = None, new_scope: str | None = None) -> MacroDefinition:
        data = self.to_dict()
        if new_name is not None:
            data["macro_id"] = uuid.uuid4().hex[:12]
            data["name"] = new_name
            data["created_at"] = _utc_now_iso()
            data["updated_at"] = data["created_at"]
        if new_scope is not None:
            data["scope"] = new_scope
        return MacroDefinition.from_dict(data)


@dataclass(frozen=True, slots=True)
class MacroExecutionResult:
    """Compte-rendu d'exécution d'une macro."""

    macro_name: str
    steps_executed: int
    iterations: int
    final_active_cell: tuple[int, int]
    final_selection: tuple[int, int, int, int]
    sheets_changed: bool
    structure_changed: bool
    warnings: list[str] = field(default_factory=list)


class PersonalMacroLibrary:
    """Bibliothèque locale persistante (JSON) de macros personnelles réutilisables."""

    def __init__(self, library_path: Path | None = None) -> None:
        self.library_path = library_path or default_macro_library_path()

    def load_macros(self) -> list[MacroDefinition]:
        if not self.library_path.exists():
            return []
        try:
            raw = json.loads(self.library_path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            raise MacroError(f"Impossible de lire la bibliothèque de macros : {exc}") from exc
        raw_list = raw.get("macros", []) if isinstance(raw, dict) else []
        macros: list[MacroDefinition] = []
        for item in raw_list:
            if isinstance(item, dict):
                try:
                    m = MacroDefinition.from_dict(item)
                    m.scope = "global"
                    macros.append(m)
                except MacroError:
                    continue
        return macros

    def save_macros(self, macros: list[MacroDefinition]) -> None:
        self.library_path.parent.mkdir(parents=True, exist_ok=True)
        payload = {
            "version": "1.0",
            "updated_at": _utc_now_iso(),
            "macros": [
                {**m.to_dict(), "scope": "global"}
                for m in macros
            ],
        }
        self.library_path.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    def upsert_macro(self, macro: MacroDefinition) -> MacroDefinition:
        macros = self.load_macros()
        stored = macro.clone()
        stored.scope = "global"
        stored.updated_at = _utc_now_iso()

        replaced = False
        for i, existing in enumerate(macros):
            if existing.macro_id == stored.macro_id or existing.name.casefold() == stored.name.casefold():
                stored.macro_id = existing.macro_id
                macros[i] = stored
                replaced = True
                break
        if not replaced:
            macros.append(stored)
        self.save_macros(macros)
        return stored

    def delete_macro(self, macro_id: str) -> bool:
        macros = self.load_macros()
        kept = [m for m in macros if m.macro_id != macro_id]
        if len(kept) == len(macros):
            return False
        self.save_macros(kept)
        return True


def export_macro_to_json(macro: MacroDefinition, path: Path) -> Path:
    """Exporte une macro au format JSON autonome."""
    target = Path(path)
    if target.suffix.lower() != ".json":
        target = target.with_suffix(".json")
    payload = {
        "application": "Mini-Excel",
        "type": "macro",
        "version": "1.0",
        "macro": macro.to_dict(),
    }
    target.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return target


def import_macro_from_json(path: Path) -> MacroDefinition:
    """Importe une macro depuis un fichier JSON."""
    source = Path(path)
    try:
        payload = json.loads(source.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise MacroError(f"Fichier macro JSON invalide : {exc}") from exc
    if isinstance(payload, dict) and "macro" in payload and isinstance(payload["macro"], dict):
        return MacroDefinition.from_dict(payload["macro"])
    if isinstance(payload, dict) and "name" in payload:
        return MacroDefinition.from_dict(payload)
    raise MacroError("Format de fichier macro non reconnu.")
