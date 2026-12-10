"""Journal persistant (SQLite) de l'historique des commandes et saisies pour Mini-Excel."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
import os
from pathlib import Path
import sqlite3
from typing import Any


def default_history_db_path() -> Path:
    """Retourne le chemin XDG de la base SQLite d'historique des commandes."""
    xdg_data = os.environ.get("XDG_DATA_HOME")
    base = Path(xdg_data) if xdg_data else Path.home() / ".local" / "share"
    return base / "Mini-Excel" / "command_history.sqlite3"


@dataclass(frozen=True, slots=True)
class CommandHistoryEntry:
    """Entrée horodatée d'une commande ou saisie utilisateur."""

    id: int
    timestamp: str
    workbook_name: str
    sheet_name: str
    category: str
    action: str
    target: str
    command_text: str
    previous_text: str


class CommandHistoryStore:
    """Stockage persistant SQLite des commandes tapées et actions effectuées."""

    def __init__(self, db_path: Path | None = None) -> None:
        self.db_path = db_path or default_history_db_path()
        self._initialized = False

    def _connect(self) -> sqlite3.Connection:
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        conn = sqlite3.connect(str(self.db_path))
        conn.row_factory = sqlite3.Row
        if not self._initialized:
            self._init_schema(conn)
            self._initialized = True
        return conn

    @staticmethod
    def _init_schema(conn: sqlite3.Connection) -> None:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS command_history (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                timestamp TEXT NOT NULL,
                workbook_name TEXT NOT NULL,
                sheet_name TEXT NOT NULL,
                category TEXT NOT NULL,
                action TEXT NOT NULL,
                target TEXT NOT NULL,
                command_text TEXT NOT NULL,
                previous_text TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_command_history_ts
            ON command_history (id DESC)
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS history_settings (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL
            )
            """
        )
        conn.commit()

    def get_keep_history_preference(self) -> bool | None:
        """Retourne True/False si l'utilisateur a choisi, ou None si pas encore demandé."""
        with self._connect() as conn:
            row = conn.execute(
                "SELECT value FROM history_settings WHERE key = 'keep_command_history'"
            ).fetchone()
            if row is None:
                return None
            val = str(row["value"]).strip().lower()
            if val in ("1", "true", "yes", "oui"):
                return True
            if val in ("0", "false", "no", "non"):
                return False
            return None

    def set_keep_history_preference(self, enabled: bool) -> None:
        """Enregistre la préférence utilisateur de conservation de l'historique."""
        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO history_settings (key, value)
                VALUES ('keep_command_history', ?)
                ON CONFLICT(key) DO UPDATE SET value = excluded.value
                """,
                ("true" if enabled else "false",),
            )
            conn.commit()

    def append(
        self,
        *,
        workbook_name: str,
        sheet_name: str,
        category: str,
        action: str,
        target: str = "",
        command_text: str = "",
        previous_text: str = "",
        timestamp: str | None = None,
    ) -> CommandHistoryEntry:
        """Enregistre une commande dans la base SQLite et retourne l'entrée créée."""
        ts = timestamp or datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self._connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO command_history (
                    timestamp, workbook_name, sheet_name, category,
                    action, target, command_text, previous_text
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    ts,
                    workbook_name,
                    sheet_name,
                    category,
                    action,
                    target,
                    command_text,
                    previous_text,
                ),
            )
            conn.commit()
            entry_id = int(cur.lastrowid or 0)
        return CommandHistoryEntry(
            id=entry_id,
            timestamp=ts,
            workbook_name=workbook_name,
            sheet_name=sheet_name,
            category=category,
            action=action,
            target=target,
            command_text=command_text,
            previous_text=previous_text,
        )

    def query(
        self,
        *,
        search: str = "",
        category: str = "Toutes",
        workbook_name: str | None = None,
        limit: int = 1000,
    ) -> list[CommandHistoryEntry]:
        """Recherche les entrées d'historique de la plus récente à la plus ancienne."""
        clauses: list[str] = []
        params: list[Any] = []

        if category and category != "Toutes":
            clauses.append("category = ?")
            params.append(category)

        if workbook_name is not None:
            clauses.append("workbook_name = ?")
            params.append(workbook_name)

        q = search.strip()
        if q:
            like = f"%{q}%"
            clauses.append(
                "(command_text LIKE ? OR action LIKE ? OR target LIKE ? "
                "OR sheet_name LIKE ? OR workbook_name LIKE ?)"
            )
            params.extend([like, like, like, like, like])

        where_sql = ("WHERE " + " AND ".join(clauses)) if clauses else ""
        sql = f"""
            SELECT id, timestamp, workbook_name, sheet_name, category,
                   action, target, command_text, previous_text
            FROM command_history
            {where_sql}
            ORDER BY id DESC
            LIMIT ?
        """
        params.append(max(1, limit))

        with self._connect() as conn:
            rows = conn.execute(sql, params).fetchall()

        return [
            CommandHistoryEntry(
                id=int(row["id"]),
                timestamp=str(row["timestamp"]),
                workbook_name=str(row["workbook_name"]),
                sheet_name=str(row["sheet_name"]),
                category=str(row["category"]),
                action=str(row["action"]),
                target=str(row["target"]),
                command_text=str(row["command_text"]),
                previous_text=str(row["previous_text"]),
            )
            for row in rows
        ]

    def list_categories(self) -> list[str]:
        """Retourne les catégories distinctes présentes dans l'historique."""
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT DISTINCT category FROM command_history ORDER BY category ASC"
            ).fetchall()
        return [str(r["category"]) for r in rows]

    def count(self) -> int:
        """Retourne le nombre total de commandes enregistrées."""
        with self._connect() as conn:
            row = conn.execute("SELECT COUNT(*) AS cnt FROM command_history").fetchone()
        return int(row["cnt"]) if row is not None else 0

    def clear_all(self) -> int:
        """Supprime tout l'historique conservé et retourne le nombre d'entrées supprimées."""
        with self._connect() as conn:
            cur = conn.execute("DELETE FROM command_history")
            conn.commit()
            return int(cur.rowcount or 0)
