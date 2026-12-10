"""Sauvegarde automatique et récupération après incident pour Mini-Excel."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, timezone
import json
import os
from pathlib import Path
import uuid

from mini_excel.core.workbook import Workbook
from mini_excel.fileio.native_format import NativeFormatError, load_workbook, save_workbook


def default_recovery_dir() -> Path:
    """Retourne le répertoire standard XDG de récupération Mini-Excel."""
    xdg_data = os.environ.get("XDG_DATA_HOME")
    base = Path(xdg_data) if xdg_data else Path.home() / ".local" / "share"
    return base / "Mini-Excel" / "recovery"


def _is_pid_running(pid: int) -> bool:
    if pid <= 0:
        return False
    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    except OSError:
        return False
    return True


@dataclass(slots=True)
class RecoveryEntry:
    """Métadonnées d'un instantané de récupération trouvé sur disque."""

    session_id: str
    recovery_path: Path
    meta_path: Path
    original_path: str | None
    saved_at: str
    pid: int


class AutosaveManager:
    """Gère les instantanés de sauvegarde automatique dans le dossier utilisateur."""

    def __init__(
        self,
        recovery_dir: Path | None = None,
        session_id: str | None = None,
    ) -> None:
        self.recovery_dir = recovery_dir or default_recovery_dir()
        self.session_id = session_id or f"{os.getpid()}_{uuid.uuid4().hex[:8]}"
        self.recovery_path = self.recovery_dir / f"recovery_{self.session_id}.mxl"
        self.meta_path = self.recovery_dir / f"recovery_{self.session_id}.meta.json"

    def save_recovery(self, workbook: Workbook) -> Path:
        """Enregistre un instantané .mxl sans altérer `file_path` ni `modified` du classeur."""
        self.recovery_dir.mkdir(parents=True, exist_ok=True)
        prev_path = workbook.file_path
        prev_modified = workbook.modified
        try:
            save_workbook(workbook, self.recovery_path)
        finally:
            workbook.file_path = prev_path
            workbook.modified = prev_modified

        meta = {
            "session_id": self.session_id,
            "pid": os.getpid(),
            "original_path": str(prev_path) if prev_path else None,
            "saved_at": datetime.now(timezone.utc).isoformat(),
        }
        tmp_meta = self.meta_path.with_suffix(".tmp")
        tmp_meta.write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(tmp_meta, self.meta_path)
        return self.recovery_path

    def clear_recovery(self) -> None:
        """Supprime les fichiers de récupération de la session courante (fermeture propre)."""
        self.recovery_path.unlink(missing_ok=True)
        self.meta_path.unlink(missing_ok=True)

    def list_orphaned_recoveries(self, *, ignore_live_pids: bool = True) -> list[RecoveryEntry]:
        """Liste les instantanés laissés par d'autres sessions interrompues."""
        if not self.recovery_dir.exists():
            return []

        entries: list[RecoveryEntry] = []
        for meta_file in sorted(self.recovery_dir.glob("recovery_*.meta.json")):
            try:
                payload = json.loads(meta_file.read_text(encoding="utf-8"))
            except (OSError, json.JSONDecodeError):
                continue

            sess_id = str(payload.get("session_id", ""))
            if not sess_id or sess_id == self.session_id:
                continue

            pid = int(payload.get("pid", -1))
            if ignore_live_pids and _is_pid_running(pid):
                continue

            mxl_file = self.recovery_dir / f"recovery_{sess_id}.mxl"
            if not mxl_file.exists():
                continue

            entries.append(
                RecoveryEntry(
                    session_id=sess_id,
                    recovery_path=mxl_file,
                    meta_path=meta_file,
                    original_path=payload.get("original_path"),
                    saved_at=str(payload.get("saved_at", "")),
                    pid=pid,
                )
            )
        return entries

    def restore_recovery(self, entry: RecoveryEntry) -> Workbook:
        """Charge le classeur récupéré et conserve l'état modifié + chemin d'origine."""
        if not entry.recovery_path.exists():
            raise NativeFormatError("Le fichier de récupération est introuvable.")
        wb = load_workbook(entry.recovery_path)
        wb.file_path = Path(entry.original_path) if entry.original_path else None
        wb.modified = True
        return wb

    def discard_recovery(self, entry: RecoveryEntry) -> None:
        """Supprime définitivement un instantané de récupération."""
        entry.recovery_path.unlink(missing_ok=True)
        entry.meta_path.unlink(missing_ok=True)
