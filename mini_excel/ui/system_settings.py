"""Panneau des paramètres système de Mini-Excel.

Affiche la version de l'application, la date de la version courante, la date
de sortie officielle, la date de la dernière vérification (persistée) et la
liste des bibliothèques open source utilisées avec leur licence.
"""

from __future__ import annotations

import json
import sys
from datetime import datetime
from importlib import metadata
from pathlib import Path
from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QDialog,
    QHBoxLayout,
    QLabel,
    QPlainTextEdit,
    QPushButton,
    QTabWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

APP_NAME = "Mini-Excel"
APP_VERSION = "1.1.0"
APP_RELEASE_DATE = "2026-12-10"  # CHANGELOG.md — [1.1.0]

_SETTINGS_DIR = Path.home() / ".local" / "share" / "Mini-Excel"
_SETTINGS_PATH = _SETTINGS_DIR / "system_settings.json"


def _installed_version(name: str) -> str:
    try:
        return metadata.version(name)
    except metadata.PackageNotFoundError:
        return "non installée"


# Licences des dépendances directes (source : fichiers LICENSE des projets).
DIRECT_DEPENDENCIES: list[dict[str, str]] = [
    {
        "name": "Python",
        "version": sys.version.split()[0],
        "license": "Python Software Foundation License (PSF-2.0)",
        "role": "Langage d'exécution",
    },
    {
        "name": "PySide6 / Qt6",
        "version": _installed_version("PySide6"),
        "license": "LGPL-3.0-only (ou GPL-3.0 / commerciale)",
        "role": "Interface graphique",
    },
    {
        "name": "shiboken6",
        "version": _installed_version("shiboken6"),
        "license": "LGPL-3.0-only",
        "role": "Liaisons Python de Qt",
    },
    {
        "name": "openpyxl",
        "version": _installed_version("openpyxl"),
        "license": "MIT",
        "role": "Import/export .xlsx",
    },
    {
        "name": "matplotlib",
        "version": _installed_version("matplotlib"),
        "license": "Matplotlib License (BSD-compatible)",
        "role": "Rendu des graphiques",
    },
    {
        "name": "pytest",
        "version": _installed_version("pytest"),
        "license": "MIT",
        "role": "Tests automatisés (développement)",
    },
]

# Traduction des classificateurs PyPI vers des noms de licence lisibles.
_CLASSIFIER_LICENSES = [
    ("License :: OSI Approved :: MIT License", "MIT"),
    ("License :: OSI Approved :: Apache Software License", "Apache-2.0"),
    ("License :: OSI Approved :: BSD License", "BSD"),
    ("License :: OSI Approved :: GNU Lesser General Public License v3", "LGPL-3.0"),
    ("License :: OSI Approved :: GNU General Public License v3", "GPL-3.0"),
    ("License :: OSI Approved :: Python Software Foundation License", "PSF-2.0"),
    ("License :: OSI Approved :: Mozilla Public License 2.0", "MPL-2.0"),
]

# Survivals pour les paquets dont les métadonnées sont ambiguës.
_KNOWN_LICENSES = {
    "contourpy": "BSD-3-Clause",
    "cycler": "BSD-3-Clause",
    "et-xmlfile": "MIT",
    "fonttools": "MIT",
    "iniconfig": "MIT",
    "kiwisolver": "BSD-3-Clause",
    "numpy": "BSD-3-Clause",
    "packaging": "Apache-2.0 / BSD-2-Clause",
    "pillow": "MIT-CMU (HPND)",
    "pluggy": "MIT",
    "pygments": "BSD-2-Clause",
    "pyparsing": "MIT",
    "python-dateutil": "Apache-2.0 / BSD-3-Clause",
    "tzdata": "Apache-2.0",
    "shiboken6": "LGPL-3.0-only",
    "pyside6": "LGPL-3.0-only",
    "openpyxl": "MIT",
    "matplotlib": "Matplotlib License (BSD-compatible)",
    "pytest": "MIT",
}


def detect_license(dist_name: str) -> str:
    """Détecte la licence d'un paquet installé (métadonnées ou table connue)."""
    key = dist_name.lower().replace("_", "-")
    if key in _KNOWN_LICENSES:
        return _KNOWN_LICENSES[key]
    try:
        dist = metadata.distribution(dist_name)
    except metadata.PackageNotFoundError:
        return "inconnue"
    msg = dist.metadata
    expression = (msg.get("License-Expression") or "").strip()
    if expression:
        return expression
    for classifier, label in _CLASSIFIER_LICENSES:
        if classifier in (msg.get_all("Classifier") or []):
            return label
    license_field = (msg.get("License") or "").strip().replace("\n", " ")
    return license_field[:60] if license_field else "inconnue"


def list_installed_libraries() -> list[tuple[str, str, str]]:
    """Retourne (nom, version, licence) pour chaque paquet installé, trié."""
    entries: list[tuple[str, str, str]] = []
    for dist in metadata.distributions():
        name = dist.metadata.get("Name") or (dist.name or "?")
        version = dist.version
        entries.append((name, version, detect_license(name)))
    entries.sort(key=lambda item: item[0].lower())
    return entries


class SystemSettingsStore:
    """Persistance JSON des dates liées à la version (installation, vérification)."""

    def __init__(self, path: Path = _SETTINGS_PATH) -> None:
        self.path = path
        self._data = self._load()

    def _load(self) -> dict[str, Any]:
        try:
            return json.loads(self.path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return {}

    def _save(self) -> None:
        try:
            self.path.parent.mkdir(parents=True, exist_ok=True)
            self.path.write_text(
                json.dumps(self._data, indent=2, ensure_ascii=False), encoding="utf-8"
            )
        except OSError:
            pass

    @property
    def build_date(self) -> str:
        """Date d'installation de la version courante (créée au premier lancement)."""
        if not self._data.get("build_date"):
            self._data["build_date"] = datetime.now().strftime("%Y-%m-%d %H:%M")
            self._save()
        return self._data["build_date"]

    @property
    def last_check(self) -> str:
        return self._data.get("last_check") or "jamais"

    def mark_checked(self, summary: str) -> None:
        self._data["last_check"] = datetime.now().strftime("%Y-%m-%d %H:%M")
        self._data["last_check_summary"] = summary
        self._save()


class SystemSettingsDialog(QDialog):
    """Fenêtre « Paramètres système » : version, dates et licences."""

    def __init__(self, parent: Any = None, store: SystemSettingsStore | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Paramètres système — Mini-Excel")
        self.resize(860, 640)
        self.store = store or SystemSettingsStore()

        layout = QVBoxLayout(self)
        self.tabs = QTabWidget(self)
        layout.addWidget(self.tabs, stretch=1)

        self.tabs.addTab(self._build_version_tab(), "Version")
        self.tabs.addTab(self._build_libraries_tab(), "Bibliothèques et licences")

    # ------------------------------------------------------------------
    # Onglet Version
    # ------------------------------------------------------------------

    def _build_version_tab(self) -> QWidget:
        tab = QWidget(self)
        layout = QVBoxLayout(tab)
        layout.setSpacing(10)

        header = QLabel(
            f"<h2 style='margin:4px 0'>{APP_NAME} <code>v{APP_VERSION}</code></h2>"
            "<p>Tableur de bureau autonome en Python 3 et PySide6 pour Linux Debian 13.</p>",
            tab,
        )
        layout.addWidget(header)

        table = QTableWidget(4, 2, tab)
        table.setHorizontalHeaderLabels(["Paramètre", "Valeur"])
        table.verticalHeader().setVisible(False)
        table.horizontalHeader().setStretchLastSection(True)
        table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        rows = [
            ("Version de l'application", APP_VERSION),
            ("Date de la version courante (installation)", self.store.build_date),
            ("Date de sortie officielle", f"{APP_RELEASE_DATE}  (v{APP_VERSION}, voir CHANGELOG)"),
            ("Date de la dernière vérification", self.store.last_check),
        ]
        for row, (label, value) in enumerate(rows):
            table.setItem(row, 0, QTableWidgetItem(label))
            value_item = QTableWidgetItem(value)
            value_item.setToolTip(value)
            table.setItem(row, 1, value_item)
        table.resizeColumnToContents(0)
        layout.addWidget(table)

        self.check_result_label = QLabel("", tab)
        self.check_result_label.setWordWrap(True)
        layout.addWidget(self.check_result_label)

        buttons_row = QHBoxLayout()
        check_btn = QPushButton("Vérifier maintenant", tab)
        check_btn.setToolTip(
            "Compare les versions installées aux minimums requis "
            "(requirements.txt) et met à jour la date de vérification."
        )
        check_btn.clicked.connect(self._run_check)
        buttons_row.addWidget(check_btn)
        buttons_row.addStretch(1)
        layout.addLayout(buttons_row)
        layout.addStretch(1)
        return tab

    # ------------------------------------------------------------------
    # Onglet Bibliothèques
    # ------------------------------------------------------------------

    def _build_libraries_tab(self) -> QWidget:
        tab = QWidget(self)
        layout = QVBoxLayout(tab)

        intro = QLabel(
            "<p>Bibliothèques open source utilisées par Mini-Excel. "
            "Les versions et licences sont lues dans les métadonnées du "
            "environnement Python installé.</p>",
            tab,
        )
        intro.setWordWrap(True)
        layout.addWidget(intro)

        deps_table = QTableWidget(len(DIRECT_DEPENDENCIES), 4, tab)
        deps_table.setHorizontalHeaderLabels(["Bibliothèque", "Version", "Licence", "Rôle"])
        deps_table.verticalHeader().setVisible(False)
        deps_table.horizontalHeader().setStretchLastSection(True)
        deps_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        for row, dep in enumerate(DIRECT_DEPENDENCIES):
            deps_table.setItem(row, 0, QTableWidgetItem(dep["name"]))
            deps_table.setItem(row, 1, QTableWidgetItem(dep["version"]))
            deps_table.setItem(row, 2, QTableWidgetItem(dep["license"]))
            deps_table.setItem(row, 3, QTableWidgetItem(dep["role"]))
        deps_table.resizeColumnsToContents()
        layout.addWidget(deps_table, stretch=3)

        libs_label = QLabel(
            "<b>Environnement Python complet (dépendances transitives incluses) :</b>", tab
        )
        layout.addWidget(libs_label)

        libs_view = QPlainTextEdit(tab)
        libs_view.setReadOnly(True)
        lines = [
            f"{name}  {version}  —  {license}"
            for name, version, license in list_installed_libraries()
        ]
        libs_view.setPlainText("\n".join(lines))
        layout.addWidget(libs_view, stretch=2)

        notice = QLabel(
            "<p style='color:#475569'>Les textes complets des licences sont fournis "
            "avec chaque bibliothèque (fichier LICENSE de sa distribution). "
            "PySide6/Qt sont utilisés sous LGPL-3.0, ce qui permet un usage "
            "dynamique dans une application propriétaire.</p>",
            tab,
        )
        notice.setWordWrap(True)
        layout.addWidget(notice)
        return tab

    # ------------------------------------------------------------------
    # Vérification des dépendances
    # ------------------------------------------------------------------

    def _run_check(self) -> None:
        problems: list[str] = []
        for dep in DIRECT_DEPENDENCIES:
            name = dep["name"]
            if dep["version"] == "non installée" and name != "Python":
                problems.append(f"{name} : absente")
                continue
            if name == "Python":
                continue
            required = _requirement_minimum(name)
            if required and not _version_at_least(dep["version"], required):
                problems.append(f"{name} {dep['version']} < {required} requis")

        if problems:
            summary = "Problèmes détectés : " + " ; ".join(problems)
            self.check_result_label.setStyleSheet("color: #dc2626;")
        else:
            summary = "Toutes les dépendances satisfont les versions requises."
            self.check_result_label.setStyleSheet("color: #16a34a;")
        self.store.mark_checked(summary)
        self.check_result_label.setText(summary)
        self.check_result_label.setToolTip(f"Dernière vérification : {self.store.last_check}")
        # Rafraîchit la ligne « dernière vérification » du tableau
        table = self.tabs.widget(0).findChild(QTableWidget)
        if table is not None:
            table.item(3, 1).setText(self.store.last_check)


def _requirement_minimum(package_name: str) -> str | None:
    """Extrait la version minimale de requirements.txt pour un paquet."""
    req_path = Path(__file__).resolve().parent.parent / "requirements.txt"
    aliases = {"pyside6": ["pyside6", "pyside6 "], "shiboken6": []}
    key = package_name.lower()
    if key == "shiboken6":
        return None  # installé comme dépendance de PySide6
    try:
        for line in req_path.read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            base = line.split(">=")[0].split("==")[0].strip().lower()
            if base == key and ">=" in line:
                return line.split(">=")[1].strip()
    except OSError:
        return None
    return None


def _version_at_least(installed: str, minimum: str) -> bool:
    def parts(version: str) -> tuple[int, ...]:
        digits: list[int] = []
        for chunk in version.split("."):
            num = ""
            for char in chunk:
                if char.isdigit():
                    num += char
                else:
                    break
            digits.append(int(num) if num else 0)
        return tuple(digits)

    a, b = parts(installed), parts(minimum)
    length = max(len(a), len(b))
    a += (0,) * (length - len(a))
    b += (0,) * (length - len(b))
    return a >= b
