"""Onboarding de première utilisation et installation de l'application.

Affiche, au premier lancement, un écran de bienvenue contenant les mentions
légales (l'utilisateur reste seul responsable des données qu'il saisit) et
un bouton « Installer l'application » qui ajoute Mini-Excel au menu des
applications et au bureau via le script d'installation Debian fourni.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from PySide6.QtCore import QProcess, Qt
from PySide6.QtGui import QFont, QIcon, QPainter, QPixmap
from PySide6.QtSvg import QSvgRenderer
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QDialog,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QVBoxLayout,
)

_PACKAGING_DIR = Path(__file__).resolve().parent.parent / "packaging"
_ICON_PATH = _PACKAGING_DIR / "mini-excel.svg"
_INSTALL_SCRIPT = _PACKAGING_DIR / "install_debian.sh"

_STORE_PATH = Path.home() / ".local" / "share" / "Mini-Excel" / "onboarding.json"

_LEGAL_TEXT = """MENTIONS LÉGALES ET CONDITIONS D'UTILISATION

1. Nature du logiciel
Mini-Excel est un tableur de bureau libre, fourni « en l'état », sans garantie
d'aucune sorte, expresse ou implicite (y compris, sans s'y limiter, les
garanties implicites de qualité marchande ou d'adéquation à un usage particulier).

2. Responsabilité des données
L'UTILISATEUR EST SEUL ET UNIQUE RESPONSABLE DES DONNÉES qu'il saisit,
importe, enregistre ou partage dans l'application. L'éditeur de Mini-Excel
n'exerce aucun contrôle sur ces données et NE PEUT ÊTRE TENU RESPONSABLE :
  • de la perte, de l'altération ou de la corruption de fichiers (y compris
    les classeurs .mxl, .xlsx ou .csv) ;
  • de la confidentialité, de l'exactitude ou de la légalité des contenus
    saisis par l'utilisateur ;
  • de tout dommage direct ou indirect résultant de leur utilisation.
Pensez à sauvegarder régulièrement vos classeurs : la sauvegarde automatique
est une aide à la récupération, pas une garantie.

3. Données personnelles
Mini-Excel fonctionne exclusivement en local. Aucune donnée du classeur
n'est transmise à un serveur. Les seuls fichiers écrits le sont dans votre
dossier personnel (~/.local/share/Mini-Excel).

4. Acceptation
En cochant la case « J'ai lu et j'accepte », vous reconnaissez avoir pris
connaissance des présentes mentions et les accepter sans réserve."""


class OnboardingStore:
    """Persistance de l'acceptation des mentions légales (JSON local)."""

    def __init__(self, path: Path = _STORE_PATH) -> None:
        self.path = path
        self._data: dict[str, Any] = {}
        try:
            self._data = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            self._data = {}

    @property
    def accepted(self) -> bool:
        return bool(self._data.get("legal_accepted"))

    def accept(self) -> None:
        from datetime import datetime

        self._data["legal_accepted"] = True
        self._data["accepted_at"] = datetime.now().strftime("%Y-%m-%d %H:%M")
        try:
            self.path.parent.mkdir(parents=True, exist_ok=True)
            self.path.write_text(
                json.dumps(self._data, indent=2, ensure_ascii=False), encoding="utf-8"
            )
        except OSError:
            pass


def app_logo_pixmap(size: int = 96) -> QPixmap:
    """Rend le logo SVG de l'application dans un QPixmap."""
    renderer = QSvgRenderer(str(_ICON_PATH))
    pixmap = QPixmap(size, size)
    pixmap.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pixmap)
    renderer.render(painter)
    painter.end()
    return pixmap


def install_desktop_application(parent: Any = None) -> None:
    """Lance le script d'installation Debian : lanceur bureau + menu applications.

    Sur mobile, le raccourci équivalent se crée depuis le navigateur
    (« Ajouter à l'écran d'accueil ») en ouvrant la version web.
    """
    if not _INSTALL_SCRIPT.exists():
        QMessageBox.warning(
            parent,
            "Installation impossible",
            f"Script introuvable :\n{_INSTALL_SCRIPT}",
        )
        return
    QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
    process = QProcess(parent)
    process.start("bash", [str(_INSTALL_SCRIPT)])
    process.waitForFinished(180_000)
    QApplication.restoreOverrideCursor()
    if process.exitStatus() == QProcess.ExitStatus.NormalExit and process.exitCode() == 0:
        QMessageBox.information(
            parent,
            "Application installée",
            "Mini-Excel a été ajouté à votre environnement :\n\n"
            "• Lanceur « mini-excel » installé dans ~/.local/bin\n"
            "• Raccourci ajouté au menu des applications (et au bureau selon\n"
            "  votre environnement) avec l'icône de l'application.\n\n"
            "Sur mobile, ouvrez la version web puis utilisez\n"
            "« Ajouter à l'écran d'accueil » de votre navigateur.",
        )
    else:
        QMessageBox.critical(
            parent,
            "Échec de l'installation",
            "Le script d'installation a échoué.\n\n"
            f"Sortie :\n{process.readAllStandardOutput().data().decode(errors='replace')}\n"
            f"{process.readAllStandardError().data().decode(errors='replace')}",
        )


class FirstLaunchDialog(QDialog):
    """Écran d'accueil de premier lancement : mentions légales + installation."""

    def __init__(self, store: OnboardingStore, parent: Any = None) -> None:
        super().__init__(parent)
        self.store = store
        self.setWindowTitle("Bienvenue dans Mini-Excel")
        self.setMinimumSize(640, 560)
        self.setModal(True)

        layout = QVBoxLayout(self)
        layout.setSpacing(12)

        header = QHBoxLayout()
        logo = QLabel(self)
        logo.setPixmap(app_logo_pixmap(72))
        header.addWidget(logo)
        title = QLabel(self)
        title.setText(
            f"<h1 style='margin:0'>Bienvenue dans Mini-Excel</h1>"
            f"<p style='margin:2px 0 0 0'>Votre tableur de bureau, simple et autonome.</p>"
        )
        header.addWidget(title, stretch=1)
        layout.addLayout(header)

        intro = QLabel(
            "Avant de commencer, prenez quelques secondes pour lire les mentions "
            "ci-dessous. Elles expliquent qui gère vos données (vous !) et comment "
            "installer l'application sur votre bureau.",
            self,
        )
        intro.setWordWrap(True)
        layout.addWidget(intro)

        legal_view = QPlainTextEdit(_LEGAL_TEXT, self)
        legal_view.setReadOnly(True)
        font = QFont()
        font.setPointSize(9)
        legal_view.setFont(font)
        layout.addWidget(legal_view, stretch=1)

        self.accept_checkbox = QCheckBox(
            "J'ai lu et j'accepte les mentions légales — je comprends que je suis "
            "responsable des données que je saisis dans l'application.",
            self,
        )
        self.accept_checkbox.toggled.connect(self._on_toggled)
        layout.addWidget(self.accept_checkbox)

        buttons = QHBoxLayout()
        install_btn = QPushButton("📲  Installer l'application...", self)
        install_btn.setToolTip(
            "Ajoute Mini-Excel au menu des applications et au bureau de cet "
            "ordinateur (Linux). Sur mobile, utilisez « Ajouter à l'écran "
            "d'accueil » du navigateur."
        )
        install_btn.clicked.connect(lambda: install_desktop_application(self))
        buttons.addWidget(install_btn)
        buttons.addStretch(1)

        self.start_button = QPushButton("Commencer à utiliser Mini-Excel", self)
        self.start_button.setEnabled(False)
        self.start_button.setDefault(True)
        self.start_button.clicked.connect(self.accept)
        buttons.addWidget(self.start_button)
        layout.addLayout(buttons)

        if _ICON_PATH.exists():
            self.setWindowIcon(QIcon(str(_ICON_PATH)))

    def _on_toggled(self, checked: bool) -> None:
        self.start_button.setEnabled(checked)

    def accept(self) -> None:  # noqa: N802
        self.store.accept()
        super().accept()
