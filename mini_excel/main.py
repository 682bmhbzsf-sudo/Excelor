"""Point d'entrée principal de Mini-Excel."""

from __future__ import annotations

from pathlib import Path
import sys

from PySide6.QtGui import QIcon
from PySide6.QtWidgets import QApplication

from mini_excel.ui.main_window import MainWindow
from mini_excel.ui.onboarding import FirstLaunchDialog, OnboardingStore


def main(argv: list[str] | None = None) -> int:
    """Lance l'interface graphique Mini-Excel."""
    args = argv if argv is not None else sys.argv[1:]
    app = QApplication([sys.argv[0], *args])
    app.setApplicationName("Mini-Excel")
    app.setOrganizationName("Mini-Excel")
    app.setDesktopFileName("mini-excel")
    app.setStyle("Fusion")

    icon_path = Path(__file__).resolve().parent / "packaging" / "mini-excel.svg"
    if icon_path.exists():
        app.setWindowIcon(QIcon(str(icon_path)))

    # Onboarding de premier lancement : mentions légales (l'utilisateur est
    # responsable de ses données) + installation de l'application.
    onboarding_store = OnboardingStore()
    if not onboarding_store.accepted:
        onboarding = FirstLaunchDialog(onboarding_store)
        if onboarding.exec() != FirstLaunchDialog.DialogCode.Accepted:
            return 0

    initial_file = Path(args[0]) if args else None
    window = MainWindow(initial_file=initial_file)
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
