"""Serveur local intégré pour la landing page de Mini-Excel.

Sert la page de présentation embarquée (mini_excel/landing/) depuis
127.0.0.1 sur un port éphémère, sans connexion Internet, et fournit
l'URL à ouvrir dans le navigateur de l'utilisateur.
"""

from __future__ import annotations

import threading
from functools import partial
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

LANDING_DIRECTORY = Path(__file__).resolve().parent / "landing"


class LandingServer:
    """Serveur HTTP statique minimal, réutilisable et arrêtable."""

    def __init__(self, directory: Path = LANDING_DIRECTORY) -> None:
        self.directory = directory
        self._server: ThreadingHTTPServer | None = None
        self._thread: threading.Thread | None = None

    @property
    def is_running(self) -> bool:
        return self._server is not None

    @property
    def url(self) -> str:
        if self._server is None:
            raise RuntimeError("Le serveur de la landing page n'est pas démarré.")
        host, port = self._server.server_address[:2]
        return f"http://{host}:{port}/"

    def start(self) -> str:
        """Démarre le serveur sur un port libre et retourne son URL."""
        if self._server is not None:
            return self.url
        if not self.directory.is_dir():
            raise FileNotFoundError(
                f"Landing page embarquée introuvable : {self.directory}"
            )
        handler = partial(
            SimpleHTTPRequestHandler,
            directory=str(self.directory),
        )
        # Port 0 = attribution automatique d'un port libre (127.0.0.1 uniquement).
        self._server = ThreadingHTTPServer(("127.0.0.1", 0), handler)
        self._thread = threading.Thread(
            target=self._server.serve_forever,
            name="mini-excel-landing",
            daemon=True,
        )
        self._thread.start()
        return self.url

    def stop(self) -> None:
        if self._server is None:
            return
        self._server.shutdown()
        self._server.server_close()
        self._server = None
        self._thread = None


def open_landing_page() -> str:
    """Démarre le serveur si nécessaire et retourne l'URL de la landing page.

    Lève FileNotFoundError si la page embarquée est absente (installation
    incomplète) — l'appelant peut alors utiliser une URL de secours.
    """
    server = LandingServer()
    return server.start()
