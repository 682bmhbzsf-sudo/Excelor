#!/usr/bin/env bash
# Installation de Mini-Excel en une seule commande (Debian 13) :
#
#   curl -fsSL https://raw.githubusercontent.com/682bmhbzsf-sudo/Excelor/main/install.sh | bash
#
# Le script télécharge le paquet .deb de la dernière release, l'installe avec
# apt (l'environnement Python et les dépendances sont créés automatiquement
# à l'installation), puis nettoie le fichier temporaire.
#
# Pour choisir une version précise :
#   curl -fsSL <url du script> | MINI_EXCEL_VERSION=1.1.0 bash
set -euo pipefail

MINI_EXCEL_VERSION="${MINI_EXCEL_VERSION:-1.1.0}"
DEB_URL="https://github.com/682bmhbzsf-sudo/Excelor/releases/download/v${MINI_EXCEL_VERSION}/mini-excel_${MINI_EXCEL_VERSION}_all.deb"

echo "==> Installation de Mini-Excel ${MINI_EXCEL_VERSION}"

if [ "$(id -u)" -eq 0 ]; then
    SUDO=""
elif command -v sudo >/dev/null 2>&1; then
    SUDO="sudo"
else
    echo "Erreur : ce script a besoin des droits administrateur (sudo introuvable)." >&2
    exit 1
fi

# Téléchargement : curl ou wget, selon ce qui est disponible.
download() {
    if command -v curl >/dev/null 2>&1; then
        curl -fsSL "$1" -o "$2"
    elif command -v wget >/dev/null 2>&1; then
        wget -qO "$2" "$1"
    else
        echo "Erreur : installez curl ou wget pour utiliser ce script." >&2
        exit 1
    fi
}

TMP_DEB="$(mktemp /tmp/mini-excel_XXXXXX.deb)"
trap 'rm -f "${TMP_DEB}"' EXIT

echo "==> Téléchargement du paquet..."
download "${DEB_URL}" "${TMP_DEB}"

echo "==> Installation (votre mot de passe peut être demandé)..."
${SUDO} apt-get install -y "${TMP_DEB}"

echo
echo "✅ Mini-Excel ${MINI_EXCEL_VERSION} est installé !"
echo "   • Lancez « mini-excel » dans un terminal,"
echo "   • ou ouvrez-le depuis le menu des applications (catégorie Bureau)."
