#!/usr/bin/env bash
# Construit le paquet Debian mini-excel_<version>_all.deb.
#
# Contenu du paquet :
#   - /opt/mini-excel/mini_excel/   : l'application Python (landing page embarquée)
#   - /usr/bin/mini-excel           : lanceur CLI/bureau
#   - /usr/share/applications/mini-excel.desktop
#   - /usr/share/icons/hicolor/scalable/apps/mini-excel.svg
#
# Le postinst crée l'environnement virtuel /opt/mini-excel/.venv et installe
# les dépendances (requirements.txt) à l'installation du paquet.
#
# Usage : bash mini_excel/packaging/build_deb.sh [version]
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
APP_DIR="$(cd "${SCRIPT_DIR}/.." && pwd)"
PROJECT_ROOT="$(cd "${APP_DIR}/.." && pwd)"

VERSION="${1:-1.1.0}"
PACKAGE="mini-excel"
OUTPUT="${PROJECT_ROOT}/${PACKAGE}_${VERSION}_all.deb"

STAGE="$(mktemp -d)"
trap 'rm -rf "${STAGE}"' EXIT

echo "[1/5] Assemblage de l'arborescence (${STAGE})..."
install -d "${STAGE}/DEBIAN"
install -d "${STAGE}/opt/${PACKAGE}"
install -d "${STAGE}/usr/bin"
install -d "${STAGE}/usr/share/applications"
install -d "${STAGE}/usr/share/icons/hicolor/scalable/apps"

# Application Python (sans .venv, __pycache__ ni caches de tests)
# APP_DIR EST le paquet Python mini_excel : il est installé sous /opt/mini-excel/
cp -r "${APP_DIR}" "${STAGE}/opt/${PACKAGE}/mini_excel"
find "${STAGE}/opt/${PACKAGE}" -type d -name "__pycache__" -prune -exec rm -rf {} +
find "${STAGE}/opt/${PACKAGE}" -type d -name ".pytest_cache" -prune -exec rm -rf {} +
rm -rf "${STAGE}/opt/${PACKAGE}/mini_excel/.venv"
# Normalise les permissions : certains fichiers sources peuvent avoir un mode
# restrictif (600) qui les rendrait illisibles pour les utilisateurs après
# installation (plantage à l'import, « il ne se passe rien » au lancement).
chmod -R u=rwX,go=rX "${STAGE}/opt/${PACKAGE}"

echo "[2/5] Écriture du lanceur, du fichier .desktop et de l'icône..."
cat > "${STAGE}/usr/bin/${PACKAGE}" <<EOF
#!/usr/bin/env bash
export PYTHONPATH="/opt/${PACKAGE}\${PYTHONPATH:+:\$PYTHONPATH}"
exec "/opt/${PACKAGE}/.venv/bin/python3" -m mini_excel.main "\$@"
EOF
chmod 0755 "${STAGE}/usr/bin/${PACKAGE}"

cat > "${STAGE}/usr/share/applications/${PACKAGE}.desktop" <<EOF
[Desktop Entry]
Version=${VERSION}
Type=Application
Name=Mini-Excel
GenericName=Tableur
Comment=Tableur de bureau autonome léger pour Linux Debian
Exec=/usr/bin/${PACKAGE} %F
Icon=${PACKAGE}
Terminal=false
Categories=Office;Spreadsheet;
MimeType=application/x-mini-excel;application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;text/csv;
StartupNotify=true
Keywords=tableur;excel;feuille;calcul;csv;xlsx;
EOF

cp "${SCRIPT_DIR}/mini-excel.svg" \
   "${STAGE}/usr/share/icons/hicolor/scalable/apps/${PACKAGE}.svg"

echo "[3/5] Écriture des scripts de maintenance (postinst/prerm/postrm)..."
cat > "${STAGE}/DEBIAN/postinst" <<EOF
#!/bin/bash
set -e
VENV="/opt/${PACKAGE}/.venv"
if [ ! -x "\${VENV}/bin/python3" ]; then
    echo "Mini-Excel : création de l'environnement Python..."
    python3 -m venv "\${VENV}"
fi
echo "Mini-Excel : installation des dépendances Python (PySide6, OpenPyXL, Matplotlib)..."
"/opt/${PACKAGE}/.venv/bin/pip" install --upgrade pip >/dev/null
"/opt/${PACKAGE}/.venv/bin/pip" install -r "/opt/${PACKAGE}/mini_excel/requirements.txt" >/dev/null
echo "Mini-Excel : installation terminée. Lancez « mini-excel » ou utilisez le menu des applications."
EOF
chmod 0755 "${STAGE}/DEBIAN/postinst"

cat > "${STAGE}/DEBIAN/prerm" <<EOF
#!/bin/bash
set -e
# Rien à faire : l'environnement virtuel est retiré dans postrm.
EOF
chmod 0755 "${STAGE}/DEBIAN/prerm"

cat > "${STAGE}/DEBIAN/postrm" <<EOF
#!/bin/bash
set -e
if [ "\$1" = "purge" ] && [ -d "/opt/${PACKAGE}/.venv" ]; then
    rm -rf "/opt/${PACKAGE}/.venv"
fi
EOF
chmod 0755 "${STAGE}/DEBIAN/postrm"

echo "[4/5] Écriture du fichier control..."
cat > "${STAGE}/DEBIAN/control" <<EOF
Package: ${PACKAGE}
Version: ${VERSION}
Section: office
Priority: optional
Architecture: all
Depends: python3 (>= 3.11), python3-venv, python3-pip, libegl1, libxkbcommon-x11-0, libxcb-cursor0
Recommends: libqt6gui6
Installed-Size: $(du -sk "${STAGE}/opt" | cut -f1)
Maintainer: Mini-Excel <${PACKAGE}@users.noreply.github.com>
Homepage: https://github.com/682bmhbzsf-sudo/Excelor
Description: Tableur de bureau autonome pour Linux Debian
 Mini-Excel est un tableur de bureau léger écrit en Python 3 et PySide6.
 Il propose un moteur de formules sûr (sans eval), la mise en forme
 conditionnelle, les graphiques Matplotlib, l'import/export .xlsx/.csv,
 l'export PDF, les macros, la sauvegarde automatique et une documentation
 intégrée. La page de présentation (landing page) est embarquée et servie
 localement, sans connexion Internet.
EOF

echo "[5/5] Construction du paquet..."
dpkg-deb --build --root-owner-group "${STAGE}" "${OUTPUT}"

echo
echo "Paquet généré : ${OUTPUT}"
dpkg-deb --info "${OUTPUT}" | head -12
