#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
APP_DIR="$(cd "${SCRIPT_DIR}/.." && pwd)"
PROJECT_ROOT="$(cd "${APP_DIR}/.." && pwd)"

VENV_DIR="${APP_DIR}/.venv"
BIN_DIR="${HOME}/.local/bin"
APPS_DIR="${HOME}/.local/share/applications"
ICONS_DIR="${HOME}/.local/share/icons/hicolor/scalable/apps"

echo "[1/4] Création de l'environnement virtuel Python..."
python3 -m venv "${VENV_DIR}"
"${VENV_DIR}/bin/pip" install --upgrade pip
"${VENV_DIR}/bin/pip" install -r "${APP_DIR}/requirements.txt"

echo "[2/4] Installation du lanceur CLI dans ${BIN_DIR}..."
mkdir -p "${BIN_DIR}"
cat > "${BIN_DIR}/mini-excel" <<EOF
#!/usr/bin/env bash
export PYTHONPATH="${PROJECT_ROOT}\${PYTHONPATH:+:\$PYTHONPATH}"
exec "${VENV_DIR}/bin/python3" -m mini_excel.main "\$@"
EOF
chmod +x "${BIN_DIR}/mini-excel"

echo "[3/4] Installation de l'icône et du raccourci bureau..."
mkdir -p "${ICONS_DIR}" "${APPS_DIR}"
cp "${SCRIPT_DIR}/mini-excel.svg" "${ICONS_DIR}/mini-excel.svg"
sed "s|^Exec=.*|Exec=${BIN_DIR}/mini-excel %F|" "${SCRIPT_DIR}/mini-excel.desktop" > "${APPS_DIR}/mini-excel.desktop"
chmod +x "${APPS_DIR}/mini-excel.desktop"

echo "[4/4] Mise à jour du cache bureau..."
if command -v update-desktop-database >/dev/null 2>&1; then
  update-desktop-database "${APPS_DIR}" || true
fi

echo "Installation terminée. Lancez Mini-Excel depuis le menu Applications ou via : ${BIN_DIR}/mini-excel"
