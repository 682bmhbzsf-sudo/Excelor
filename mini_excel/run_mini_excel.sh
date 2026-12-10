#!/usr/bin/env bash
set -euo pipefail

APP_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_ROOT="$(cd "${APP_DIR}/.." && pwd)"

export PYTHONPATH="${PROJECT_ROOT}${PYTHONPATH:+:${PYTHONPATH}}"
if [[ -x "${APP_DIR}/.venv/bin/python3" ]]; then
  exec "${APP_DIR}/.venv/bin/python3" -m mini_excel.main "$@"
fi
exec python3 -m mini_excel.main "$@"
