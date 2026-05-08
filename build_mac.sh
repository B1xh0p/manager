#!/usr/bin/env bash
set -euo pipefail

ROOT="$(cd "$(dirname "$0")" && pwd)"
cd "$ROOT"

python3 -m pip install --upgrade pip
python3 -m pip install -r requirements.txt pyinstaller

pyinstaller \
  --noconfirm \
  --clean \
  --windowed \
  --name CanvasTaskCenter \
  --add-data "dashboard.py:." \
  --add-data "sync_canvas.py:." \
  --add-data "requirements.txt:." \
  --add-data "accounts_template.xlsx:." \
  --collect-all streamlit \
  --collect-all altair \
  --collect-data pandas \
  --collect-data openpyxl \
  app_launcher.py

echo
echo "Build finished. Check dist/CanvasTaskCenter.app"
