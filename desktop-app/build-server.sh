#!/usr/bin/env bash
# build-server.sh — Compile bonus_server.py en binaire Mac autonome (PyInstaller),
# pour qu'il n'y ait plus besoin de Python installé pour le faire tourner.
#
# Playwright se connecte ici à un VRAI Chrome déjà installé via connect_over_cdp
# (jamais via .launch()), donc aucun navigateur Chromium n'est téléchargé ou
# embarqué par ce build — seul le pilote interne du paquet playwright doit être
# inclus (--collect-all playwright).
set -e
cd "$(dirname "$0")"

echo "== Installation des dépendances Python =="
pip3 install --user --quiet pyinstaller flask flask-cors playwright

echo "== Compilation de bonus_server.py en binaire autonome =="
rm -rf build server-dist bonus_server.spec
python3 -m PyInstaller --onefile --name bonus_server \
  --distpath server-dist \
  --workpath build \
  --specpath . \
  --collect-all playwright \
  --hidden-import flask_cors \
  ../bonus_server.py

echo "✅ Binaire créé : server-dist/bonus_server"
