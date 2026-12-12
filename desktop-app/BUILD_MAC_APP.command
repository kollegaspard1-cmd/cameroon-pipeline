#!/usr/bin/env bash
# BUILD_MAC_APP.command — à double-cliquer dans le Finder (ou lancer depuis un
# Terminal) pour construire l'appli Mac "Pipeline CM" à partir de ce dossier.
#
# Ce script :
#   1. Compile bonus_server.py en binaire autonome (build-server.sh / PyInstaller)
#   2. Installe les dépendances Node (electron, electron-builder)
#   3. Construit le fichier .dmg final dans dist/
#
# À relancer uniquement quand le serveur bonus_server.py change — l'interface
# web (cameroon-app) se met à jour toute seule via Netlify, aucune recompilation
# n'est nécessaire pour elle.
set -e
cd "$(dirname "$0")"

echo "========================================"
echo " Pipeline CM — Construction de l'appli Mac"
echo "========================================"
echo ""

bash build-server.sh

echo ""
echo "== Installation des dépendances Node =="
npm install

echo ""
echo "== Construction de l'appli .dmg =="
npm run dist

echo ""
echo "✅ Terminé ! Le fichier Pipeline CM.dmg se trouve dans le dossier dist/"
echo "⚠️  Première ouverture : l'appli n'est pas signée par un certificat Apple"
echo "   (99\$/an, pas mis en place). macOS va dire 'développeur non identifié'."
echo "   → Clic droit sur l'appli → Ouvrir → confirmer. Une seule fois suffit."
echo ""
open dist 2>/dev/null || true
