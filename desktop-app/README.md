# Pipeline CM — Appli Mac

Cette appli Mac remplace le lancement manuel de `bonus_server.py` via Terminal/`.command`.
Elle lance ce serveur automatiquement en arrière-plan puis ouvre l'interface web
**cameroon-app** (déjà déployée sur Netlify) dans une fenêtre dédiée, comme une
vraie application.

## Comment ça se met à jour

- **L'interface (cameroon-app)** : rien à faire. Cette appli affiche toujours la
  dernière version en ligne sur Netlify — exactement comme aujourd'hui dans un
  navigateur. Un `git push` normal suffit.
- **Le serveur (`bonus_server.py`)** : ses mises à jour doivent être recompilées
  dans l'appli. Relance simplement `BUILD_MAC_APP.command` après chaque
  modification de `bonus_server.py`, puis réinstalle le nouveau `.dmg` généré
  dans `dist/` (remplace l'ancienne appli dans Applications).

## Construire l'appli (première fois ou après une mise à jour du serveur)

1. Double-clique sur `BUILD_MAC_APP.command` (ou lance-le depuis un Terminal :
   `./BUILD_MAC_APP.command`).
2. Le script compile `bonus_server.py` en binaire autonome, installe les
   dépendances, puis construit le fichier `Pipeline CM.dmg` dans `dist/`.
3. Ouvre ce `.dmg` et glisse **Pipeline CM** dans le dossier Applications.

### Avertissement macOS à la première ouverture

Cette appli n'est pas signée par un certificat Apple Developer (99$/an,
volontairement pas mis en place). À la première ouverture, macOS affichera
« Pipeline CM ne peut pas être ouverte car elle provient d'un développeur non
identifié ». C'est normal et sans danger pour une appli que tu construis
toi-même : clic droit (ou Ctrl+clic) sur l'appli dans Applications → **Ouvrir**
→ confirmer. Une seule fois suffit, les lancements suivants se font normalement
par double-clic.

## Pourquoi Chrome continue de s'ouvrir à part

`bonus_server.py` pilote un vrai Chrome (profil dédié `~/ChromeCDP`) via le
protocole CDP — ce fonctionnement ne change pas. L'appli lance seulement le
serveur Python qui, lui, lance/relance cette fenêtre Chrome au besoin, comme
avant.

## Fichiers de ce dossier

- `main.js` — processus principal Electron (démarre le serveur, ouvre la fenêtre)
- `build-server.sh` — compile `bonus_server.py` en binaire via PyInstaller
- `BUILD_MAC_APP.command` — script tout-en-un (serveur + appli) à double-cliquer
- `package.json` — configuration Electron / electron-builder
