// main.js — Processus principal Electron pour Pipeline CM
//
// Rôle de cette appli :
//   1. Démarrer en arrière-plan le serveur d'automatisation bonus (bonus_server.py,
//      compilé en binaire autonome par build-server.sh / PyInstaller) à la place du
//      script Lancer_Bonus_Server.command lancé à la main dans un Terminal.
//   2. Afficher l'interface web cameroon-app (déjà déployée sur Netlify) dans une
//      fenêtre dédiée, comme une vraie appli — SANS embarquer le code React : la
//      page chargée reste toujours la dernière version en ligne, donc aucune mise à
//      jour de cette appli n'est nécessaire quand seule l'interface React change.
//
// Ce que cette appli NE fait PAS :
//   - Elle ne remplace pas Netlify : l'interface continue de se mettre à jour toute
//     seule à chaque push GitHub, exactement comme avant.
//   - Elle n'est pas signée avec un certificat Apple Developer (payant, 99$/an) :
//     macOS affichera un avertissement "développeur non identifié" à la première
//     ouverture — clic droit sur l'appli → Ouvrir, une seule fois, suffit.

const { app, BrowserWindow } = require('electron');
const { spawn } = require('child_process');
const path = require('path');

// URL de l'interface web — à changer ici si le domaine Netlify change un jour.
const PIPELINE_URL = 'https://retentionssupergooal.netlify.app';

let serverProcess = null;
let mainWindow = null;

function serverBinaryPath() {
  if (app.isPackaged) {
    // Emplacement du binaire une fois l'appli empaquetée (voir "extraResources"
    // dans package.json).
    return path.join(process.resourcesPath, 'bonus_server', 'bonus_server');
  }
  // En développement (npm start), le binaire compilé par build-server.sh se trouve ici.
  return path.join(__dirname, 'server-dist', 'bonus_server');
}

function startServer() {
  const bin = serverBinaryPath();
  try {
    serverProcess = spawn(bin, [], { stdio: 'pipe' });
    serverProcess.stdout.on('data', (d) => console.log(`[bonus_server] ${d.toString().trim()}`));
    serverProcess.stderr.on('data', (d) => console.error(`[bonus_server] ${d.toString().trim()}`));
    serverProcess.on('error', (err) => {
      console.error('[bonus_server] impossible de démarrer :', err.message);
    });
    serverProcess.on('exit', (code) => {
      console.log(`[bonus_server] arrêté (code ${code})`);
    });
  } catch (err) {
    console.error('Erreur au démarrage du serveur bonus :', err);
  }
}

function stopServer() {
  if (serverProcess) {
    try { serverProcess.kill(); } catch (e) { /* déjà arrêté */ }
    serverProcess = null;
  }
}

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1440,
    height: 900,
    title: 'Pipeline CM',
    webPreferences: {
      contextIsolation: true,
      nodeIntegration: false,
    },
  });
  mainWindow.loadURL(PIPELINE_URL);
  mainWindow.on('closed', () => { mainWindow = null; });
}

app.whenReady().then(() => {
  startServer();
  createWindow();

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  app.quit();
});

app.on('before-quit', () => {
  stopServer();
});
