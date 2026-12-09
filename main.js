'use strict';
// Processus principal d'Ednid Writer. Même structure pour les 4 logiciels :
// fenêtre, boîtes de dialogue (ouvrir / enregistrer), export PDF, petit stockage,
// lien avec le launcher Ednid Factory (compte, thème, Reprendre, succès).
const { app, BrowserWindow, ipcMain, dialog, nativeImage, shell } = require('electron');
const fs = require('fs');
const path = require('path');
const ednidLink = require('./src/ednid-link');

const APP_NAME = require('./package.json').productName;
app.setName(APP_NAME);

let win = null;
const getWindow = () => win;

// Une seule fenêtre : un second lancement (ex. « Reprendre » du launcher) ramène celle-ci
if (!app.requestSingleInstanceLock()) {
  app.quit();
} else {
  app.on('second-instance', (_e, argv) => {
    if (win) {
      if (win.isMinimized()) win.restore();
      win.focus();
    }
    ednid.handleArgv(argv);
  });
}

function createWindow() {
  win = new BrowserWindow({
    width: 1200,
    height: 800,
    minWidth: 760,
    minHeight: 480,
    title: APP_NAME,
    backgroundColor: '#1b1c22',
    autoHideMenuBar: true,
    icon: path.join(__dirname, 'build', 'icon.png'),
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  });
  win.loadFile(path.join(__dirname, 'renderer', 'index.html'));
  // La fermeture passe par la page, qui vérifie les modifications non enregistrées
  win.on('close', (e) => {
    if (allowClose || !win) return;
    e.preventDefault();
    win.webContents.send('app:close-request');
  });
  win.on('closed', () => { win = null; });
}

let allowClose = false;
ipcMain.handle('app:close-now', () => {
  allowClose = true;
  if (win) win.close();
  return true;
});

const ednid = ednidLink.bindElectron({ ipcMain, getWindow, nativeImage });

// Dossier des données du logiciel (notes, brouillons, réglages) : noms de fichiers contrôlés
const storeFile = (name) => {
  if (!/^[a-z0-9-]{1,40}\.json$/.test(String(name || ''))) throw new Error('nom de fichier refusé');
  return path.join(app.getPath('userData'), name);
};

ipcMain.handle('store:read', (_e, name) => {
  try { return fs.readFileSync(storeFile(name), 'utf8'); } catch { return null; }
});
ipcMain.handle('store:write', (_e, name, text) => {
  const file = storeFile(name);
  const tmp = file + '.tmp';
  fs.writeFileSync(tmp, String(text), 'utf8');
  fs.renameSync(tmp, file); // écriture atomique : pas de fichier à moitié écrit
  return true;
});

// Ouvrir un fichier texte : renvoie { path, name, text } ou null
ipcMain.handle('dialog:open', async (_e, opts = {}) => {
  const r = await dialog.showOpenDialog(win, {
    title: opts.title || 'Ouvrir',
    properties: ['openFile'],
    filters: opts.filters || [{ name: 'Tous les fichiers', extensions: ['*'] }],
  });
  if (r.canceled || !r.filePaths[0]) return null;
  const file = r.filePaths[0];
  return { path: file, name: path.basename(file), text: fs.readFileSync(file, 'utf8') };
});

// Enregistrer un texte : renvoie le chemin choisi, ou null si annulé
ipcMain.handle('dialog:save', async (_e, opts = {}) => {
  const r = await dialog.showSaveDialog(win, {
    title: opts.title || 'Enregistrer',
    defaultPath: opts.defaultPath || opts.defaultName || 'Sans titre',
    filters: opts.filters || [{ name: 'Tous les fichiers', extensions: ['*'] }],
  });
  if (r.canceled || !r.filePath) return null;
  fs.writeFileSync(r.filePath, opts.content ?? '', 'utf8');
  return r.filePath;
});

// Enregistrer un fichier déjà en mémoire (base64), ex. un export PNG ou CSV
ipcMain.handle('dialog:save-base64', async (_e, opts = {}) => {
  const r = await dialog.showSaveDialog(win, {
    title: opts.title || 'Enregistrer',
    defaultPath: opts.defaultName || 'Sans titre',
    filters: opts.filters || [{ name: 'Tous les fichiers', extensions: ['*'] }],
  });
  if (r.canceled || !r.filePath) return null;
  fs.writeFileSync(r.filePath, Buffer.from(opts.base64 || '', 'base64'));
  return r.filePath;
});

// Export PDF : la page est rendue dans une fenêtre cachée puis imprimée en PDF
ipcMain.handle('export:pdf', async (_e, opts = {}) => {
  const hidden = new BrowserWindow({ show: false, webPreferences: { sandbox: true } });
  try {
    await hidden.loadURL('data:text/html;charset=utf-8,' + encodeURIComponent(opts.html || ''));
    const pdf = await hidden.webContents.printToPDF({
      printBackground: true,
      pageSize: 'A4',
      margins: { marginType: 'default' },
    });
    const r = await dialog.showSaveDialog(win, {
      title: 'Exporter en PDF',
      defaultPath: (opts.defaultName || 'Sans titre') + '.pdf',
      filters: [{ name: 'PDF', extensions: ['pdf'] }],
    });
    if (r.canceled || !r.filePath) return null;
    fs.writeFileSync(r.filePath, pdf);
    return r.filePath;
  } finally {
    hidden.destroy();
  }
});

ipcMain.handle('shell:reveal', (_e, file) => {
  if (typeof file === 'string' && fs.existsSync(file)) shell.showItemInFolder(file);
  return true;
});
ipcMain.handle('app:info', () => ({ name: APP_NAME, version: app.getVersion() }));

app.whenReady().then(() => {
  createWindow();
  // Lancé depuis le launcher avec « Reprendre » : on envoie la demande une fois la page chargée
  win.webContents.once('did-finish-load', () => ednid.handleArgv(process.argv));
  app.on('activate', () => { if (!win) createWindow(); });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});
