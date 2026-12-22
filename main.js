'use strict';
// Processus principal d'Ednid Sheets. Même structure pour les 4 logiciels :
// fenêtre, boîtes de dialogue (ouvrir / enregistrer), export PDF, petit stockage,
// lien avec le launcher Ednid Factory (compte, thème, Reprendre, succès).
const { app, BrowserWindow, ipcMain, dialog, nativeImage, shell, clipboard, Menu } = require('electron');
require('./src/ednid-crash').install({ app: 'ednid-sheets', electron: require('electron') }); // rapports de plantage anonymes (launcher Ednid Factory)
const fs = require('fs');
const path = require('path');
const ednidLink = require('./src/ednid-link');
const xlsx = require('./xlsx');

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

// Classeurs : ouverture (.esheet / .csv en texte, .xlsx converti par ExcelJS)
const SHEET_EXT = /\.(esheet|xlsx|xlsm|csv|txt)$/i;
ipcMain.handle('sheet:open', async (_e, file) => {
  if (!file) {
    const r = await dialog.showOpenDialog(win, {
      title: 'Ouvrir un classeur',
      properties: ['openFile'],
      filters: [
        { name: 'Classeurs (Ednid Sheets, Excel, CSV)', extensions: ['esheet', 'xlsx', 'xlsm', 'csv', 'txt'] },
        { name: 'Classeurs Ednid Sheets', extensions: ['esheet'] },
        { name: 'Excel', extensions: ['xlsx', 'xlsm'] },
        { name: 'CSV', extensions: ['csv', 'txt'] },
      ],
    });
    if (r.canceled || !r.filePaths[0]) return null;
    file = r.filePaths[0];
  } else if (typeof file !== 'string' || !SHEET_EXT.test(file) || !path.isAbsolute(file) || !fs.existsSync(file)) return null;
  const name = path.basename(file);
  if (/\.xls[xm]$/i.test(file)) return { path: file, name, workbook: await xlsx.importWorkbook(file) };
  return { path: file, name, text: fs.readFileSync(file, 'utf8') };
});

// Enregistrer : .esheet (format complet) ou .xlsx (Excel), selon l'extension choisie
//   opts : { path, saveAs, format: 'esheet'|'xlsx', defaultName, esheet: texte JSON, model: classeur pour Excel }
ipcMain.handle('sheet:save', async (_e, opts = {}) => {
  let file = typeof opts.path === 'string' && /\.(esheet|xlsx)$/i.test(opts.path) && path.isAbsolute(opts.path) ? opts.path : null;
  if (!file || opts.saveAs) {
    const esheet = { name: 'Classeur Ednid Sheets', extensions: ['esheet'] };
    const excel = { name: 'Classeur Excel', extensions: ['xlsx'] };
    const xlsxFirst = opts.format === 'xlsx';
    const r = await dialog.showSaveDialog(win, {
      title: xlsxFirst ? 'Exporter en Excel' : 'Enregistrer le classeur',
      defaultPath: (opts.defaultName || 'Sans titre') + (xlsxFirst ? '.xlsx' : '.esheet'),
      filters: xlsxFirst ? [excel, esheet] : [esheet, excel],
    });
    if (r.canceled || !r.filePath) return null;
    file = r.filePath;
    if (!/\.(esheet|xlsx)$/i.test(file)) file += xlsxFirst ? '.xlsx' : '.esheet';
  }
  if (/\.xlsx$/i.test(file)) {
    const tmp = file + '.tmp.xlsx';
    await xlsx.exportWorkbook(opts.model || { sheets: [] }, tmp);
    fs.renameSync(tmp, file);
  } else {
    const tmp = file + '.tmp';
    fs.writeFileSync(tmp, String(opts.esheet ?? ''), 'utf8');
    fs.renameSync(tmp, file); // écriture atomique
  }
  return file;
});

// Presse-papiers (copier-coller entre cellules, avec Excel ou un autre logiciel)
ipcMain.handle('clipboard:read', () => clipboard.readText());
ipcMain.handle('clipboard:write', (_e, text) => { clipboard.writeText(String(text ?? '')); return true; });

ipcMain.handle('shell:reveal', (_e, file) => {
  if (typeof file === 'string' && fs.existsSync(file)) shell.showItemInFolder(file);
  return true;
});
ipcMain.handle('app:info', () => ({ name: APP_NAME, version: app.getVersion() }));

app.whenReady().then(() => {
  // Menu minimal : les raccourcis du tableur (Ctrl+Z, Ctrl++, Ctrl+-…) sont gérés par la page
  Menu.setApplicationMenu(Menu.buildFromTemplate([
    ...(process.platform === 'darwin' ? [
      { label: app.name, submenu: [{ role: 'hide', label: 'Masquer' }, { role: 'hideOthers', label: 'Masquer les autres' }, { role: 'unhide', label: 'Tout afficher' }, { type: 'separator' }, { role: 'quit', label: 'Quitter' }] },
      { label: 'Édition', submenu: [{ role: 'cut', label: 'Couper' }, { role: 'copy', label: 'Copier' }, { role: 'paste', label: 'Coller' }, { role: 'selectAll', label: 'Tout sélectionner' }] },
    ] : []),
    { label: 'Affichage', submenu: [{ role: 'toggleDevTools', label: 'Outils de développement' }, { role: 'togglefullscreen', label: 'Plein écran' }] },
  ]));
  createWindow();
  // Lancé depuis le launcher avec « Reprendre » : on envoie la demande une fois la page chargée
  win.webContents.once('did-finish-load', () => ednid.handleArgv(process.argv));
});

app.on('window-all-closed', () => app.quit()); // une seule fenêtre : on quitte aussi sur Mac
