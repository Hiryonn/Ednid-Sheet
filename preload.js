'use strict';
// Pont sécurisé entre la page et le processus principal (pas d'accès direct à Node dans la page).
const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('ednid', {
  // Launcher Ednid Factory : thème, compte, Reprendre, succès (voir README du launcher)
  prefs: () => ipcRenderer.invoke('ednid:prefs'),
  account: () => ipcRenderer.invoke('ednid:account'),
  presence: (a) => ipcRenderer.invoke('ednid:presence', a || null),
  resume: (r) => ipcRenderer.invoke('ednid:resume', r || null),
  stat: (key, n, item) => ipcRenderer.invoke('ednid:stat', key, n, item || null),
  takeResume: () => ipcRenderer.invoke('ednid:take-resume'),
  on: (ch, cb) => ['prefs', 'account', 'resume-open'].includes(ch) && ipcRenderer.on('ednid:' + ch, (_e, d) => cb(d)),
});

// Fichiers et stockage du logiciel
contextBridge.exposeInMainWorld('app', {
  info: () => ipcRenderer.invoke('app:info'),
  open: (opts) => ipcRenderer.invoke('dialog:open', opts),
  save: (opts) => ipcRenderer.invoke('dialog:save', opts),
  saveBase64: (opts) => ipcRenderer.invoke('dialog:save-base64', opts),
  exportPdf: (opts) => ipcRenderer.invoke('export:pdf', opts),
  reveal: (file) => ipcRenderer.invoke('shell:reveal', file),
  openSheet: (file) => ipcRenderer.invoke('sheet:open', file || null),
  saveSheet: (opts) => ipcRenderer.invoke('sheet:save', opts),
  readClipboard: () => ipcRenderer.invoke('clipboard:read'),
  writeClipboard: (text) => ipcRenderer.invoke('clipboard:write', text),
  readStore: (name) => ipcRenderer.invoke('store:read', name),
  writeStore: (name, text) => ipcRenderer.invoke('store:write', name, text),
  // Fermeture : le processus principal demande à la page si des modifications sont à traiter
  onCloseRequest: (cb) => ipcRenderer.on('app:close-request', () => cb()),
  closeNow: () => ipcRenderer.invoke('app:close-now'),
});
