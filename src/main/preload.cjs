const { contextBridge, ipcRenderer } = require('electron');

const on = (channel) => (callback) => ipcRenderer.on(channel, (_event, value) => callback(value));

contextBridge.exposeInMainWorld('native', {
  platform: process.platform,
  openDialog: (kind) => ipcRenderer.invoke('open-dialog', kind),
  saveFile: (request) => ipcRenderer.invoke('save-file', request),
  readLinked: (file) => ipcRenderer.invoke('read-linked', file),
  watchFiles: (files) => ipcRenderer.invoke('watch-files', files),
  exportPdf: (svgs) => ipcRenderer.invoke('export-pdf', svgs),
  copyImage: (bytes) => ipcRenderer.invoke('copy-image', bytes),
  reveal: (file) => ipcRenderer.invoke('reveal', file),
  setState: (state) => ipcRenderer.send('state', state),
  ready: () => ipcRenderer.send('ready'),
  setupAddin: () => ipcRenderer.invoke('setup-addin'),
  onNotice: on('notice'),
  libraryOpen: (choose) => ipcRenderer.invoke('library-open', choose),
  libraryRead: (file) => ipcRenderer.invoke('library-read', file),
  libraryLaunch: (file) => ipcRenderer.invoke('library-launch', file),
  onMenu: on('menu'),
  onOpenFile: on('open-file'),
  onLinkedChanged: on('linked-changed'),
});
