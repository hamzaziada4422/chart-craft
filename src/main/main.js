// Electron main process: window, menus, native dialogs and exports.
import { app, BrowserWindow, Menu, Tray, dialog, ipcMain, protocol, clipboard, nativeImage, shell, session, net } from 'electron';
import { spawn } from 'node:child_process';
import { readFile, writeFile, mkdtemp, rm, stat, readdir, realpath } from 'node:fs/promises';
import { watch } from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { renderFile } from './headless.js';
import { createAddin, startServer, shouldOfferSetup } from './powerpoint.js';
import { createExcelBridge } from './excel.js';
import { createUpdater } from './updater.js';

let updater = null;
const checkForUpdates = () => updater?.check({ quiet: false }).catch((error) => dialog.showErrorBox('Could not check for updates', error.message));

const HERE = path.dirname(fileURLToPath(import.meta.url));
const SRC = path.resolve(HERE, '..');
const DATA_EXT = /\.(xlsx|csv|tsv|txt)$/i;
const OPEN_EXT = /\.(chartcraft|json|pptx)$/i;
const MAX_FILE = 80 * 1024 * 1024;

protocol.registerSchemesAsPrivileged([{ scheme: 'app', privileges: { standard: true, secure: true } }]);

const flagIndex = (name) => process.argv.indexOf(name);
const renderAt = flagIndex('--render');
const smokeAt = flagIndex('--smoke');

let win = null;
let dirty = false;
let pendingOpen = null;
const approved = new Set(); // files the user picked this session
const watchers = new Map();

// ---- the PowerPoint add-in ------------------------------------------------

let addinServer = null;
let tray = null;
const addin = () => createAddin({ dir: path.join(app.getPath('userData'), 'powerpoint') });

let serving = null;
function serveAddin() {
  // one start at a time: a second call waits for the first instead of binding the port twice
  serving = serving || serveAddinNow().finally(() => { serving = null; });
  return serving;
}

async function serveAddinNow() {
  if (addinServer) return true;
  const credentials = await addin().credentials();
  if (!credentials) return false;
  if (await addin().refresh().catch(() => false)) win?.webContents.send('notice', 'The PowerPoint ribbon was updated. Quit and reopen PowerPoint.');
  addinServer = await startServer(SRC, credentials, undefined, {
    excel: createExcelBridge({ dir: path.join(app.getPath('userData'), 'excel'), open: (file) => shell.openPath(file) }),
  });
  keepRunning();
  renewIfExpiring().catch(() => {});
  return true;
}

let renewAsked = false;
/** The certificate lasts about two years: offer to renew it in its last month, once per run. */
async function renewIfExpiring() {
  if (renewAsked) return;
  renewAsked = true;
  const days = await addin().daysLeft();
  if (days == null || days > 30) return;
  const choice = await message({
    type: 'warning', buttons: ['Renew now', 'Later'], defaultId: 0, cancelId: 1,
    message: days > 0 ? `The Chart Craft certificate expires in ${days} days` : 'The Chart Craft certificate has expired',
    detail: 'Without a valid certificate the PowerPoint tab goes blank. Renewing takes a few seconds; Windows or macOS will ask you to confirm it again.',
  });
  if (choice.response !== 0) return;
  try {
    addinServer?.close();
    addinServer = null;
    await addin().renewCertificate();
    await serveAddin();
    await message({ type: 'info', message: 'The certificate was renewed', detail: 'Close PowerPoint and open it again.' });
  } catch (error) {
    // the old certificate was put back: keep serving with it
    await serveAddin().catch(() => {});
    dialog.showErrorBox('Could not renew the certificate', error.message);
  }
}

/** On Windows the add-in needs the app to stay alive after its window closes. */
function keepRunning() {
  if (process.platform !== 'win32' || tray) return;
  tray = new Tray(nativeImage.createFromPath(path.join(SRC, 'addin', 'icons', 'app-32.png')));
  tray.setToolTip('Chart Craft is serving the PowerPoint add-in');
  const open = () => { if (win) win.show(); else createWindow(); };
  tray.setContextMenu(Menu.buildFromTemplate([{ label: 'Open Chart Craft', click: open }, { label: 'Check for Updates…', click: checkForUpdates }, { label: 'Quit', click: () => app.quit() }]));
  tray.on('click', open);
}

// a hidden window cannot own a dialog, so only use it as the parent while it is visible
const message = (options) => (win?.isVisible() ? dialog.showMessageBox(win, options) : dialog.showMessageBox(options));

async function installAddin() {
  const mac = process.platform === 'darwin';
  const consent = await message({
    type: 'question', buttons: ['Set up', 'Cancel'], defaultId: 0, cancelId: 1,
    message: 'Add Chart Craft to PowerPoint?',
    detail: [
      'This will, for your user account only:',
      '• create a security certificate for “localhost” (this computer) and trust it, so PowerPoint can load the add-in over HTTPS',
      mac ? '• place the add-in file in PowerPoint’s add-in folder' : '• register the add-in in your Office settings in the registry',
      mac ? 'macOS will ask for your password or Touch ID.' : 'Windows will ask you to confirm the certificate.',
      '', 'Chart Craft sends nothing about you or your charts over the internet; it only asks GitHub once a day whether a newer version exists. You can undo all of this with PowerPoint → Remove Add-in.',
    ].join('\n'),
  });
  if (consent.response !== 0) return;
  try {
    await addin().install();
    await serveAddin();
    // on Windows the add-in needs the app running, so start it quietly with Windows (no window, just the tray icon)
    if (process.platform === 'win32') app.setLoginItemSettings({ openAtLogin: true, args: ['--background'] });
    await message({
      type: 'info', message: 'Chart Craft is set up',
      detail: mac
        ? 'Quit PowerPoint completely and open it again. Then choose Home → Add-ins → Chart Craft (listed under developer add-ins). A Chart Craft tab appears. Keep this app open while you use it.'
        : 'Close PowerPoint and open it again. A Chart Craft tab appears. Keep this app running while you use it.',
    });
  } catch (error) {
    dialog.showErrorBox('Could not set up the add-in', error.message);
  }
}

async function removeAddin() {
  const consent = await message({
    type: 'question', buttons: ['Remove', 'Cancel'], cancelId: 1,
    message: 'Remove the PowerPoint add-in?', detail: 'Deletes the localhost certificate and the add-in registration. Charts already on your slides stay.',
  });
  if (consent.response !== 0) return;
  try {
    addinServer?.close();
    addinServer = null;
    tray?.destroy();
    tray = null;
    await addin().remove();
    if (process.platform === 'win32') app.setLoginItemSettings({ openAtLogin: false });
    await message({ type: 'info', message: 'The add-in was removed.' });
  } catch (error) {
    dialog.showErrorBox('Could not remove the add-in', error.message);
  }
}

const argFile = (argv) => argv.slice(1).find((a) => !a.startsWith('-') && OPEN_EXT.test(a) && !a.endsWith('package.json'));

/** Print one 16:9 page per slide SVG. Scripts and network are off in the print window. */
async function printPdf(svgs) {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'chartcraft-'));
  const page = path.join(dir, 'print.html');
  const html = `<!doctype html><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; img-src data:"><style>@page{size:13.333in 7.5in;margin:0}body{margin:0}svg{display:block;width:13.333in;height:7.5in;page-break-after:always}svg:last-of-type{page-break-after:auto}</style>${svgs.join('')}`;
  await writeFile(page, html);
  const printer = new BrowserWindow({ show: false, webPreferences: { javascript: false, sandbox: true } });
  try {
    await printer.loadURL(pathToFileURL(page).href);
    return await printer.webContents.printToPDF({ printBackground: true, preferCSSPageSize: true });
  } finally {
    printer.destroy();
    await rm(dir, { recursive: true, force: true });
  }
}

async function headless() {
  const [input, output] = process.argv.slice(renderAt + 1);
  try {
    if (!input || !output) throw new Error('Usage: --render <project.json|.chartcraft> <out.pptx|out.svg|out.pdf>');
    const written = await renderFile(path.resolve(input), path.resolve(output), { readFile, writeFile, printPdf });
    process.stdout.write(`${written.join('\n')}\n`);
    app.exit(0);
  } catch (error) {
    process.stderr.write(`${error.message}\n`);
    app.exit(1);
  }
}

async function loadFromDisk(file) {
  const info = await stat(file);
  if (info.size > MAX_FILE) throw new Error('That file is too large to open.');
  return { path: file, name: path.basename(file), bytes: await readFile(file) };
}

async function openPath(file) {
  try {
    const data = await loadFromDisk(file);
    approved.add(file);
    win?.webContents.send('open-file', data);
  } catch (error) {
    dialog.showErrorBox('Could not open the file', error.message);
  }
}

const send = (action) => () => win?.webContents.send('menu', action);

function buildMenu() {
  const mac = process.platform === 'darwin';
  const template = [
    ...(mac ? [{ role: 'appMenu' }] : []),
    { label: 'File', submenu: [
      { label: 'New', accelerator: 'CmdOrCtrl+N', click: send('new') },
      { label: 'Open…', accelerator: 'CmdOrCtrl+O', click: send('open') },
      { type: 'separator' },
      { label: 'Save', accelerator: 'CmdOrCtrl+S', click: send('save') },
      { label: 'Save As…', accelerator: 'CmdOrCtrl+Shift+S', click: send('saveAs') },
      { type: 'separator' },
      { label: 'Import Data (Excel / CSV)…', accelerator: 'CmdOrCtrl+I', click: send('importData') },
      { label: 'Import Charts from PowerPoint…', click: send('importCharts') },
      { label: 'Library…', accelerator: 'CmdOrCtrl+L', click: send('library') },
      { label: 'Export to PowerPoint…', accelerator: 'CmdOrCtrl+E', click: send('exportPptx') },
      { label: 'Export Slide as PNG…', click: send('exportPng') },
      { label: 'Export Slide as SVG…', click: send('exportSvg') },
      { label: 'Export PDF…', click: send('exportPdf') },
      { type: 'separator' },
      mac ? { role: 'close' } : { role: 'quit' },
    ] },
    { label: 'Edit', submenu: [
      { label: 'Undo', accelerator: 'CmdOrCtrl+Z', click: send('undo') },
      { label: 'Redo', accelerator: mac ? 'Cmd+Shift+Z' : 'Ctrl+Y', click: send('redo') },
      { type: 'separator' },
      { role: 'cut' }, { role: 'copy' }, { role: 'paste' }, { role: 'selectAll' },
      { type: 'separator' },
      { label: 'Copy Slide as Image', accelerator: 'CmdOrCtrl+Shift+C', click: send('copyImage') },
    ] },
    { label: 'View', submenu: [{ role: 'resetZoom' }, { role: 'zoomIn' }, { role: 'zoomOut' }, { type: 'separator' }, { role: 'togglefullscreen' }, { role: 'toggleDevTools' }] },
    { label: 'PowerPoint', submenu: [
      { label: 'Set Up Add-in…', click: installAddin },
      { label: 'Remove Add-in…', click: removeAddin },
    ] },
    { role: 'windowMenu' },
    { role: 'help', submenu: [{ label: 'How to use Chart Craft', click: send('help') }, { label: 'Check for Updates…', click: checkForUpdates }] },
  ];
  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

function createWindow({ show = true } = {}) {
  win = new BrowserWindow({
    width: 1440, height: 920, minWidth: 980, minHeight: 640, show,
    title: 'Chart Craft', backgroundColor: '#F3F4F6',
    webPreferences: {
      preload: path.join(HERE, 'preload.cjs'),
      contextIsolation: true, nodeIntegration: false, sandbox: true,
    },
  });
  win.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  win.webContents.on('will-navigate', (event) => event.preventDefault());
  win.on('close', (event) => {
    if (!dirty || smokeAt >= 0) return;
    const choice = dialog.showMessageBoxSync(win, {
      type: 'warning', buttons: ['Discard changes', 'Cancel'], defaultId: 1, cancelId: 1,
      message: 'You have unsaved changes.', detail: 'Close without saving them?',
    });
    if (choice === 1) event.preventDefault();
  });
  win.on('closed', () => { win = null; });
  return win.loadURL('app://bundle/renderer/index.html');
}

// ---- local library: a folder on this computer that the user chooses -------

const LIBRARY_EXT = /\.(pptx|potx|svg|png|jpe?g)$/i;
const libraryConfig = () => path.join(app.getPath('userData'), 'library.json');
let libraryRoot = null;

async function listLibrary(root) {
  const files = [];
  const walk = async (dir, depth) => {
    if (depth > 6 || files.length >= 8000) return;
    for (const entry of await readdir(dir, { withFileTypes: true })) {
      if (entry.name.startsWith('.') || entry.name.startsWith('~$')) continue;
      const full = path.join(dir, entry.name);
      if (entry.isDirectory()) await walk(full, depth + 1);
      else if (entry.isFile() && LIBRARY_EXT.test(entry.name) && files.length < 8000) files.push(path.relative(root, full));
    }
  };
  await walk(root, 0);
  return { root, files: files.sort() };
}

/** Resolve a library-relative path, refusing anything outside the chosen folder. */
async function libraryFile(relative) {
  if (!libraryRoot || typeof relative !== 'string' || !LIBRARY_EXT.test(relative)) throw new Error('Not a library file.');
  const root = await realpath(libraryRoot);
  const full = await realpath(path.join(root, relative));
  if (!full.startsWith(root + path.sep)) throw new Error('That file is outside the library folder.');
  return full;
}

function registerLibrary() {
  ipcMain.handle('library-open', async (_e, choose) => {
    if (!choose && !libraryRoot) {
      try { libraryRoot = JSON.parse(await readFile(libraryConfig(), 'utf8')).root; } catch { /* none chosen yet */ }
    }
    if (choose) {
      const result = await dialog.showOpenDialog(win, { properties: ['openDirectory'], message: 'Choose a folder of presentations and images' });
      if (result.canceled || !result.filePaths[0]) return null;
      libraryRoot = result.filePaths[0];
      await writeFile(libraryConfig(), JSON.stringify({ root: libraryRoot }));
    }
    if (!libraryRoot) return null;
    try { return await listLibrary(libraryRoot); } catch { return null; }
  });
  ipcMain.handle('library-read', async (_e, relative) => loadFromDisk(await libraryFile(relative)));
  ipcMain.handle('library-launch', async (_e, relative) => {
    const problem = await shell.openPath(await libraryFile(relative));
    if (problem) throw new Error(problem);
  });
}

function registerIpc() {
  registerLibrary();
  const filters = {
    project: [{ name: 'Chart Craft, JSON or PowerPoint', extensions: ['chartcraft', 'json', 'pptx'] }],
    data: [{ name: 'Excel or text data', extensions: ['xlsx', 'csv', 'tsv', 'txt'] }],
    style: [{ name: 'Style file', extensions: ['json'] }],
    presentation: [{ name: 'PowerPoint', extensions: ['pptx', 'potx'] }],
  };
  ipcMain.handle('open-dialog', async (_e, kind) => {
    const result = await dialog.showOpenDialog(win, { properties: ['openFile'], filters: filters[kind] || filters.project });
    if (result.canceled || !result.filePaths[0]) return null;
    const file = result.filePaths[0];
    approved.add(file);
    return loadFromDisk(file);
  });
  ipcMain.handle('save-file', async (_e, { path: existing, defaultName, ext, label, bytes }) => {
    let target = existing && approved.has(existing) ? existing : null;
    if (!target) {
      const result = await dialog.showSaveDialog(win, { defaultPath: defaultName, filters: [{ name: label, extensions: [ext] }] });
      if (result.canceled || !result.filePath) return null;
      target = result.filePath;
    }
    await writeFile(target, Buffer.from(bytes));
    approved.add(target);
    return target;
  });
  ipcMain.handle('read-linked', async (_e, file) => {
    if (typeof file !== 'string' || !path.isAbsolute(file) || !DATA_EXT.test(file)) throw new Error('Only Excel and text files can be linked.');
    if (!approved.has(file)) {
      const choice = await dialog.showMessageBox(win, {
        type: 'question', buttons: ['Read file', 'Cancel'], cancelId: 1,
        message: 'This project links to a data file.', detail: file,
      });
      if (choice.response !== 0) return null;
      approved.add(file);
    }
    return loadFromDisk(file);
  });
  ipcMain.handle('watch-files', (_e, files) => {
    const wanted = new Set(files.filter((f) => approved.has(f)));
    for (const [file, w] of watchers) if (!wanted.has(file)) { w.close(); watchers.delete(file); }
    for (const file of wanted) {
      if (watchers.has(file)) continue;
      let timer = null;
      try {
        // watch the folder: Excel saves by replacing the file
        const w = watch(path.dirname(file), (_type, name) => {
          if (name && name !== path.basename(file)) return;
          clearTimeout(timer);
          timer = setTimeout(() => win?.webContents.send('linked-changed', file), 600);
        });
        watchers.set(file, w);
      } catch { /* the folder may be gone */ }
    }
  });
  ipcMain.handle('export-pdf', (_e, svgs) => printPdf(svgs));
  ipcMain.handle('setup-addin', installAddin);
  ipcMain.handle('copy-image', (_e, bytes) => clipboard.writeImage(nativeImage.createFromBuffer(Buffer.from(bytes))));
  ipcMain.handle('reveal', (_e, file) => { if (approved.has(file)) shell.showItemInFolder(file); });
  ipcMain.on('state', (_e, state) => {
    dirty = Boolean(state.dirty);
    if (!win) return;
    win.setTitle(`${state.name || 'Untitled'}${dirty ? ' •' : ''} — Chart Craft`);
    win.setDocumentEdited?.(dirty);
  });
  ipcMain.on('ready', () => {
    if (pendingOpen) openPath(pendingOpen);
    pendingOpen = null;
  });
}

/** Launch hidden, exercise the UI and exports, save evidence, quit. Used to verify builds. */
async function smoke() {
  const out = path.resolve(process.argv[smokeAt + 1] || 'smoke');
  const problems = [];
  const fail = setTimeout(() => { process.stderr.write('smoke test timed out\n'); app.exit(1); }, 90000);
  app.on('web-contents-created', (_e, contents) => {
    contents.on('console-message', (event) => { if (event.level === 'error') problems.push(event.message); });
    contents.on('preload-error', (_ev, _p, error) => problems.push(error.message));
    contents.on('did-fail-load', (_ev, code, text) => problems.push(`load failed ${code} ${text}`));
  });
  await createWindow({ show: false });
  const { mkdir } = await import('node:fs/promises');
  await mkdir(out, { recursive: true });
  const report = await win.webContents.executeJavaScript('window.chartCraftSelfTest()');
  await writeFile(path.join(out, 'smoke.pptx'), Buffer.from(report.pptx));
  await writeFile(path.join(out, 'smoke.png'), Buffer.from(report.png));
  await writeFile(path.join(out, 'smoke.pdf'), Buffer.from(report.pdf));
  await new Promise((r) => setTimeout(r, 800));
  const shot = await win.webContents.capturePage();
  await writeFile(path.join(out, 'window.png'), shot.toPNG());
  const summary = { checks: report.checks, problems, version: app.getVersion(), platform: process.platform, arch: process.arch };
  await writeFile(path.join(out, 'report.json'), JSON.stringify(summary, null, 2));
  process.stdout.write(`${JSON.stringify(summary)}\n`);
  clearTimeout(fail);
  app.exit(problems.length || Object.values(report.checks).some((v) => !v) ? 1 : 0);
}

if (renderAt >= 0) {
  app.dock?.hide();
  app.on('window-all-closed', () => {}); // the print window closes before we exit
  app.whenReady().then(headless);
} else if (smokeAt < 0 && !app.requestSingleInstanceLock()) {
  app.quit();
} else {
  pendingOpen = argFile(process.argv) || null;
  app.on('open-file', (event, file) => {
    event.preventDefault();
    if (win) openPath(file);
    else pendingOpen = file;
  });
  app.on('second-instance', (_e, argv) => {
    const file = argFile(argv);
    if (win) { if (win.isMinimized()) win.restore(); win.focus(); }
    if (file) openPath(file);
  });
  app.whenReady().then(async () => {
    protocol.handle('app', async (request) => {
      const url = new URL(request.url);
      const file = path.normalize(path.join(SRC, decodeURIComponent(url.pathname)));
      if (url.host !== 'bundle' || !file.startsWith(SRC + path.sep)) return new Response('Not found', { status: 404 });
      const types = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.svg': 'image/svg+xml', '.png': 'image/png' };
      try {
        return new Response(await readFile(file), { headers: { 'content-type': types[path.extname(file)] || 'application/octet-stream' } });
      } catch {
        return new Response('Not found', { status: 404 });
      }
    });
    session.defaultSession.setPermissionRequestHandler((_wc, _permission, callback) => callback(false));
    buildMenu();
    registerIpc();
    if (smokeAt >= 0) {
      await smoke().catch((error) => { process.stderr.write(`${error.stack}\n`); app.exit(1); });
      return;
    }
    const installed = await addin().isInstalled().catch(() => false);
    // started with Windows: stay in the tray, no window, until someone opens it
    if (!(process.argv.includes('--background') && installed)) await createWindow();
    serveAddin()
      .then((ok) => { if (process.env.CHARTCRAFT_DEBUG) process.stderr.write(`add-in server: ${ok ? 'running' : 'not set up'}\n`); })
      .catch((error) => {
        if (process.env.CHARTCRAFT_DEBUG) process.stderr.write(`add-in server failed: ${error.stack}\n`);
        win?.webContents.send('notice', `PowerPoint add-in could not start: ${error.message}`);
      });
    app.on('activate', () => { if (!win) createWindow(); });
    // installed copies keep themselves current (see updater.js)
    updater = createUpdater({ app, net, dialog, shell, spawn, writeFile, tmpdir: os.tmpdir, path, notify: (text) => win?.webContents.send('notice', text) });
    updater.start();
    app.on('before-quit', () => updater?.installOnQuit());
    // the first time the app is opened, offer to set up PowerPoint right away
    const flag = path.join(app.getPath('userData'), 'setup-offered');
    const offered = await stat(flag).then(() => true, () => false);
    if (shouldOfferSetup({ installed, offered, env: process.env, smoke: smokeAt >= 0 })) {
      await writeFile(flag, new Date().toISOString());
      setTimeout(() => installAddin().catch(() => {}), 1200);
    }
  });
  app.on('window-all-closed', () => { if (process.platform !== 'darwin' && !addinServer) app.quit(); });
}
