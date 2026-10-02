// MeeBI desktop (Windows / macOS / Linux) — an Electron shell around the web
// app in dist/. Adds a native menu, file associations (.meebi, .xlsx, .csv…),
// "open with", single-instance handling, native save dialogs and automatic updates.
//
// This file is bundled (with electron-updater) into dist-electron/ by `npm run build:electron`,
// so the paths below are relative to that folder.

const { app, BrowserWindow, Menu, protocol, net, shell, ipcMain, dialog, nativeImage } = require('electron');
const path = require('path');
const fs = require('fs');
const { pathToFileURL } = require('url');
const { initUpdates, checkForUpdates } = require('./updater.cjs');

// Set Application User Model ID immediately for Windows taskbar grouping and branding
if (process.platform === 'win32') {
  app.setAppUserModelId('com.meeket.meebi');
}

const DIST = path.join(__dirname, '..', 'dist');
const OPENABLE = /\.(meebi|tank|json|xlsx|xlsm|xls|ods|csv|tsv|txt)$/i;

// The app is served from app://meebi/ so IndexedDB (autosave, recent files, versions) persists
protocol.registerSchemesAsPrivileged([{ scheme: 'app', privileges: { standard: true, secure: true, supportFetchAPI: true, corsEnabled: true, stream: true } }]);

let win = null;
let pageReady = false;       // the web app has loaded and can receive files
const pendingFiles = [];

function filesFromArgv(argv) {
  return argv.slice(app.isPackaged ? 1 : 2).filter(a => OPENABLE.test(a) && fs.existsSync(a));
}

function sendFile(file) {
  if (!win || !pageReady) { pendingFiles.push(file); return; }
  try {
    const data = fs.readFileSync(file);
    win.webContents.send('meebi:open-file', { name: path.basename(file), data });
    if (win.isMinimized()) win.restore();
    win.focus();
  } catch (e) {
    console.error('MeeBI: could not open', file, e);
    dialog.showErrorBox('MeeBI', `Could not open ${file}\n\n${e.message}`);
  }
}

function menuAction(action) {
  if (win) win.webContents.send('meebi:menu', action);
}

function buildMenu() {
  const isMac = process.platform === 'darwin';
  // shortcuts the web app already handles itself are only shown in the menu, so the
  // key still reaches the page (e.g. Ctrl+Z undoes typing inside the cell editor)
  const shown = { registerAccelerator: false };
  const template = [
    ...(isMac ? [{ role: 'appMenu' }] : []),
    {
      label: '&File',
      submenu: [
        { label: 'New workbook', accelerator: 'CmdOrCtrl+N', click: () => menuAction('new') },
        { label: 'Open…', accelerator: 'CmdOrCtrl+O', click: () => menuAction('open'), ...shown },
        { label: 'Open sample workbook', click: () => menuAction('sample') },
        { type: 'separator' },
        { label: 'Save as .meebi…', accelerator: 'CmdOrCtrl+S', click: () => menuAction('save'), ...shown },
        { label: 'Export to Excel (.xlsx)…', accelerator: 'CmdOrCtrl+Shift+E', click: () => menuAction('export-xlsx') },
        { label: 'Export sheet as CSV…', click: () => menuAction('export-csv') },
        { label: 'Import data into this workbook…', click: () => menuAction('import') },
        { type: 'separator' },
        { label: 'Print…', accelerator: 'CmdOrCtrl+P', click: () => menuAction('print'), ...shown },
        { type: 'separator' },
        { label: 'Version history…', click: () => menuAction('versions') },
        { label: 'Home (recent workbooks)', click: () => menuAction('home') },
        { type: 'separator' },
        isMac ? { role: 'close' } : { role: 'quit', label: 'Exit' },
      ],
    },
    {
      label: '&Edit',
      submenu: [
        { label: 'Undo', accelerator: 'CmdOrCtrl+Z', click: () => menuAction('undo'), ...shown },
        { label: 'Redo', accelerator: 'CmdOrCtrl+Y', click: () => menuAction('redo'), ...shown },
        { type: 'separator' },
        { role: 'cut', ...shown }, { role: 'copy', ...shown }, { role: 'paste', ...shown },
        { type: 'separator' },
        { label: 'Find…', accelerator: 'CmdOrCtrl+F', click: () => menuAction('find'), ...shown },
        { label: 'Replace…', accelerator: 'CmdOrCtrl+H', click: () => menuAction('replace'), ...shown },
      ],
    },
    {
      label: '&View',
      submenu: [
        { label: 'Sheets', accelerator: 'Alt+1', click: () => menuAction('view:sheet') },
        { label: 'Data model', accelerator: 'Alt+2', click: () => menuAction('view:data') },
        { label: 'Pivots', accelerator: 'Alt+3', click: () => menuAction('view:pivot') },
        { label: 'Reports', accelerator: 'Alt+4', click: () => menuAction('view:report') },
        { type: 'separator' },
        { role: 'resetZoom' }, { role: 'zoomIn' }, { role: 'zoomOut' },
        { type: 'separator' },
        { role: 'togglefullscreen' },
        { role: 'toggleDevTools', accelerator: 'CmdOrCtrl+Shift+I' },
      ],
    },
    {
      label: '&Help',
      submenu: [
        { label: 'Keyboard shortcuts', accelerator: 'F1', click: () => menuAction('shortcuts') },
        { label: 'Ask your data…', click: () => menuAction('ask') },
        { type: 'separator' },
        { label: 'Check for updates…', click: () => checkForUpdates() },
        { label: 'About MeeBI', click: () => dialog.showMessageBox(win, { type: 'info', title: 'About MeeBI', message: `MeeBI ${app.getVersion()}`, detail: 'Spreadsheets, data models, pivots and interactive reports in one offline app.\n\nDeveloped by Meeket Tank.' }) },
      ],
    },
  ];
  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

function getAppIcon() {
  const candidates = [
    path.join(__dirname, 'icon.ico'),
    path.join(__dirname, '..', 'electron', 'icon.ico'),
    path.join(__dirname, '..', 'build', 'icon.ico'),
    process.resourcesPath ? path.join(process.resourcesPath, 'build', 'icon.ico') : '',
    process.resourcesPath ? path.join(process.resourcesPath, 'electron', 'icon.ico') : '',
    path.join(__dirname, 'icon.png'),
    path.join(__dirname, '..', 'electron', 'icon.png'),
    path.join(__dirname, '..', 'build', 'icon.png'),
    process.resourcesPath ? path.join(process.resourcesPath, 'electron', 'icon.png') : '',
  ];
  for (const c of candidates) {
    if (c && fs.existsSync(c)) {
      try {
        const img = nativeImage.createFromPath(c);
        if (!img.isEmpty()) return img;
      } catch (err) {
        console.error('MeeBI: Failed to load icon from', c, err);
      }
    }
  }
  return undefined;
}

function createWindow() {
  const appIcon = getAppIcon();
  win = new BrowserWindow({
    width: 1440, height: 900, minWidth: 800, minHeight: 560,
    title: 'MeeBI',
    backgroundColor: '#ffffff',
    icon: appIcon,
    show: false,
    webPreferences: { preload: path.join(__dirname, 'preload.cjs'), contextIsolation: true, nodeIntegration: false, sandbox: true, spellcheck: false },
  });
  if (appIcon) {
    win.setIcon(appIcon);
  }
  win.once('ready-to-show', () => { win.maximize(); win.show(); });
  win.loadURL('app://meebi/index.html');
  win.webContents.on('did-start-loading', () => { pageReady = false; });
  win.webContents.on('did-finish-load', () => { pageReady = true; pendingFiles.splice(0).forEach(sendFile); });
  // external links open in the browser, never inside the app
  win.webContents.setWindowOpenHandler(({ url }) => { if (/^(https?|mailto):/i.test(url)) shell.openExternal(url); return { action: 'deny' }; });
  win.webContents.on('will-navigate', (e, url) => { if (!url.startsWith('app://')) { e.preventDefault(); if (/^https?:/i.test(url)) shell.openExternal(url); } });
  // the window title follows the workbook name
  win.on('page-title-updated', () => undefined);
  win.on('closed', () => { win = null; pageReady = false; });
}

// only one MeeBI window; files opened later go to it
if (!app.requestSingleInstanceLock()) {
  app.quit();
} else {
  app.on('second-instance', (_e, argv) => { filesFromArgv(argv).forEach(sendFile); if (win) { if (win.isMinimized()) win.restore(); win.focus(); } });
  app.on('open-file', (e, file) => { e.preventDefault(); sendFile(file); }); // macOS
  pendingFiles.push(...filesFromArgv(process.argv));

  app.whenReady().then(() => {
    protocol.handle('app', req => {
      const { pathname } = new URL(req.url);
      let file = path.normalize(path.join(DIST, decodeURIComponent(pathname)));
      if (!file.startsWith(DIST) || !fs.existsSync(file) || fs.statSync(file).isDirectory()) file = path.join(DIST, 'index.html');
      return net.fetch(pathToFileURL(file).toString());
    });
    ipcMain.handle('meebi:version', () => app.getVersion());
    buildMenu();
    createWindow();
    initUpdates(() => win);
    app.on('activate', () => { if (!BrowserWindow.getAllWindows().length) createWindow(); });
  });
  app.on('window-all-closed', () => { if (process.platform !== 'darwin') app.quit(); });
}
