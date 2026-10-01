// Automatic updates for the installed Windows app. Each new build published to GitHub Releases
// (see .github/workflows/desktop.yml) is picked up here: MeeBI checks when it starts and every few
// hours, downloads the new version quietly in the background, then asks before restarting. If the
// user says "Later", the update installs the next time MeeBI is closed. Offline, every check simply
// fails silently and the app keeps working as it is.

const { app, dialog } = require('electron');
const { autoUpdater } = require('electron-updater');

const RECHECK_MS = 6 * 60 * 60 * 1000;

let getWindow = () => null;
let manual = false;        // the user asked from the Help menu, so tell them the outcome
let busy = false;
let readyVersion = null;   // downloaded and waiting for a restart

autoUpdater.autoDownload = true;
autoUpdater.autoInstallOnAppQuit = true;
autoUpdater.logger = null;

function message(opts) {
  const win = getWindow();
  return win ? dialog.showMessageBox(win, { title: 'MeeBI', ...opts }) : dialog.showMessageBox({ title: 'MeeBI', ...opts });
}

function askToRestart(version) {
  message({
    type: 'info',
    message: `MeeBI ${version} is ready to install`,
    detail: 'Restart MeeBI now to finish the update. Your workbook is autosaved, and it reopens after the restart.\n\nIf you choose Later, the update installs the next time you close MeeBI.',
    buttons: ['Restart now', 'Later'],
    defaultId: 0,
    cancelId: 1,
  }).then(r => { if (r.response === 0) setImmediate(() => autoUpdater.quitAndInstall()); });
}

autoUpdater.on('update-available', info => {
  if (manual) message({ type: 'info', message: `MeeBI ${info.version} is available`, detail: 'It is downloading in the background. MeeBI will ask you to restart when it is ready.' });
  manual = false;
});
autoUpdater.on('update-not-available', () => {
  if (manual) message({ type: 'info', message: 'MeeBI is up to date', detail: `You have the latest version, ${app.getVersion()}.` });
  manual = false;
});
autoUpdater.on('update-downloaded', info => {
  busy = false;
  readyVersion = info.version;
  askToRestart(info.version);
});
autoUpdater.on('error', () => {
  busy = false;
  if (manual) message({ type: 'warning', message: 'Could not check for updates', detail: 'MeeBI could not reach the update server. Check your internet connection and try again. Everything else keeps working offline.' });
  manual = false;
});

function check(fromMenu) {
  if (!app.isPackaged) {
    if (fromMenu) message({ type: 'info', message: 'Updates are only available in the installed app', detail: 'This copy of MeeBI was started from the source code.' });
    return;
  }
  if (readyVersion) { askToRestart(readyVersion); return; }
  manual = fromMenu;
  if (busy) return;
  busy = true;
  autoUpdater.checkForUpdates().catch(() => { busy = false; });
}

function initUpdates(windowGetter) {
  getWindow = windowGetter;
  // the portable .exe and the zip have no installer to update, only the installed app does
  if (!app.isPackaged || process.env.PORTABLE_EXECUTABLE_DIR) return;
  setTimeout(() => check(false), 5000);
  setInterval(() => check(false), RECHECK_MS).unref?.();
}

module.exports = { initUpdates, checkForUpdates: () => check(true) };
