const path = require('path');
const fs = require('fs');
const { execFileSync } = require('child_process');

module.exports = async function (context) {
  if (context.electronPlatformName !== 'win32') return;

  const appOutDir = context.appOutDir;
  const exePath = path.join(appOutDir, 'MeeBI.exe');
  if (!fs.existsSync(exePath)) return;

  const iconPath = path.resolve(__dirname, '..', 'build', 'icon.ico');
  const rceditPath = path.resolve(__dirname, '..', 'node_modules', 'rcedit', 'bin', 'rcedit-x64.exe');

  console.log(`\n[afterPack] Stamping MeeBI.exe with official icon and metadata at: ${exePath}`);

  try {
    execFileSync(rceditPath, [
      exePath,
      '--set-icon', iconPath,
      '--set-version-string', 'ProductName', 'MeeBI',
      '--set-version-string', 'FileDescription', 'MeeBI - Spreadsheets, Data Models & Interactive Reports',
      '--set-version-string', 'CompanyName', 'Meeket Tank',
      '--set-version-string', 'LegalCopyright', 'Copyright © Meeket Tank',
      '--set-file-version', '2.0.0',
      '--set-product-version', '2.0.0'
    ], { stdio: 'inherit' });
    console.log('[afterPack] Successfully stamped MeeBI.exe with icon and metadata!\n');
  } catch (err) {
    console.error('[afterPack] Error stamping MeeBI.exe:', err);
  }
};
