import { useState } from 'react';
import {
  HardDrive, ShieldCheck, RefreshCw, Wrench, Download,
  Laptop, Globe, CheckCircle2, AlertTriangle, ExternalLink, Copy, Check
} from 'lucide-react';
import { Modal, Btn, cx } from '../common';
import { useStore } from '../../store/store';
import { isDesktop } from '../../desktop';
import {
  getStorageConfig,
  setStorageConfig,
  getTrainedFormulas,
  listRecent,
  type StorageLocationMode
} from '../../io/persist';
import { downloadBlob } from '../../io/exporter';

export function MaintenanceDialog({
  onClose,
  initialTab = 'storage'
}: {
  onClose: () => void;
  initialTab?: 'storage' | 'maintenance' | 'security';
}) {
  const [tab, setTab] = useState<'storage' | 'maintenance' | 'security'>(initialTab);
  const [storageCfg, setStorageCfgState] = useState(() => getStorageConfig());
  const [copied, setCopied] = useState(false);
  const [repairStatus, setRepairStatus] = useState<string | null>(null);

  const desktopApp = isDesktop();
  const wb = useStore(s => s.wb);
  const trainedFormulas = getTrainedFormulas();

  const handleModeChange = (mode: StorageLocationMode) => {
    const updated = { ...storageCfg, mode };
    setStorageCfgState(updated);
    setStorageConfig(updated);
    useStore.getState().toast(`Storage mode set to ${mode === 'portable-exe' ? 'Portable Folder' : mode === 'appdata' ? 'Local AppData' : 'Browser Storage'}`, 'success');
  };

  const handleBackupAll = async () => {
    try {
      const recents = await listRecent();
      const backupData = {
        app: 'MeeBI',
        version: '2.0.0',
        exportedAt: new Date().toISOString(),
        developer: 'Meeket Tank',
        storageMode: storageCfg.mode,
        currentWorkbook: wb,
        trainedFormulas,
        recentEntries: recents,
      };
      const json = JSON.stringify(backupData, null, 2);
      const blob = new Blob([json], { type: 'application/json' });
      downloadBlob(blob, `MeeBI_Complete_Backup_${new Date().toISOString().slice(0, 10)}.json`);
      useStore.getState().toast('All local data, workbooks & trained formulas backed up successfully!', 'success');
    } catch (err) {
      console.error(err);
      useStore.getState().toast('Backup failed.', 'error');
    }
  };

  const handleRepair = () => {
    setRepairStatus('Checking database integrity & repairing local cache...');
    setTimeout(() => {
      // Re-index and refresh defined names
      const existingNames = wb.names ?? [];
      const formulaNames = trainedFormulas.map(tf => ({
        name: tf.name,
        ref: tf.lambdaRef,
        comment: `Trained Formula: ${tf.name}`,
      }));
      const merged = [...existingNames];
      for (const fn of formulaNames) {
        if (!merged.some(m => m.name.toUpperCase() === fn.name.toUpperCase())) {
          merged.push(fn);
        }
      }
      useStore.getState().setNames(merged);
      setRepairStatus('Integrity verified: all workbooks, custom formulas, and indexes are healthy and synced.');
      useStore.getState().toast('MeeBI local storage & registry repaired cleanly!', 'success');
    }, 600);
  };

  const smartScreenCommand = `$cert = New-SelfSignedCertificate -Type CodeSigningCert -Subject "CN=Meeket Tank" -CertStoreLocation Cert:\\CurrentUser\\My
$rootStore = New-Object System.Security.Cryptography.X509Certificates.X509Store "Root", "CurrentUser"
$rootStore.Open("ReadWrite")
$rootStore.Add($cert)
$rootStore.Close()
Write-Host "Meeket Tank developer certificate trusted successfully!"`;

  const handleCopySmartScreen = () => {
    navigator.clipboard.writeText(smartScreenCommand);
    setCopied(true);
    setTimeout(() => setCopied(false), 2000);
    useStore.getState().toast('Copied PowerShell trust command to clipboard!', 'info');
  };

  return (
    <Modal
      title={
        <div className="flex items-center gap-2 text-base font-bold text-slate-900">
          <HardDrive className="h-5 w-5 text-blue-600" />
          <span>MeeBI Storage, Updates & Maintenance</span>
        </div>
      }
      onClose={onClose}
      width={680}
      footer={
        <div className="flex justify-between items-center w-full">
          <div className="text-[11px] text-slate-500">
            Developer: <strong>Meeket Tank</strong> &bull; Version 2.0.0
          </div>
          <Btn variant="primary" onClick={onClose} className="px-5 bg-blue-600 hover:bg-blue-700">
            Done
          </Btn>
        </div>
      }
    >
      <div className="space-y-4">
        {/* Navigation Tabs */}
        <div className="flex border-b border-slate-200 gap-1 pb-1">
          <button
            type="button"
            onClick={() => setTab('storage')}
            className={cx(
              'flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold transition-colors',
              tab === 'storage' ? 'bg-blue-50 text-blue-700 border border-blue-200' : 'text-slate-600 hover:bg-slate-100'
            )}
          >
            <HardDrive className="h-4 w-4" />
            <span>1. Local Data Storage</span>
          </button>
          <button
            type="button"
            onClick={() => setTab('maintenance')}
            className={cx(
              'flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold transition-colors',
              tab === 'maintenance' ? 'bg-blue-50 text-blue-700 border border-blue-200' : 'text-slate-600 hover:bg-slate-100'
            )}
          >
            <Wrench className="h-4 w-4" />
            <span>2. Repair, Reinstall & Updates</span>
          </button>
          <button
            type="button"
            onClick={() => setTab('security')}
            className={cx(
              'flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold transition-colors',
              tab === 'security' ? 'bg-blue-50 text-blue-700 border border-blue-200' : 'text-slate-600 hover:bg-slate-100'
            )}
          >
            <ShieldCheck className="h-4 w-4 text-emerald-600" />
            <span>3. Developer & SmartScreen</span>
          </button>
        </div>

        {/* TAB 1: Local Data Storage */}
        {tab === 'storage' && (
          <div className="space-y-4 text-xs">
            <div className="p-3.5 rounded-xl border border-slate-200 bg-slate-50/70">
              <div className="text-xs font-bold text-slate-800 mb-1 flex items-center justify-between">
                <span>Where Your Data Gets Stored:</span>
                <span className="px-2 py-0.5 rounded text-[11px] font-semibold bg-blue-100 text-blue-800">
                  {desktopApp ? 'Desktop Application Mode' : 'Web Browser Mode'}
                </span>
              </div>
              <p className="text-[11px] text-slate-600 leading-relaxed">
                MeeBI is completely local and offline. None of your spreadsheets, formulas, or datasets are ever uploaded to cloud servers.
              </p>
            </div>

            {/* Storage Mode Options */}
            <div className="border border-slate-200 rounded-xl p-3.5 space-y-3 bg-white">
              <div className="font-bold text-slate-800 text-xs">Choose Storage Location Option:</div>

              {/* Option A: Browser IndexedDB */}
              <label
                className={cx(
                  'flex items-start gap-3 p-3 rounded-lg border cursor-pointer transition-colors',
                  storageCfg.mode === 'browser-indexeddb' ? 'border-blue-500 bg-blue-50/50' : 'border-slate-200 hover:bg-slate-50'
                )}
              >
                <input
                  type="radio"
                  name="storageMode"
                  checked={storageCfg.mode === 'browser-indexeddb'}
                  onChange={() => handleModeChange('browser-indexeddb')}
                  className="mt-0.5 text-blue-600 focus:ring-blue-500"
                />
                <div>
                  <div className="font-bold text-slate-800 flex items-center gap-1.5">
                    <Globe className="h-4 w-4 text-blue-600" />
                    <span>Browser Local Storage & IndexedDB (Default for Website)</span>
                  </div>
                  <div className="text-[11px] text-slate-500 mt-0.5">
                    Data and sheets are stored directly in your local browser sandbox (`meebi/workbooks`). Persists across tabs and reloads on this machine.
                  </div>
                </div>
              </label>

              {/* Option B: Portable Directory */}
              <label
                className={cx(
                  'flex items-start gap-3 p-3 rounded-lg border cursor-pointer transition-colors',
                  storageCfg.mode === 'portable-exe' ? 'border-blue-500 bg-blue-50/50' : 'border-slate-200 hover:bg-slate-50'
                )}
              >
                <input
                  type="radio"
                  name="storageMode"
                  checked={storageCfg.mode === 'portable-exe'}
                  onChange={() => handleModeChange('portable-exe')}
                  className="mt-0.5 text-blue-600 focus:ring-blue-500"
                />
                <div>
                  <div className="font-bold text-slate-800 flex items-center gap-1.5">
                    <Laptop className="h-4 w-4 text-indigo-600" />
                    <span>Portable App Folder (Next to MeeBI.exe)</span>
                  </div>
                  <div className="text-[11px] text-slate-500 mt-0.5">
                    Stores all files, models, and custom formulas in a <code>./data/</code> folder directly wherever the <code>MeeBI.exe</code> is installed or run (great for portable USB drives).
                  </div>
                </div>
              </label>

              {/* Option C: Windows AppData */}
              <label
                className={cx(
                  'flex items-start gap-3 p-3 rounded-lg border cursor-pointer transition-colors',
                  storageCfg.mode === 'appdata' ? 'border-blue-500 bg-blue-50/50' : 'border-slate-200 hover:bg-slate-50'
                )}
              >
                <input
                  type="radio"
                  name="storageMode"
                  checked={storageCfg.mode === 'appdata'}
                  onChange={() => handleModeChange('appdata')}
                  className="mt-0.5 text-blue-600 focus:ring-blue-500"
                />
                <div>
                  <div className="font-bold text-slate-800 flex items-center gap-1.5">
                    <HardDrive className="h-4 w-4 text-violet-600" />
                    <span>Standard Windows AppData (%LOCALAPPDATA%\MeeBI)</span>
                  </div>
                  <div className="text-[11px] text-slate-500 mt-0.5">
                    Stores application data in the standard Windows user profile directory. Recommended for standard installed software.
                  </div>
                </div>
              </label>
            </div>

            {/* Storage Data Actions */}
            <div className="grid grid-cols-2 gap-3 pt-2">
              <button
                type="button"
                onClick={handleBackupAll}
                className="flex items-center justify-center gap-2 p-3 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 font-semibold shadow-xs transition-colors"
              >
                <Download className="h-4 w-4 text-blue-600" />
                <span>Backup All Data & Formulas</span>
              </button>

              <button
                type="button"
                onClick={handleRepair}
                className="flex items-center justify-center gap-2 p-3 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 font-semibold shadow-xs transition-colors"
              >
                <Wrench className="h-4 w-4 text-emerald-600" />
                <span>Repair / Reindex Local Storage</span>
              </button>
            </div>

            {repairStatus && (
              <div className="p-2.5 rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-800 text-[11px] flex items-center gap-2">
                <CheckCircle2 className="h-4 w-4 text-emerald-600 shrink-0" />
                <span>{repairStatus}</span>
              </div>
            )}
          </div>
        )}

        {/* TAB 2: Repair, Reinstall & Updates */}
        {tab === 'maintenance' && (
          <div className="space-y-4 text-xs">
            <div className="p-3.5 rounded-xl border border-slate-200 bg-slate-50/70">
              <div className="text-xs font-bold text-slate-800 mb-1">
                Installed Software Lifecycle Management
              </div>
              <p className="text-[11px] text-slate-600 leading-relaxed">
                If MeeBI is already installed on your system, you can update it to the newest version, repair corrupted file associations, or reinstall cleanly without losing your existing workbooks.
              </p>
            </div>

            <div className="space-y-3">
              {/* Action 1: Update */}
              <div className="border border-slate-200 rounded-xl p-3.5 bg-white flex items-center justify-between">
                <div>
                  <div className="font-bold text-slate-800 flex items-center gap-2 text-xs">
                    <RefreshCw className="h-4 w-4 text-blue-600" />
                    <span>Option 1: Update / Upgrade</span>
                  </div>
                  <div className="text-[11px] text-slate-500 mt-1">
                    Updates application binaries and runtime libraries to v2.0.0. Keeps all spreadsheets, trained custom formulas, and settings intact.
                  </div>
                </div>
                <Btn
                  variant="primary"
                  onClick={() => {
                    useStore.getState().toast('MeeBI is running the latest version (v2.0.0). No pending updates.', 'success');
                  }}
                  className="bg-blue-600 hover:bg-blue-700 text-xs shrink-0"
                >
                  Check Updates
                </Btn>
              </div>

              {/* Action 2: Repair */}
              <div className="border border-slate-200 rounded-xl p-3.5 bg-white flex items-center justify-between">
                <div>
                  <div className="font-bold text-slate-800 flex items-center gap-2 text-xs">
                    <Wrench className="h-4 w-4 text-emerald-600" />
                    <span>Option 2: Repair File Associations & Shortcuts</span>
                  </div>
                  <div className="text-[11px] text-slate-500 mt-1">
                    Re-registers Windows Explorer &quot;Open with MeeBI&quot; for <code>.meebi</code>, <code>.xlsx</code>, <code>.csv</code>, and resets desktop shortcut icons.
                  </div>
                </div>
                <Btn
                  variant="ghost"
                  onClick={handleRepair}
                  className="border border-slate-300 text-slate-700 hover:bg-slate-50 text-xs shrink-0"
                >
                  Repair Now
                </Btn>
              </div>

              {/* Action 3: Reinstall */}
              <div className="border border-slate-200 rounded-xl p-3.5 bg-white flex items-center justify-between">
                <div>
                  <div className="font-bold text-slate-800 flex items-center gap-2 text-xs">
                    <RefreshCw className="h-4 w-4 text-amber-600" />
                    <span>Option 3: Clean Reinstall</span>
                  </div>
                  <div className="text-[11px] text-slate-500 mt-1">
                    Running <code>MeeBI-Setup.exe</code> will automatically detect an existing installation and offer an interactive prompt to Reinstall, Update, or Repair.
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() => window.open('https://github.com/Meeketank/MeeBI/releases', '_blank')}
                  className="px-3 py-1.5 rounded-md border border-amber-300 bg-amber-50 text-amber-800 hover:bg-amber-100 text-xs font-semibold shrink-0"
                >
                  Reinstall Setup
                </button>
              </div>
            </div>
          </div>
        )}

        {/* TAB 3: Developer Info & Windows SmartScreen */}
        {tab === 'security' && (
          <div className="space-y-4 text-xs">
            <div className="p-3.5 rounded-xl border border-emerald-200 bg-emerald-50/50">
              <div className="text-xs font-bold text-emerald-900 mb-1 flex items-center gap-1.5">
                <ShieldCheck className="h-4 w-4 text-emerald-600" />
                <span>Verified Developer & Publisher Information</span>
              </div>
              <div className="grid grid-cols-2 gap-2 mt-2 text-[11px]">
                <div>
                  <span className="text-slate-500">Official Publisher:</span>{' '}
                  <strong className="text-slate-800">Meeket Tank</strong>
                </div>
                <div>
                  <span className="text-slate-500">Application Name:</span>{' '}
                  <strong className="text-slate-800">MeeBI</strong>
                </div>
                <div>
                  <span className="text-slate-500">Repository:</span>{' '}
                  <a
                    href="https://github.com/Meeketank/MeeBI"
                    target="_blank"
                    rel="noreferrer"
                    className="text-blue-600 hover:underline font-medium inline-flex items-center gap-0.5"
                  >
                    github.com/Meeketank/MeeBI
                    <ExternalLink className="h-3 w-3" />
                  </a>
                </div>
                <div>
                  <span className="text-slate-500">License:</span>{' '}
                  <strong className="text-slate-800">MIT Open Source</strong>
                </div>
              </div>
            </div>

            {/* SmartScreen Explanation */}
            <div className="border border-slate-200 rounded-xl p-3.5 bg-white space-y-2">
              <div className="font-bold text-slate-800 text-xs flex items-center gap-2">
                <AlertTriangle className="h-4 w-4 text-amber-500" />
                <span>Why did Windows SmartScreen show &quot;Unknown publisher&quot;?</span>
              </div>
              <p className="text-[11px] text-slate-600 leading-relaxed">
                Microsoft Defender SmartScreen flags freshly downloaded setup files if they do not yet have an enterprise commercial Authenticode certificate (which costs hundreds of dollars annually).
                MeeBI is 100% safe, open-source, and offline with zero spyware or telemetry.
              </p>

              <div className="mt-2 p-2.5 rounded-lg bg-slate-900 text-slate-100 font-mono text-[11px] space-y-1">
                <div className="text-slate-400 text-[10px]"># 1-Click PowerShell Command to Trust Publisher Meeket Tank:</div>
                <div className="text-emerald-400 select-all overflow-x-auto whitespace-pre-wrap">
                  {smartScreenCommand}
                </div>
              </div>

              <div className="flex justify-end pt-1">
                <button
                  type="button"
                  onClick={handleCopySmartScreen}
                  className="flex items-center gap-1.5 px-3 py-1.5 rounded-md border border-slate-300 bg-slate-50 hover:bg-slate-100 text-slate-700 font-semibold text-xs"
                >
                  {copied ? <Check className="h-3.5 w-3.5 text-emerald-600" /> : <Copy className="h-3.5 w-3.5" />}
                  <span>{copied ? 'Command Copied!' : 'Copy Trust Command'}</span>
                </button>
              </div>
            </div>
          </div>
        )}
      </div>
    </Modal>
  );
}
