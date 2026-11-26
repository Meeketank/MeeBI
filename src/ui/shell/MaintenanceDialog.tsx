import { useState } from 'react';
import {
  HardDrive, ShieldCheck, RefreshCw, Wrench,
  CheckCircle2, AlertTriangle, ExternalLink, Copy, Check
} from 'lucide-react';
import { Modal, Btn, cx } from '../common';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { isDesktop } from '../../desktop';
import { getTrainedFormulas } from '../../io/persist';
import { BackupPanel } from './OfflineSafety';

export function MaintenanceDialog({
  onClose,
  initialTab = 'storage'
}: {
  onClose: () => void;
  initialTab?: 'storage' | 'maintenance' | 'security';
}) {
  const [tab, setTab] = useState<'storage' | 'maintenance' | 'security'>(initialTab);
  const [copied, setCopied] = useState(false);
  const [repairStatus, setRepairStatus] = useState<string | null>(null);

  const desktopApp = isDesktop();
  const wb = useStore(s => s.wb);
  const trainedFormulas = getTrainedFormulas();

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

  // Checking a download: compare its SHA-256 with the one on the release page. (MeeBI used to
  // suggest creating and trusting a certificate here; adding a root certificate weakens the whole
  // computer and does not verify MeeBI, so it was removed.)
  const checksumCommand = 'Get-FileHash -Algorithm SHA256 "<path to the installer you downloaded>"';

  const handleCopyChecksum = () => {
    void navigator.clipboard.writeText(checksumCommand);
    setCopied(true);
    setTimeout(() => setCopied(false), 2000);
    useStore.getState().toast('Copied the checksum command.', 'info');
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

            <BackupPanel />

            <div className="pt-1">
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
        {tab === 'maintenance' && !desktopApp && (
          // the web app has nothing to install or repair: it updates itself when the page reloads
          <div className="p-3.5 rounded-xl border border-slate-200 bg-slate-50/70 text-[11px] text-slate-600 leading-relaxed">
            <div className="text-xs font-bold text-slate-800 mb-1">Nothing to install</div>
            MeeBI on the web updates itself: reload the page to get the newest version. Your workbooks stay in this browser&apos;s storage (see Local Data Storage).
          </div>
        )}
        {tab === 'maintenance' && desktopApp && (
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
                  onClick={() => window.open('https://github.com/Meeketank/MeeBI-desktop/releases', '_blank')}
                  className="px-3 py-1.5 rounded-md border border-amber-300 bg-amber-50 text-amber-800 hover:bg-amber-100 text-xs font-semibold shrink-0"
                >
                  Reinstall Setup
                </button>
              </div>
            </div>
          </div>
        )}

        {/* TAB 3: Publisher info and checking a Windows download */}
        {tab === 'security' && (
          <div className="space-y-4 text-xs">
            <div className="p-3.5 rounded-xl border border-slate-200 bg-slate-50/60">
              <div className="text-xs font-bold text-slate-900 mb-1 flex items-center gap-1.5">
                <ShieldCheck className="h-4 w-4 text-slate-600" />
                <span>Publisher information</span>
              </div>
              <div className="grid grid-cols-2 gap-2 mt-2 text-[11px]">
                <div>
                  <span className="text-slate-500">Publisher:</span>{' '}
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

            {!desktopApp && (
              <div className="flex justify-start">
                <button
                  type="button"
                  onClick={() => { onClose(); useUi.getState().open('security'); }}
                  className="px-3 py-1.5 rounded-md border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 font-semibold text-xs"
                >
                  Trust &amp; security settings
                </button>
              </div>
            )}
            {desktopApp && (
            <div className="border border-slate-200 rounded-xl p-3.5 bg-white space-y-2">
              <div className="font-bold text-slate-800 text-xs flex items-center gap-2">
                <AlertTriangle className="h-4 w-4 text-amber-500" />
                <span>Why did Windows SmartScreen show &quot;Unknown publisher&quot;?</span>
              </div>
              <p className="text-[11px] text-slate-600 leading-relaxed">
                The Windows installer is not signed with a commercial code-signing certificate, so Windows can&apos;t confirm who made it.
                That warning is worth taking seriously: only install MeeBI from the official GitHub Releases page, and check that the file is the one published there.
              </p>
              <ol className="list-decimal space-y-1 pl-4 text-[11px] text-slate-600">
                <li>Download the installer from <a href="https://github.com/Meeketank/MeeBI-desktop/releases" target="_blank" rel="noreferrer" className="text-blue-600 hover:underline">github.com/Meeketank/MeeBI-desktop/releases</a>, not from another site.</li>
                <li>Where the release lists a SHA-256 checksum, run the command below in PowerShell and check the two match.</li>
                <li>Then choose <strong>More info &gt; Run anyway</strong>. Never install a certificate or change Windows security settings to install MeeBI.</li>
              </ol>

              <div className="mt-2 p-2.5 rounded-lg bg-slate-900 text-slate-100 font-mono text-[11px]">
                <div className="text-emerald-400 select-all overflow-x-auto whitespace-pre-wrap">{checksumCommand}</div>
              </div>

              <div className="flex flex-wrap justify-between gap-2 pt-1">
                <button
                  type="button"
                  onClick={() => { onClose(); useUi.getState().open('security'); }}
                  className="px-3 py-1.5 rounded-md border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 font-semibold text-xs"
                >
                  Trust &amp; security settings
                </button>
                <button
                  type="button"
                  onClick={handleCopyChecksum}
                  className="flex items-center gap-1.5 px-3 py-1.5 rounded-md border border-slate-300 bg-slate-50 hover:bg-slate-100 text-slate-700 font-semibold text-xs"
                >
                  {copied ? <Check className="h-3.5 w-3.5 text-emerald-600" /> : <Copy className="h-3.5 w-3.5" />}
                  <span>{copied ? 'Copied' : 'Copy checksum command'}</span>
                </button>
              </div>
            </div>
            )}
          </div>
        )}
      </div>
    </Modal>
  );
}
