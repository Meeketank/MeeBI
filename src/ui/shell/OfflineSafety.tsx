// Keeping local work safe: crash recovery notes, saving when the page closes or is hidden,
// automatic daily backups, and the Backups panel (back up everything, restore, pick a folder).

import { useEffect, useState } from 'react';
import { AlertTriangle, Archive, CheckCircle2, FolderOpen, LifeBuoy, Lock, RotateCcw, Upload, X } from 'lucide-react';
import { useStore, hasUnsavedWork } from '../../store/store';
import { useUi } from '../../store/ui';
import { Btn, Checkbox, Modal, cx, dateStamp } from '../common';
import { markOpen, markClosed, pendingCrashes, dismissCrash, type OpenSession } from '../../io/recovery';
import { buildBackup, restoreBackup, describeRestore, backupFileName, BACKUP_EXT, encryptBackup, decryptBackup, isEncryptedBackup } from '../../io/backup';
import { askPassword } from '../ask';
import { loadAutoBackup, updateAutoBackup, autoBackupDue, runAutoBackup, pickBackupFolder, forgetBackupFolder, backupTarget, DAY_MS, type AutoBackupSettings } from '../../io/autoBackup';
import { storageInfo, keepStorage, loadLocal, type StorageInfo } from '../../io/persist';
import { startTabSync, resolveConflict } from '../../store/tabs';
import { downloadBlob } from '../../io/exporter';
import { pickFile } from './fileActions';

/** Mounted once: tracks the open workbook for crash recovery and runs automatic backups. */
export function OfflineSafety() {
  const started = useStore(s => s.started);
  const id = useStore(s => s.wb.id);
  const name = useStore(s => s.wb.name);

  useEffect(() => {
    if (started) markOpen(id, name); else markClosed();
  }, [started, id, name]);

  useEffect(() => {
    // the same workbook open in another tab: neither tab quietly overwrites the other's saves
    return startTabSync(() => (useStore.getState().started ? useStore.getState().wb.id : null), id => {
      const st = useStore.getState();
      st.toast(`"${st.wb.name}" was just saved from another tab. This tab has stopped saving it so neither overwrites the other.`, 'error', {
        label: 'Load the newer copy',
        run: () => {
          resolveConflict(id);
          void loadLocal(id).then(w => { if (w) useStore.getState().openWorkbook(w); }, (e: Error) => useStore.getState().toast(e.message, 'error'));
        },
      }, 60_000);
      st.toast('Or keep this tab\'s copy: it is saved over the other tab\'s (close the other tab first, or it stops saving too).', 'info', {
        label: 'Keep this tab\'s copy',
        run: () => { resolveConflict(id); void useStore.getState().flushSave({ overwrite: true }).catch(() => undefined); },
      }, 60_000);
    });
  }, []);

  useEffect(() => {
    // closing, reloading or switching away from the tab: write the last edit now, not in 700 ms
    const hide = () => { if (document.visibilityState === 'hidden') void useStore.getState().flushSave().catch(() => undefined); };
    const leave = () => { void useStore.getState().flushSave().catch(() => undefined); markClosed(); };
    // a big workbook can take longer to write than the browser waits after the tab closes:
    // while a save is still going, the browser asks "Leave site?" so the last edits are not lost
    const unload = (e: BeforeUnloadEvent) => {
      if (!hasUnsavedWork()) return;
      void useStore.getState().flushSave().catch(() => undefined);
      e.preventDefault();
      e.returnValue = '';
    };
    document.addEventListener('visibilitychange', hide);
    window.addEventListener('pagehide', leave);
    window.addEventListener('beforeunload', unload);
    return () => { document.removeEventListener('visibilitychange', hide); window.removeEventListener('pagehide', leave); window.removeEventListener('beforeunload', unload); };
  }, []);

  // Safari clears a site's saved data after 7 days without a visit, and a private window keeps nothing:
  // when the browser will not promise to keep MeeBI's storage, say so once, with a way to keep a copy
  useEffect(() => {
    if (!started) return;
    let gone = false;
    const t = setTimeout(async () => {
      const kept = await keepStorage().catch(() => false);
      const info = await storageInfo().catch(() => ({} as StorageInfo));
      if (gone || kept || info.persisted) return;
      try { if (sessionStorage.getItem('meebi.storageWarned')) return; sessionStorage.setItem('meebi.storageWarned', '1'); } catch { /* warn anyway */ }
      const privateLike = info.quota !== undefined && info.quota < 150_000_000;
      useStore.getState().toast(privateLike
        ? 'This looks like a private window: workbooks saved here are deleted when the window closes. Download a backup or save files to keep your work.'
        : 'This browser has not promised to keep MeeBI\'s saved work (Safari deletes it after 7 days without a visit, and clearing site data removes it). Keep a backup file, or add MeeBI to your home screen.', 'info', { label: 'Download backup', run: () => { void downloadBackup(); } }, 15_000);
    }, 5000);
    return () => { gone = true; clearTimeout(t); };
  }, [started]);

  useEffect(() => {
    let asked = false;
    const check = async () => {
      const s = loadAutoBackup();
      if (!autoBackupDue(s)) return;
      const target = backupTarget();
      const st = useStore.getState();
      if (target === 'reminder' || (!s.path && !s.folder)) {
        if (asked) return;
        asked = true;
        st.toast(`It has been ${s.lastAt ? 'a day' : 'a while'} since your last MeeBI backup.`, 'info', { label: 'Download backup', run: () => { void downloadBackup(); } }, 12_000);
        return;
      }
      // a backup made while the latest changes are unsaved would miss them: wait for the next check
      try { await st.flushSave(); } catch { return; }
      const r = await runAutoBackup(false);
      if (r.ok) return;
      if (r.reason === 'needs-permission' && !asked) {
        asked = true;
        // a browser only lets MeeBI write to the folder after a click
        st.toast(`Time for today's backup to ${s.folder}.`, 'info', { label: 'Back up now', run: () => { void runAutoBackup(true).then(report); } }, 15_000);
      } else if (r.reason === 'error' && !asked) {
        asked = true;
        st.toast(`The automatic backup to ${s.folder} failed: ${r.message}`, 'error', { label: 'Download backup', run: () => { void downloadBackup(); } });
      }
    };
    const first = setTimeout(() => { void check(); }, 15_000);
    const every = setInterval(() => { void check(); }, 30 * 60_000);
    return () => { clearTimeout(first); clearInterval(every); };
  }, []);

  return null;
}

function report(r: Awaited<ReturnType<typeof runAutoBackup>>) {
  const st = useStore.getState();
  if (r.ok) st.toast(`Backed up ${r.count} workbook${r.count === 1 ? '' : 's'} to ${r.file}.`, 'success');
  else if (r.reason === 'needs-permission') st.toast('MeeBI needs permission to write to the backup folder.', 'error');
  else if (r.reason === 'no-folder') st.toast('Pick a backup folder first.', 'info');
  else st.toast(`Backup failed: ${r.message}`, 'error');
}

/** Download a backup of every workbook on this device. `encrypt`: ask for a password and encrypt it. */
export async function downloadBackup(encrypt = false): Promise<void> {
  const st = useStore.getState();
  const ui = useUi.getState();
  let password: string | null = null;
  if (encrypt) {
    password = await askPassword('Encrypt the backup', 'Choose a password for this backup. It is needed to restore it, and MeeBI cannot recover it if it is lost.', { confirm: true, okLabel: 'Back up' });
    if (password === null) return;
  }
  try {
    if (st.started) await st.flushSave();
    ui.setLoading({ title: 'Backing up', done: 0, stage: 'Reading saved workbooks' });
    const { bytes: plain, count, skipped, outside } = await buildBackup((d, t) => ui.setLoading({ title: 'Backing up', done: d / Math.max(1, t), stage: `Workbook ${d} of ${t}` }));
    let bytes: Uint8Array = plain;
    if (password) { ui.setLoading({ title: 'Backing up', done: 0.95, stage: 'Encrypting' }); bytes = await encryptBackup(plain, password); }
    downloadBlob(new Blob([bytes.slice()], { type: password ? 'application/octet-stream' : 'application/zip' }), backupFileName());
    updateAutoBackup({ lastAt: Date.now() });
    st.toast(`Backed up ${count} workbook${count === 1 ? '' : 's'}.${skipped.length ? ` Couldn't read ${skipped.join(', ')}.` : ''}${outside.length ? ` Not in the backup: the full rows of ${outside.length} big table${outside.length === 1 ? '' : 's'} (${outside.slice(0, 2).join('; ')}${outside.length > 2 ? '; …' : ''}). Keep those files; the backup has their preview and edits.` : ''}`, skipped.length || outside.length ? 'info' : 'success', undefined, outside.length ? 15_000 : undefined);
  } catch (e) {
    st.toast(`Backup failed: ${(e as Error).message ?? e}`, 'error');
  } finally { ui.setLoading(null); }
}

/** Pick a backup file and restore it. Returns true when something was restored. */
export async function restoreFromFile(): Promise<boolean> {
  const f = await pickFile(`${BACKUP_EXT},.zip`);
  if (!f) return false;
  const st = useStore.getState();
  const ui = useUi.getState();
  try {
    if (st.started) await st.flushSave();
    ui.setLoading({ title: 'Restoring backup', done: 0, stage: 'Reading the backup' });
    let bytes = new Uint8Array(await f.arrayBuffer());
    if (isEncryptedBackup(bytes)) {
      for (let attempt = 0; ; attempt++) {
        ui.setLoading(null);
        const pw = await askPassword(attempt ? 'Wrong password' : 'Encrypted backup', attempt ? 'That password did not open the backup (or the file was changed). Try again.' : 'This backup is encrypted. Enter its password to restore it.', { okLabel: 'Restore' });
        if (pw === null) return false;
        ui.setLoading({ title: 'Restoring backup', done: 0, stage: 'Decrypting' });
        try { bytes = new Uint8Array(await decryptBackup(bytes, pw)); break; }
        catch (e) { if ((e as { reason?: string }).reason !== 'password' || attempt >= 2) throw e; }
      }
    }
    const res = await restoreBackup(bytes, st.started ? st.wb.id : undefined,
      (d, t) => ui.setLoading({ title: 'Restoring backup', done: d / Math.max(1, t), stage: `Workbook ${d} of ${t}` }));
    st.toast(describeRestore(res), res.failed.length ? 'info' : 'success', undefined, 9000);
    window.dispatchEvent(new CustomEvent('meebi:recent-changed'));
    return res.added + res.replaced + res.copied > 0;
  } catch (e) {
    st.toast(`Couldn't restore: ${(e as Error).message ?? e}`, 'error');
    return false;
  } finally { ui.setLoading(null); }
}

const size = (n?: number) => n === undefined ? '' : n < 1e6 ? `${Math.round(n / 1e3)} KB` : n < 1e9 ? `${(n / 1e6).toFixed(1)} MB` : `${(n / 1e9).toFixed(2)} GB`;

export function useStorageInfo(): StorageInfo {
  const [info, setInfo] = useState<StorageInfo>({});
  useEffect(() => { void storageInfo().then(setInfo); }, []);
  return info;
}

/** Backups and storage, shown in Settings and from the start screen. */
export function BackupPanel() {
  const [s, setS] = useState<AutoBackupSettings>(() => loadAutoBackup());
  const [busy, setBusy] = useState(false);
  const info = useStorageInfo();
  const target = backupTarget();
  const set = (patch: Partial<AutoBackupSettings>) => setS(updateAutoBackup(patch));
  const choose = async () => {
    try { const f = await pickBackupFolder(); if (f) setS(loadAutoBackup()); }
    catch (e) { useStore.getState().toast(`Couldn't use that folder: ${(e as Error).message ?? e}`, 'error'); }
  };
  const now = async () => {
    setBusy(true);
    try {
      if (useStore.getState().started) await useStore.getState().flushSave();
      report(await runAutoBackup(true));
    } finally { setBusy(false); setS(loadAutoBackup()); }
  };
  const overdue = s.lastAt === undefined || Date.now() - s.lastAt > 7 * DAY_MS;
  return (
    <div className="space-y-3 text-xs">
      <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5">
        <div className="mb-1 flex items-center justify-between font-bold text-slate-800">
          <span>Where your work is kept</span>
          {info.persisted !== undefined && (
            <span className={cx('rounded px-2 py-0.5 text-[11px] font-semibold', info.persisted ? 'bg-emerald-100 text-emerald-800' : 'bg-amber-100 text-amber-800')}>
              {info.persisted ? 'Kept even when the disk is low' : 'Can be cleared if the disk runs low'}
            </span>
          )}
        </div>
        <p className="leading-relaxed text-slate-600">
          Every change is saved automatically on this device{info.used !== undefined ? `, using ${size(info.used)}${info.quota ? ` of ${size(info.quota)} available` : ''}` : ''}. Nothing is uploaded.
          Clearing this browser&apos;s site data removes saved workbooks, so keep a backup somewhere else too.
        </p>
      </div>

      <div className="space-y-2 rounded-xl border border-slate-200 bg-white p-3.5">
        <div className="flex items-center justify-between">
          <div className="font-bold text-slate-800">Backups</div>
          <span className={cx('text-[11px]', overdue ? 'text-amber-700' : 'text-slate-500')}>
            {s.lastAt ? `Last backup ${dateStamp(s.lastAt)}` : 'No backup yet'}
          </span>
        </div>
        <p className="text-slate-500">One file with every workbook saved here, pinned workbooks and trained formulas. Each workbook inside is an ordinary .meebi file.</p>
        <div className="flex flex-wrap gap-2">
          <Btn variant="primary" onClick={() => { void downloadBackup().then(() => setS(loadAutoBackup())); }}><Archive className="h-4 w-4" />Back up everything</Btn>
          <Btn onClick={() => { void downloadBackup(true).then(() => setS(loadAutoBackup())); }} title="AES-256 encryption with a password you choose"><Lock className="h-4 w-4" />Back up with a password</Btn>
          <Btn onClick={() => { void restoreFromFile(); }}><Upload className="h-4 w-4" />Restore a backup</Btn>
        </div>
        <p className="text-[11px] text-slate-500">A backup with a password is encrypted (AES-256-GCM): without the password nobody can read it, MeeBI included, and a changed file is refused. Plain backups and daily folder backups are not encrypted.</p>
        <p className="text-[11px] text-slate-500">Restoring adds workbooks this device doesn&apos;t have and brings back older copies, but never overwrites work that is newer here.</p>
      </div>

      <div className="space-y-2 rounded-xl border border-slate-200 bg-white p-3.5">
        <Checkbox checked={s.enabled} onChange={enabled => set({ enabled })} label={<span className="font-bold text-slate-800">Back up automatically every day</span>} />
        {target === 'reminder' ? (
          <p className="text-slate-500">This browser can&apos;t write to a folder, so MeeBI reminds you once a day to download a backup. Chrome, Edge and the desktop app can save it to a folder by themselves.</p>
        ) : (
          <>
            <div className="flex flex-wrap items-center gap-2">
              <Btn onClick={() => { void choose(); }}><FolderOpen className="h-4 w-4" />{s.folder ? 'Change folder' : 'Choose backup folder'}</Btn>
              {s.folder && <span className="text-slate-700">Backing up to <strong>{s.path ?? s.folder}</strong></span>}
              {s.folder && <Btn variant="ghost" size="sm" onClick={() => { void forgetBackupFolder().then(() => setS(loadAutoBackup())); }}>Forget folder</Btn>}
            </div>
            <p className="text-slate-500">
              {target === 'desktop'
                ? 'One backup per weekday is kept in the folder, so there is always a week of history.'
                : `The newest ${s.keep} daily backups are kept in the folder; older MeeBI backups there are removed. The browser asks once per visit before writing.`}
              {' '}A folder on a USB drive or a synced folder such as OneDrive keeps a copy off this device.
            </p>
            {target === 'folder' && (
              <label className="flex items-center gap-2 text-slate-600">Keep
                <select className="rounded border border-slate-300 px-1 py-0.5" value={s.keep} onChange={e => set({ keep: Number(e.target.value) })}>
                  {[3, 7, 14, 30].map(n => <option key={n} value={n}>{n}</option>)}
                </select> daily backups
              </label>
            )}
            {s.folder && <Btn size="sm" disabled={busy} onClick={() => { void now(); }}><RotateCcw className={cx('h-3.5 w-3.5', busy && 'animate-spin')} />Back up to the folder now</Btn>}
            {s.lastError && <p className="flex items-center gap-1 text-red-600"><AlertTriangle className="h-3.5 w-3.5" />Last automatic backup failed: {s.lastError}</p>}
          </>
        )}
      </div>
    </div>
  );
}

export function BackupDialog({ onClose }: { onClose: () => void }) {
  return (
    <Modal title={<span className="flex items-center gap-2"><Archive className="h-5 w-5 text-blue-600" />Backups and storage</span>} onClose={onClose} width={620}
      footer={<Btn variant="primary" onClick={onClose}>Done</Btn>}>
      <BackupPanel />
    </Modal>
  );
}

/** Start screen: a workbook that was open when MeeBI stopped without closing. */
export function CrashNotice({ onRecover }: { onRecover: (id: string) => void }) {
  const [list, setList] = useState<OpenSession[]>(() => pendingCrashes());
  if (!list.length) return null;
  const x = list[0];
  const done = () => { dismissCrash(x.wbId); setList(pendingCrashes()); };
  return (
    <div role="alert" className="mb-6 flex flex-wrap items-center gap-3 rounded-xl border border-amber-300 bg-amber-50 px-4 py-3">
      <LifeBuoy className="h-5 w-5 shrink-0 text-amber-600" />
      <div className="min-w-0 flex-1">
        <div className="text-sm font-semibold text-slate-800">MeeBI closed unexpectedly while {x.name} was open</div>
        <div className="text-xs text-slate-600">Your work was autosaved as you went, up to {dateStamp(x.beat)}. Open it to carry on, or open Version history inside it for earlier snapshots.</div>
      </div>
      <div className="flex items-center gap-2">
        <button type="button" className="flex items-center gap-1 rounded-md bg-amber-600 px-3 py-1.5 text-sm font-medium text-white shadow-sm hover:bg-amber-700" onClick={() => { done(); onRecover(x.wbId); }}><CheckCircle2 className="h-4 w-4" />Recover</button>
        <button type="button" title="Dismiss" aria-label="Dismiss" className="rounded p-1.5 text-slate-500 hover:bg-amber-100" onClick={done}><X className="h-4 w-4" /></button>
      </div>
    </div>
  );
}
