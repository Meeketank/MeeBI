// Device encryption UI: the lock screen, the auto-lock timer, and the settings in Trust & security
// (turn on, change passcode, new recovery code, auto-lock, lock now, turn off). The crypto is in
// security/vault.ts and the storage in io/persist.ts.

import { useEffect, useRef, useState } from 'react';
import { Lock, Unlock, KeyRound, ShieldCheck, Copy, Download, Loader2 } from 'lucide-react';
import { Modal, Btn, TextInput, Select, Checkbox, cx } from '../common';
import { useStore } from '../../store/store';
import { useVault, passcodeStrength, VaultError } from '../../security/vault';
import { forgetFilePasswords } from '../../security/fileKeys';
import {
  vaultMeta, turnOnDeviceEncryption, unlockDevice, lockDevice, changeDevicePasscode, newDeviceRecoveryCode,
  setAutoLock, turnOffDeviceEncryption, onLockRequest,
} from '../../io/persist';
import { isDesktop } from '../../desktop';

const AUTO_LOCK = [
  { value: '0', label: 'Only when I lock it or close MeeBI' },
  { value: '5', label: 'After 5 minutes without use' },
  { value: '15', label: 'After 15 minutes without use' },
  { value: '30', label: 'After 30 minutes without use' },
  { value: '60', label: 'After 1 hour without use' },
  { value: '240', label: 'After 4 hours without use' },
];

const message = (e: unknown) => (e instanceof Error ? e.message : String(e));

export const isVaultOn = () => { const s = useVault.getState().status; return s === 'unlocked' || s === 'locked'; };

/** Save what is open, then forget the key (and every file password) in this tab, or in every tab. */
export async function lockNow(everywhere = false): Promise<void> {
  if (useVault.getState().status !== 'unlocked') return;
  // the latest edits are written (encrypted) before the key goes
  await useStore.getState().flushSave().catch(() => undefined);
  forgetFilePasswords();
  lockDevice(everywhere);
}

/** Mounted once: reads the setting, shows the lock screen, and runs the auto-lock timer. */
export function VaultGuard() {
  const status = useVault(v => v.status);
  const minutes = useVault(v => v.autoLockMin);
  useEffect(() => { void vaultMeta(); }, []);
  useEffect(() => onLockRequest(() => { void lockNow(); }), []);

  // auto-lock after a while without keys, clicks, touches or scrolling
  useEffect(() => {
    if (status !== 'unlocked' || !minutes) return;
    let last = Date.now();
    const seen = () => { last = Date.now(); };
    const evs = ['pointerdown', 'keydown', 'wheel', 'touchstart'] as const;
    evs.forEach(e => window.addEventListener(e, seen, { passive: true, capture: true }));
    const t = setInterval(() => { if (Date.now() - last > minutes * 60_000) void lockNow(); }, 15_000);
    return () => { clearInterval(t); evs.forEach(e => window.removeEventListener(e, seen, { capture: true })); };
  }, [status, minutes]);

  return status === 'locked' ? <LockScreen /> : null;
}

/** Covers the whole app until the passcode (or the recovery code) is given. */
function LockScreen() {
  const [mode, setMode] = useState<'passcode' | 'recovery' | 'reset'>('passcode');
  const [secret, setSecret] = useState('');
  const [code, setCode] = useState('');
  const [next, setNext] = useState('');
  const [again, setAgain] = useState('');
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);
  const fails = useRef(0);
  const [waitUntil, setWaitUntil] = useState(0);
  const [, tick] = useState(0);
  useEffect(() => { if (waitUntil <= Date.now()) return; const t = setInterval(() => tick(x => x + 1), 500); return () => clearInterval(t); }, [waitUntil]);
  const waitLeft = Math.max(0, Math.ceil((waitUntil - Date.now()) / 1000));

  const failed = (e: unknown) => {
    setError(message(e));
    if (e instanceof VaultError && e.reason === 'passcode') {
      fails.current++;
      // each wrong guess after the third waits longer (on top of the 600,000 key rounds)
      if (fails.current >= 3) setWaitUntil(Date.now() + Math.min(300, 2 ** (fails.current - 2)) * 1000);
    }
  };

  const submit = async () => {
    if (busy || waitLeft) return;
    setBusy(true); setError('');
    try {
      if (mode === 'passcode') await unlockDevice(secret, 'passcode');
      else if (mode === 'recovery') { setMode('reset'); setBusy(false); return; }
      else {
        if (!next || next !== again) { setError('The two passcodes don\'t match.'); setBusy(false); return; }
        // the recovery code proves who it is; the new passcode then unlocks as usual
        try { await changeDevicePasscode({ recoveryCode: code }, next); }
        catch (e) { setMode('recovery'); throw e; }
        await unlockDevice(next, 'passcode');
        useStore.getState().toast('New passcode set. Your recovery code still works.', 'success');
      }
      fails.current = 0;
    } catch (e) { failed(e); }
    setBusy(false);
  };

  const strength = passcodeStrength(next);
  const keys = (e: React.KeyboardEvent) => { e.stopPropagation(); if (e.key === 'Enter') void submit(); };

  return (
    <div role="dialog" aria-modal="true" aria-labelledby="vault-title" className="fixed inset-0 z-[1000] flex items-center justify-center bg-slate-900/95 p-4 backdrop-blur-sm">
      <form className="w-full max-w-sm space-y-3 rounded-2xl bg-white p-6 shadow-2xl" onSubmit={e => { e.preventDefault(); void submit(); }}>
        <div className="flex items-center gap-2">
          <span className="flex h-9 w-9 items-center justify-center rounded-full bg-blue-50"><Lock className="h-5 w-5 text-blue-600" aria-hidden /></span>
          <h2 id="vault-title" className="text-base font-bold text-slate-900">{mode === 'reset' ? 'Choose a new passcode' : 'MeeBI is locked'}</h2>
        </div>
        {mode === 'passcode' && <>
          <p className="text-sm text-slate-600">Your saved work on this {isDesktop() ? 'computer' : 'device'} is encrypted. Enter your passcode to open it.</p>
          <TextInput type="password" aria-label="Passcode" placeholder="Passcode" autoFocus autoComplete="current-password" value={secret} onChange={e => setSecret(e.target.value)} onKeyDown={keys} />
        </>}
        {mode === 'recovery' && <>
          <p className="text-sm text-slate-600">Enter the recovery code you saved when you turned on encryption. Dashes and capitals don&apos;t matter.</p>
          <TextInput aria-label="Recovery code" placeholder="XXXX-XXXX-XXXX-XXXX-XXXX-XXXX-XXXX-XXXX" autoFocus autoComplete="off" spellCheck={false} className="font-mono" value={code} onChange={e => setCode(e.target.value)} onKeyDown={keys} />
        </>}
        {mode === 'reset' && <>
          <p className="text-sm text-slate-600">Choose a new passcode. The recovery code is checked when you save it.</p>
          <TextInput type="password" aria-label="New passcode" placeholder="New passcode" autoFocus autoComplete="new-password" value={next} onChange={e => setNext(e.target.value)} onKeyDown={keys} />
          <TextInput type="password" aria-label="Type the new passcode again" placeholder="Type it again" autoComplete="new-password" value={again} onChange={e => setAgain(e.target.value)} onKeyDown={keys} />
          {next && <p className={cx('text-xs', strength.score < 2 ? 'text-amber-700' : 'text-emerald-700')}>{strength.hint}</p>}
        </>}
        {error && <p role="alert" className="text-xs text-red-600">{error}</p>}
        {waitLeft > 0 && <p className="text-xs text-slate-500">Too many wrong tries. Wait {waitLeft} s.</p>}
        <Btn type="submit" variant="primary" className="w-full" disabled={busy || !!waitLeft || (mode === 'passcode' ? !secret : mode === 'recovery' ? !code : !next || next !== again)}>
          {busy ? <Loader2 className="h-4 w-4 animate-spin" aria-hidden /> : <Unlock className="h-4 w-4" aria-hidden />}
          {mode === 'reset' ? 'Save new passcode' : busy ? 'Unlocking…' : 'Unlock'}
        </Btn>
        {mode === 'passcode' && <button type="button" className="w-full text-center text-xs text-blue-700 hover:underline" onClick={() => { setMode('recovery'); setError(''); }}>Forgot the passcode? Use the recovery code</button>}
        {mode === 'recovery' && <button type="button" className="w-full text-center text-xs text-blue-700 hover:underline" onClick={() => { setMode('passcode'); setError(''); }}>Back to the passcode</button>}
        <p className="text-[11px] leading-relaxed text-slate-400">Without the passcode or the recovery code, the saved work can&apos;t be read by anyone, MeeBI included. Files you saved elsewhere, and Google Drive copies, are not affected.</p>
      </form>
    </div>
  );
}

/** A new passcode, typed twice, with a strength hint. */
function NewPasscode({ title, intro, needCurrent, okLabel, onDone, onClose }: {
  title: string; intro: React.ReactNode; needCurrent?: boolean; okLabel: string;
  onDone: (next: string, current: string) => Promise<void>; onClose: () => void;
}) {
  const [cur, setCur] = useState('');
  const [p, setP] = useState('');
  const [again, setAgain] = useState('');
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);
  const s = passcodeStrength(p);
  const ok = !!p && p === again && (!needCurrent || !!cur) && p.length >= 6;
  const go = async () => {
    if (!ok || busy) return;
    setBusy(true); setError('');
    try { await onDone(p, cur); } catch (e) { setError(message(e)); setBusy(false); }
  };
  const keys = (e: React.KeyboardEvent) => { e.stopPropagation(); if (e.key === 'Enter') void go(); };
  return (
    <Modal title={title} onClose={onClose} width={440}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={!ok || busy} onClick={() => void go()}>{busy && <Loader2 className="h-4 w-4 animate-spin" aria-hidden />}{okLabel}</Btn></>}>
      <div className="space-y-2 text-sm text-slate-600">
        {intro}
        {needCurrent && <TextInput type="password" aria-label="Current passcode" placeholder="Current passcode" autoFocus autoComplete="current-password" value={cur} onChange={e => setCur(e.target.value)} onKeyDown={keys} />}
        <TextInput type="password" aria-label="New passcode" placeholder={needCurrent ? 'New passcode' : 'Passcode (6 or more characters)'} autoFocus={!needCurrent} autoComplete="new-password" value={p} onChange={e => setP(e.target.value)} onKeyDown={keys} />
        <TextInput type="password" aria-label="Type the passcode again" placeholder="Type it again" autoComplete="new-password" value={again} onChange={e => setAgain(e.target.value)} onKeyDown={keys} />
        {p && <div className="flex items-center gap-2">
          <div className="flex flex-1 gap-1" aria-hidden>{[0, 1, 2, 3].map(i => <span key={i} className={cx('h-1.5 flex-1 rounded-full', i <= s.score ? ['bg-red-500', 'bg-amber-500', 'bg-emerald-500', 'bg-emerald-600'][s.score] : 'bg-slate-200')} />)}</div>
          <span className={cx('text-xs', s.score < 2 ? 'text-amber-700' : 'text-emerald-700')}>{s.hint}</span>
        </div>}
        {again && p !== again && <p className="text-xs text-red-600">The two passcodes don&apos;t match.</p>}
        {error && <p role="alert" className="text-xs text-red-600">{error}</p>}
      </div>
    </Modal>
  );
}

/** Asks for the current passcode, then runs `run` with it. */
function CurrentPasscode({ title, intro, okLabel, danger, run, onClose }: { title: string; intro: React.ReactNode; okLabel: string; danger?: boolean; run: (p: string) => Promise<void>; onClose: () => void }) {
  const [p, setP] = useState('');
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);
  const go = async () => { if (!p || busy) return; setBusy(true); setError(''); try { await run(p); } catch (e) { setError(message(e)); setBusy(false); } };
  return (
    <Modal title={title} onClose={onClose} width={420}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant={danger ? 'danger' : 'primary'} disabled={!p || busy} onClick={() => void go()}>{busy && <Loader2 className="h-4 w-4 animate-spin" aria-hidden />}{okLabel}</Btn></>}>
      <div className="space-y-2 text-sm text-slate-600">
        {intro}
        <TextInput type="password" aria-label="Passcode" placeholder="Passcode" autoFocus autoComplete="current-password" value={p} onChange={e => setP(e.target.value)} onKeyDown={e => { e.stopPropagation(); if (e.key === 'Enter') void go(); }} />
        {error && <p role="alert" className="text-xs text-red-600">{error}</p>}
      </div>
    </Modal>
  );
}

/** Shows a recovery code once, with copy and download, and asks the person to confirm they kept it. */
function RecoveryCode({ code, onClose }: { code: string; onClose: () => void }) {
  const [kept, setKept] = useState(false);
  const [copied, setCopied] = useState(false);
  const download = () => {
    const text = `MeeBI recovery code\n\n${code}\n\nThis unlocks the work MeeBI saved on one device if the passcode is forgotten.\nKeep it somewhere safe and private (a password manager, or printed). Made ${new Date().toLocaleString()}.\n`;
    const url = URL.createObjectURL(new Blob([text], { type: 'text/plain' }));
    const a = document.createElement('a');
    a.href = url; a.download = 'meebi-recovery-code.txt'; a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  };
  return (
    <Modal title="Save your recovery code" onClose={() => { if (kept) onClose(); }} width={480}
      footer={<Btn variant="primary" disabled={!kept} onClick={onClose}>Done</Btn>}>
      <div className="space-y-3 text-sm text-slate-600">
        <p>If you forget the passcode, this code is the <strong>only</strong> way to open your saved work. MeeBI does not keep a copy and can&apos;t send it to you. It is shown once.</p>
        <div className="select-all rounded-lg border border-slate-300 bg-slate-50 p-3 text-center font-mono text-base font-semibold tracking-wider text-slate-900">{code}</div>
        <div className="flex flex-wrap gap-2">
          <Btn size="sm" onClick={() => { void navigator.clipboard?.writeText(code).then(() => setCopied(true)); }}><Copy className="h-3.5 w-3.5" />{copied ? 'Copied' : 'Copy'}</Btn>
          <Btn size="sm" onClick={download}><Download className="h-3.5 w-3.5" />Download as a text file</Btn>
        </div>
        <Checkbox checked={kept} onChange={setKept} label="I saved the recovery code somewhere safe" />
      </div>
    </Modal>
  );
}

type Dialog = null | 'on' | 'change' | 'recovery' | 'off' | { code: string };

/** The "Encryption of work saved on this device" part of Trust & security. */
export function DeviceEncryptionSection() {
  const status = useVault(v => v.status);
  const minutes = useVault(v => v.autoLockMin);
  const [dialog, setDialog] = useState<Dialog>(null);
  const [busy, setBusy] = useState('');
  const where = isDesktop() ? "this app's storage on this computer" : "this browser's storage on this device";
  const toast = useStore(s => s.toast);
  useEffect(() => { void vaultMeta(); }, []);
  const on = status === 'unlocked' || status === 'locked';

  return (
    <>
      {on ? (
        <>
          <p className="flex items-center gap-1.5 font-semibold text-emerald-700"><ShieldCheck className="h-4 w-4" aria-hidden />On: workbooks, their rows, version history and the recent list in {where} are encrypted.</p>
          <p>AES-256-GCM with a random data key; each saved record has its own nonce and is tied to its name, so a record changed outside MeeBI is refused. The data key is kept only wrapped by your passcode (PBKDF2-SHA-256, 600,000 rounds) and by your recovery code. While unlocked, the key lives only in this tab&apos;s memory and can&apos;t be copied out.</p>
          <label className="flex flex-wrap items-center gap-2">
            <span>Lock</span>
            <Select className="h-7 w-auto text-xs" value={String(minutes)} options={AUTO_LOCK} onChange={v => { void setAutoLock(Number(v)); }} />
          </label>
          <div className="flex flex-wrap gap-2 pt-1">
            <Btn size="sm" variant="primary" onClick={() => { void lockNow(true); }}><Lock className="h-3.5 w-3.5" />Lock now</Btn>
            <Btn size="sm" onClick={() => setDialog('change')}><KeyRound className="h-3.5 w-3.5" />Change passcode</Btn>
            <Btn size="sm" onClick={() => setDialog('recovery')}>New recovery code</Btn>
            <Btn size="sm" variant="ghost" onClick={() => setDialog('off')}>Turn off</Btn>
          </div>
        </>
      ) : (
        <>
          <p>Workbooks you open are saved automatically in {where}. That copy is <strong>not encrypted</strong> yet: anyone who can use this {isDesktop() ? 'computer account' : 'browser profile, or a browser extension with access to this site,'} can read it.</p>
          <p>Turn on device encryption to encrypt it with a passcode (AES-256-GCM). MeeBI then asks for the passcode when it opens, and locks itself after a while without use.</p>
          <div className="pt-1"><Btn size="sm" variant="primary" disabled={!!busy} onClick={() => setDialog('on')}>{busy ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Lock className="h-3.5 w-3.5" />}{busy || 'Turn on device encryption'}</Btn></div>
        </>
      )}
      <p className="text-slate-500">Browser storage is also <strong>not a backup</strong>: clearing site data, a full disk, or losing the device removes it. Keep backups somewhere else (Storage &amp; backups); a backup with a password is encrypted too.</p>

      {dialog === 'on' && (
        <NewPasscode title="Turn on device encryption" okLabel="Encrypt" onClose={() => setDialog(null)}
          intro={<p>Choose a passcode for MeeBI on this {isDesktop() ? 'computer' : 'device'}. Every workbook saved here is encrypted now, and MeeBI asks for the passcode each time it opens. Next you get a recovery code in case you forget it.</p>}
          onDone={async p => {
            setBusy('Encrypting…');
            try {
              const code = await turnOnDeviceEncryption(p, 15, stage => setBusy(`${stage}…`));
              setDialog({ code });
              toast('Device encryption is on. Everything saved on this device is encrypted.', 'success');
            } finally { setBusy(''); }
          }} />
      )}
      {dialog === 'change' && (
        <NewPasscode title="Change passcode" needCurrent okLabel="Change" onClose={() => setDialog(null)}
          intro={<p>Saved work is not re-encrypted: only the key that protects it changes. Your recovery code keeps working.</p>}
          onDone={async (next, cur) => { await changeDevicePasscode({ passcode: cur }, next); setDialog(null); toast('Passcode changed.', 'success'); }} />
      )}
      {dialog === 'recovery' && (
        <CurrentPasscode title="New recovery code" okLabel="Make a new code" onClose={() => setDialog(null)}
          intro={<p>The old recovery code stops working. Enter your passcode to continue.</p>}
          run={async p => { const code = await newDeviceRecoveryCode(p); setDialog({ code }); }} />
      )}
      {dialog === 'off' && (
        <CurrentPasscode title="Turn off device encryption" okLabel="Decrypt and turn off" danger onClose={() => setDialog(null)}
          intro={<p>Every workbook saved on this device is decrypted and stored in plain form again. Enter your passcode to continue.</p>}
          run={async p => { await turnOffDeviceEncryption(p); setDialog(null); toast('Device encryption is off. Saved work on this device is no longer encrypted.', 'info'); }} />
      )}
      {dialog && typeof dialog === 'object' && <RecoveryCode code={dialog.code} onClose={() => setDialog(null)} />}
    </>
  );
}
