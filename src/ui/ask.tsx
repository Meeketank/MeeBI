// Promise-based replacements for window.prompt / window.confirm, rendered as app modals.

import { useEffect, useState } from 'react';
import { create } from 'zustand';
import { Modal, Btn, TextInput } from './common';

interface Req { kind: 'text' | 'confirm' | 'password'; confirm?: boolean; title: string; message?: string; value?: string; danger?: boolean; okLabel?: string; resolve: (v: string | boolean | null) => void }
const useAsk = create<{ req: Req | null }>(() => ({ req: null }));

export function askText(title: string, value = '', message?: string): Promise<string | null> {
  return new Promise(resolve => useAsk.setState({ req: { kind: 'text', title, value, message, resolve: v => resolve(v as string | null) } }));
}

export function askConfirm(title: string, message?: string, opts: { danger?: boolean; okLabel?: string } = {}): Promise<boolean> {
  return new Promise(resolve => useAsk.setState({ req: { kind: 'confirm', title, message, danger: /^(delete|remove)/i.test(title), okLabel: /^(delete|remove)/i.test(title) ? title.split(' ')[0] : undefined, ...opts, resolve: v => resolve(!!v) } }));
}

/**
 * Ask for a password (hidden as it is typed). `confirm`: ask twice, for a new password.
 * Resolves to null when cancelled.
 */
export function askPassword(title: string, message?: string, opts: { confirm?: boolean; okLabel?: string } = {}): Promise<string | null> {
  return new Promise(resolve => useAsk.setState({ req: { kind: 'password', title, message, value: '', confirm: opts.confirm, okLabel: opts.okLabel, resolve: v => resolve(v as string | null) } }));
}

export function AskHost() {
  const req = useAsk(s => s.req);
  const [val, setVal] = useState('');
  const [again, setAgain] = useState('');
  useEffect(() => { setVal(req?.value ?? ''); setAgain(''); }, [req]);
  if (!req) return null;
  const done = (v: string | boolean | null) => { useAsk.setState({ req: null }); req.resolve(v); requestAnimationFrame(() => window.dispatchEvent(new Event('meebi:focus-grid'))); };
  const typed = req.kind !== 'confirm';
  const mismatch = req.kind === 'password' && req.confirm && again !== val;
  const ok = () => { if (req.kind === 'password' && (!val || mismatch)) return; done(typed ? val : true); };
  return (
    <Modal title={req.title} onClose={() => done(typed ? null : false)} width={420}
      footer={<><Btn onClick={() => done(typed ? null : false)}>Cancel</Btn><Btn variant={req.danger ? 'danger' : 'primary'} disabled={req.kind === 'password' && (!val || !!mismatch)} onClick={ok}>{req.okLabel ?? 'OK'}</Btn></>}>
      {req.message && <p className="mb-3 text-sm text-slate-600">{req.message}</p>}
      {req.kind === 'text' && <TextInput autoFocus value={val} onChange={e => setVal(e.target.value)} onFocus={e => e.target.select()} onKeyDown={e => { e.stopPropagation(); if (e.key === 'Enter') ok(); }} />}
      {req.kind === 'password' && (
        <div className="space-y-2">
          <TextInput type="password" aria-label="Password" placeholder="Password" autoFocus autoComplete={req.confirm ? 'new-password' : 'current-password'} value={val} onChange={e => setVal(e.target.value)} onKeyDown={e => { e.stopPropagation(); if (e.key === 'Enter') ok(); }} />
          {req.confirm && <TextInput type="password" aria-label="Type the password again" placeholder="Type it again" autoComplete="new-password" value={again} onChange={e => setAgain(e.target.value)} onKeyDown={e => { e.stopPropagation(); if (e.key === 'Enter') ok(); }} />}
          {req.confirm && again && mismatch && <p className="text-xs text-red-600">The two passwords don&apos;t match.</p>}
        </div>
      )}
    </Modal>
  );
}
