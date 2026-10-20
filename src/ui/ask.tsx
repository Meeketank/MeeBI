// Promise-based replacements for window.prompt / window.confirm, rendered as app modals.

import { useEffect, useState } from 'react';
import { create } from 'zustand';
import { Modal, Btn, TextInput } from './common';

interface Req { kind: 'text' | 'confirm'; title: string; message?: string; value?: string; danger?: boolean; okLabel?: string; resolve: (v: string | boolean | null) => void }
const useAsk = create<{ req: Req | null }>(() => ({ req: null }));

export function askText(title: string, value = '', message?: string): Promise<string | null> {
  return new Promise(resolve => useAsk.setState({ req: { kind: 'text', title, value, message, resolve: v => resolve(v as string | null) } }));
}

export function askConfirm(title: string, message?: string, opts: { danger?: boolean; okLabel?: string } = {}): Promise<boolean> {
  return new Promise(resolve => useAsk.setState({ req: { kind: 'confirm', title, message, danger: /^(delete|remove)/i.test(title), okLabel: /^(delete|remove)/i.test(title) ? title.split(' ')[0] : undefined, ...opts, resolve: v => resolve(!!v) } }));
}

export function AskHost() {
  const req = useAsk(s => s.req);
  const [val, setVal] = useState('');
  useEffect(() => setVal(req?.value ?? ''), [req]);
  if (!req) return null;
  const done = (v: string | boolean | null) => { useAsk.setState({ req: null }); req.resolve(v); requestAnimationFrame(() => window.dispatchEvent(new Event('meebi:focus-grid'))); };
  const ok = () => done(req.kind === 'text' ? val : true);
  return (
    <Modal title={req.title} onClose={() => done(req.kind === 'text' ? null : false)} width={420}
      footer={<><Btn onClick={() => done(req.kind === 'text' ? null : false)}>Cancel</Btn><Btn variant={req.danger ? 'danger' : 'primary'} onClick={ok}>{req.okLabel ?? 'OK'}</Btn></>}>
      {req.message && <p className="mb-3 text-sm text-slate-600">{req.message}</p>}
      {req.kind === 'text' && <TextInput autoFocus value={val} onChange={e => setVal(e.target.value)} onFocus={e => e.target.select()} onKeyDown={e => { e.stopPropagation(); if (e.key === 'Enter') ok(); }} />}
    </Modal>
  );
}
