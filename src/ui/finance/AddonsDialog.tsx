// Add-ons: install only the department toolkits you use. Each one adds its buttons (and, for the departments,
// the Departments tab) once installed; uninstalling takes them away and the app stops loading its code.

import { useEffect, useRef } from 'react';
import { Check, Download, Loader2, Trash2 } from 'lucide-react';
import { Modal, Btn, cx } from '../common';
import { ADDONS, type AddonId } from '../../engine/finance/addonRegistry';
import { TEMPLATES } from '../../engine/finance/templates';
import { TEMPLATE_ICON } from './templateIcons';
import { useAddons } from '../../store/addons';
import { useStore } from '../../store/store';

export function AddonsDialog({ onClose, focus }: { onClose: () => void; focus?: AddonId }) {
  const { installed, busy, error, install, uninstall } = useAddons();
  const focusRef = useRef<HTMLLIElement>(null);
  useEffect(() => { focusRef.current?.scrollIntoView({ block: 'nearest' }); }, []);
  const toast = (msg: string) => { try { useStore.getState().toast(msg, 'success'); } catch { /* start screen */ } };
  return (
    <Modal title="Department add-ons" onClose={onClose} width={640} footer={<Btn onClick={onClose}>Done</Btn>}>
      <p className="mb-3 text-sm text-slate-600">
        The financial models and analysis tools come with MeeBI. Add the toolkits your team uses: each one is downloaded only when you install it,
        and its buttons appear from then on. Uninstall one to take its buttons away; the app stops loading it.
      </p>
      {error && <p className="mb-3 rounded bg-red-50 px-3 py-2 text-sm text-red-700">{error}</p>}
      <ul className="space-y-2">
        {ADDONS.map(a => {
          const on = installed.includes(a.id);
          const tools = TEMPLATES.filter(t => t.group === a.group);
          return (
            <li key={a.id} ref={a.id === focus ? focusRef : undefined}
              className={cx('rounded-lg border p-3', a.id === focus && !on ? 'border-blue-300 bg-blue-50/50 ring-1 ring-blue-200' : 'border-slate-200 bg-white')}>
              <div className="flex items-start gap-3">
                <div className="min-w-0 flex-1">
                  <div className="flex flex-wrap items-center gap-2">
                    <span className="text-sm font-semibold text-slate-800">{a.name}</span>
                    <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[11px] text-slate-500">{a.tab === 'Finance' ? 'Finance tab' : 'Departments tab'}</span>
                    {on && <span className="inline-flex items-center gap-1 rounded bg-emerald-50 px-1.5 py-0.5 text-[11px] font-medium text-emerald-700"><Check className="h-3 w-3" />Installed</span>}
                  </div>
                  <p className="mt-1 text-xs text-slate-600">{a.about}</p>
                  <div className="mt-2 flex flex-wrap gap-1.5">
                    {tools.map(t => <span key={t.kind} className="inline-flex items-center gap-1 rounded-full border border-slate-200 px-2 py-0.5 text-[11px] text-slate-600"><span className="text-blue-600 [&_svg]:h-3 [&_svg]:w-3">{TEMPLATE_ICON[t.kind]}</span>{t.name}</span>)}
                  </div>
                </div>
                {on ? (
                  <Btn size="sm" aria-label={`Uninstall ${a.name}`} onClick={() => { uninstall(a.id); toast(`${a.name} uninstalled.`); }}><Trash2 className="h-3.5 w-3.5" />Uninstall</Btn>
                ) : (
                  <Btn size="sm" variant="primary" aria-label={`Install ${a.name}`} disabled={!!busy} onClick={async () => { if (await install(a.id)) toast(`${a.name} installed. Its tools are on the ${a.tab} tab.`); }}>
                    {busy === a.id ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Download className="h-3.5 w-3.5" />}Install
                  </Btn>
                )}
              </div>
            </li>
          );
        })}
      </ul>
    </Modal>
  );
}
