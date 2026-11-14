// Plug-ins: install a JavaScript file that adds worksheet functions, MeeLabs models and report
// visuals; switch each one on or off, or remove it.

import { useRef, useState } from 'react';
import { Download, FileCode, Puzzle, Store, Trash2, Upload } from 'lucide-react';
import { Btn, Modal, TextArea } from '../common';
import { askConfirm } from '../ask';
import { usePlugins } from '../../store/plugins';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { SAMPLE_PLUGIN, GALLERY_PLUGINS, labIdOf } from '../../engine/plugins';
import { download } from '../tools/output';
import { runCommand } from './pluginCommands';
import { DepartmentPlugins } from '../finance/AddonsDialog';
import type { AddonId } from '../../engine/finance/addonRegistry';

const TRUST = 'A plug-in runs on this page with the same access as MeeBI itself, like a macro: it can read and change your open workbook. Install only plug-ins from someone you trust.';

export function PluginManager({ onClose, focus }: { onClose: () => void; focus?: AddonId }) {
  const { list, specs, install, setEnabled, remove } = usePlugins();
  const [code, setCode] = useState('');
  const [msg, setMsg] = useState<{ ok: boolean; text: string } | null>(null);
  const file = useRef<HTMLInputElement>(null);

  const doInstall = async (text: string) => {
    if (!text.trim()) return;
    if (!(await askConfirm('Install this plug-in?', TRUST, { okLabel: 'Install' }))) return;
    const r = install(text);
    if (!r.ok) { setMsg({ ok: false, text: r.error }); return; }
    const s = r.spec;
    const parts = [s.functions?.length && `${s.functions.length} function${s.functions.length === 1 ? '' : 's'}`, s.labs?.length && `${s.labs.length} MeeLabs model${s.labs.length === 1 ? '' : 's'}`, s.visuals?.length && `${s.visuals.length} report visual${s.visuals.length === 1 ? '' : 's'}`, s.commands?.length && `${s.commands.length} command${s.commands.length === 1 ? '' : 's'} (also in the command palette)`].filter(Boolean);
    setMsg({ ok: true, text: `Installed ${s.name}: ${parts.join(', ')}.` });
    setCode('');
    useStore.getState().toast(`Plug-in installed: ${s.name}`, 'info');
  };

  return (
    <Modal title={<span className="inline-flex items-center gap-2"><Puzzle className="h-4 w-4 text-violet-600" />Plug-ins</span>} onClose={onClose} width={760}
      footer={<Btn onClick={onClose}>Close</Btn>}>
      <div className="space-y-4 text-sm">
        <p className="text-slate-600 dark:text-slate-300">Plug-ins add your own worksheet functions, MeeLabs models, report visuals and commands that work on the selection. A plug-in is one JavaScript file that calls <code className="rounded bg-slate-100 px-1 dark:bg-slate-800">meebi.plugin({'{ ... }'})</code>. They are kept in this browser and work in every workbook.</p>

        <section>
          <h3 className="mb-2 text-xs font-semibold uppercase tracking-wide text-slate-500">Installed</h3>
          {!list.length ? <div className="rounded-md border border-dashed border-slate-300 p-3 text-slate-500 dark:border-slate-700">No plug-ins yet. Install a file below, or try the sample.</div> : (
            <ul className="divide-y divide-slate-200 rounded-md border border-slate-200 dark:divide-slate-700 dark:border-slate-700">
              {list.map(p => {
                const s = specs[p.id];
                return (
                  <li key={p.id} className="flex items-start gap-3 p-3">
                    <input type="checkbox" className="mt-1" checked={p.enabled} onChange={e => setEnabled(p.id, e.target.checked)} aria-label={`Switch ${p.name} on or off`} />
                    <div className="min-w-0 flex-1">
                      <div className="font-medium">{p.name}{p.version ? <span className="ml-1 text-xs text-slate-500">v{p.version}</span> : null}{s?.author ? <span className="ml-2 text-xs text-slate-500">by {s.author}</span> : null}</div>
                      {s?.description && <div className="text-xs text-slate-500">{s.description}</div>}
                      {p.error && <div className="text-xs text-amber-700">Switched off: {p.error}</div>}
                      {s && (
                        <div className="mt-1 flex flex-wrap gap-1 text-[11px]">
                          {(s.functions ?? []).map(f => <span key={f.name} className="rounded bg-blue-50 px-1.5 py-0.5 font-mono text-blue-700 dark:bg-blue-950 dark:text-blue-300" title={f.description}>={f.name.toUpperCase()}({(f.args ?? []).join(', ')})</span>)}
                          {(s.labs ?? []).map(l => <button key={l.id} className="rounded bg-violet-50 px-1.5 py-0.5 text-violet-700 hover:underline dark:bg-violet-950 dark:text-violet-300" onClick={() => useUi.getState().open('meeLabs', { lab: labIdOf(p.id, l.id) })}>{l.name}</button>)}
                          {(s.visuals ?? []).map(v => <span key={v.id} className="rounded bg-emerald-50 px-1.5 py-0.5 text-emerald-700 dark:bg-emerald-950 dark:text-emerald-300" title="In the report's visual gallery under Plug-ins">{v.name}</span>)}
                          {p.enabled && (s.commands ?? []).map(c => <button key={c.id} className="rounded bg-amber-50 px-1.5 py-0.5 text-amber-800 hover:underline dark:bg-amber-950 dark:text-amber-300" title={`${c.description ?? 'Run this command'} (works on the open sheet and selection; also in the command palette)`} onClick={() => { if (runCommand(`${p.id}/${c.id}`)) onClose(); }}>▶ {c.name}</button>)}
                        </div>
                      )}
                    </div>
                    <Btn size="sm" variant="ghost" title="Save the plug-in file" onClick={() => download(`${p.id}.meebi.js`, p.code, 'text/javascript')}><Download className="h-3.5 w-3.5" /></Btn>
                    <Btn size="sm" variant="ghost" title="Remove" onClick={async () => { if (await askConfirm(`Remove ${p.name}?`, 'Formulas that use its functions will show #NAME? until it is installed again.', { danger: true, okLabel: 'Remove' })) remove(p.id); }}><Trash2 className="h-3.5 w-3.5" /></Btn>
                  </li>
                );
              })}
            </ul>
          )}
        </section>

        <DepartmentPlugins focus={focus} />

        <section>
          <h3 className="mb-2 flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wide text-slate-500"><Store className="h-3.5 w-3.5" />Gallery</h3>
          <p className="mb-2 text-xs text-slate-500">Ready-made plug-ins from MeeBI, installed with one click. Written the same way as one you'd write yourself: open "Show the sample" below to see the code.</p>
          <ul className="divide-y divide-slate-200 rounded-md border border-slate-200 dark:divide-slate-700 dark:border-slate-700">
            {GALLERY_PLUGINS.map(g => {
              const already = list.some(p => p.id === g.id);
              return (
                <li key={g.id} className="flex items-center gap-3 p-3">
                  <div className="min-w-0 flex-1">
                    <div className="font-medium">{g.name}</div>
                    <div className="text-xs text-slate-500">{g.description}</div>
                  </div>
                  {already
                    ? <span className="text-xs font-medium text-emerald-700 dark:text-emerald-400">Installed</span>
                    : <Btn size="sm" onClick={() => void doInstall(g.code)}>Install</Btn>}
                </li>
              );
            })}
          </ul>
        </section>

        <section>
          <h3 className="mb-2 text-xs font-semibold uppercase tracking-wide text-slate-500">Install</h3>
          <div className="mb-2 flex flex-wrap gap-2">
            <Btn onClick={() => file.current?.click()}><Upload className="h-3.5 w-3.5" />From a file…</Btn>
            <Btn onClick={() => setCode(SAMPLE_PLUGIN)}><FileCode className="h-3.5 w-3.5" />Show the sample</Btn>
            <Btn variant="ghost" onClick={() => download('sample.meebi.js', SAMPLE_PLUGIN, 'text/javascript')}><Download className="h-3.5 w-3.5" />Save the sample</Btn>
            <input ref={file} type="file" accept=".js,.mjs,.txt,text/javascript" className="hidden" onChange={async e => { const f = e.target.files?.[0]; e.target.value = ''; if (f) await doInstall(await f.text()); }} />
          </div>
          <TextArea rows={10} value={code} onChange={e => setCode(e.target.value)} placeholder="Or paste plug-in code here" className="font-mono text-xs" spellCheck={false} />
          <div className="mt-2 flex items-center gap-2">
            <Btn variant="primary" disabled={!code.trim()} onClick={() => void doInstall(code)}>Install</Btn>
            {msg && <span className={msg.ok ? 'text-emerald-700' : 'text-amber-700'}>{msg.text}</span>}
          </div>
          <p className="mt-2 text-xs text-slate-500">{TRUST} Plug-in loops stop after 5 seconds, and plug-in visuals are drawn in a sandbox where no script runs.</p>
        </section>
      </div>
    </Modal>
  );
}
