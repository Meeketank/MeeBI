// Departments in the Plug-ins panel: "HR Department", "Marketing Department"… Each is downloaded only when
// installed; installing one adds its own ribbon tab (HR, Marketing…) with its ready-made sheets, and
// uninstalling takes the tab away and the app stops loading its code. Treasury adds a group to Finance.

import { useEffect, useRef } from 'react';
import { Check, Download, Loader2, Trash2, Building2, RotateCw } from 'lucide-react';
import { Btn, cx } from '../common';
import { ADDONS, type AddonId } from '../../engine/finance/addonRegistry';
import { TEMPLATES } from '../../engine/finance/templates';
import { TEMPLATE_ICON } from './templateIcons';
import { useAddons } from '../../store/addons';
import { useStore } from '../../store/store';

/** Save the open workbook, then load the newest version of the app (it reopens the add-ons installed). */
async function reloadApp() {
  // a save that fails says so and keeps the page as it is, so nothing is lost
  try { if (useStore.getState().started) await useStore.getState().flushSave(); } catch { return; }
  location.reload();
}

export function DepartmentPlugins({ focus }: { focus?: AddonId }) {
  const { installed, busy, error, install, uninstall, reloadNeeded } = useAddons();
  const focusRef = useRef<HTMLLIElement>(null);
  useEffect(() => { focusRef.current?.scrollIntoView({ block: 'nearest' }); }, []);
  const toast = (msg: string) => { try { useStore.getState().toast(msg, 'success'); } catch { /* start screen */ } };
  return (
    <section>
      <h3 className="mb-2 flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wide text-slate-500"><Building2 className="h-3.5 w-3.5" />Departments</h3>
      <p className="mb-2 text-xs text-slate-500">Install the departments your team uses. Each one adds its own tab to the ribbon (HR, Sales, Marketing…) with ready-made, live-formula sheets; uninstall it to take the tab away.</p>
      {error && (
        <div className="mb-2 flex flex-wrap items-center gap-2 rounded bg-red-50 px-3 py-2 text-sm text-red-700 dark:bg-red-950/50 dark:text-red-300">
          <span className="min-w-0 flex-1">{error}</span>
          {reloadNeeded && <Btn onClick={() => { void reloadApp(); }}><RotateCw className="h-3.5 w-3.5" />Reload MeeBI</Btn>}
        </div>
      )}
      <ul className="divide-y divide-slate-200 rounded-md border border-slate-200 dark:divide-slate-700 dark:border-slate-700">
        {ADDONS.map(a => {
          const on = installed.includes(a.id);
          const tools = TEMPLATES.filter(t => t.group === a.group);
          return (
            <li key={a.id} ref={a.id === focus ? focusRef : undefined}
              className={cx('flex items-start gap-3 p-3', a.id === focus && !on && 'bg-blue-50/60 ring-1 ring-inset ring-blue-200 dark:bg-blue-950/40')}>
              <div className="min-w-0 flex-1">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="font-medium">{a.plugin}</span>
                  <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[11px] text-slate-500 dark:bg-slate-800">{a.tabLabel ? `Adds the ${a.tabLabel} tab` : 'Adds to the Finance tab'}</span>
                  {on && <span className="inline-flex items-center gap-1 rounded bg-emerald-50 px-1.5 py-0.5 text-[11px] font-medium text-emerald-700 dark:bg-emerald-950 dark:text-emerald-300"><Check className="h-3 w-3" />Installed</span>}
                </div>
                <div className="mt-0.5 text-xs text-slate-500">{a.about}</div>
                <div className="mt-1.5 flex flex-wrap gap-1">
                  {tools.map(t => <span key={t.kind} className="inline-flex items-center gap-1 rounded-full border border-slate-200 px-2 py-0.5 text-[11px] text-slate-600 dark:border-slate-700 dark:text-slate-300"><span className="text-blue-600 [&_svg]:h-3 [&_svg]:w-3">{TEMPLATE_ICON[t.kind]}</span>{t.name}</span>)}
                </div>
              </div>
              {on ? (
                <Btn size="sm" aria-label={`Uninstall ${a.plugin}`} onClick={() => { uninstall(a.id); toast(`${a.plugin} uninstalled.`); }}><Trash2 className="h-3.5 w-3.5" />Uninstall</Btn>
              ) : (
                <Btn size="sm" aria-label={`Install ${a.plugin}`} disabled={!!busy} onClick={async () => { if (await install(a.id)) toast(`${a.plugin} installed. ${a.tabLabel ? `Its tools are on the new ${a.tabLabel} tab.` : 'Its tools are on the Finance tab.'}`); }}>
                  {busy === a.id ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Download className="h-3.5 w-3.5" />}Install
                </Btn>
              )}
            </li>
          );
        })}
      </ul>
    </section>
  );
}
