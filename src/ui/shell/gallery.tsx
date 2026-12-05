// The sample gallery on the start screen: sales, people (HR), finance and inventory workbooks,
// made on this device. Samples other than Sales get a dashboard designed for their data when
// they open, the same way any file does.

import { BarChart3, Users, Landmark, Boxes, Puzzle } from 'lucide-react';
import { useState } from 'react';
import type { ReactNode } from 'react';
import { useStore } from '../../store/store';
import { SAMPLES, sampleOf, sampleKind, type SampleKind } from '../../io/samples';
import { TEMPLATES, TEMPLATE_GROUPS } from '../../engine/finance/templates';
import { ADDONS } from '../../engine/finance/addonRegistry';
import { useAddons, groupAvailable } from '../../store/addons';
import { PluginManager } from '../labs/PluginManager';
import { TEMPLATE_ICON } from '../finance/templateIcons';
import { startFromTemplate } from '../finance/actions';

const ICONS: Record<SampleKind, ReactNode> = {
  sales: <BarChart3 className="h-4 w-4" />,
  hr: <Users className="h-4 w-4" />,
  finance: <Landmark className="h-4 w-4" />,
  inventory: <Boxes className="h-4 w-4" />,
};

/** Open a sample workbook ("sales", "hr", "finance", "inventory"; close words work too). */
export async function openSampleKind(kind: string) {
  const wb = sampleOf(kind);
  const title = SAMPLES.find(s => s.kind === sampleKind(kind))!.title;
  useStore.getState().openWorkbook(wb, `${title} sample opened. It was made on this device, so change anything you like.`);
  if (wb.reports.length) return;
  const [{ recommendDashboards }, { applyPlan }] = await Promise.all([import('../../engine/recommend'), import('../report/Recommend')]);
  const plan = recommendDashboards(useStore.getState().wb, useStore.getState().model)[0];
  if (plan) applyPlan(plan, { navigate: false });
}

export function SampleGallery() {
  return (
    <section aria-labelledby="sample-gallery-title">
      <h2 id="sample-gallery-title" className="mb-3 mt-10 text-sm font-semibold uppercase tracking-wide text-slate-500">Sample workbooks</h2>
      <div className="grid gap-3 sm:grid-cols-2 lg:grid-cols-4">
        {SAMPLES.map(s => (
          <button key={s.kind} type="button" onClick={() => { void openSampleKind(s.kind); }} aria-label={`Open the ${s.title} sample`}
            className="flex flex-col items-start rounded-lg border border-slate-200 bg-white p-3 text-left transition-all hover:-translate-y-0.5 hover:border-blue-300 hover:shadow-sm focus:outline-none focus-visible:ring-2 focus-visible:ring-blue-500/50">
            <span className="mb-2 flex h-7 w-7 items-center justify-center rounded-md bg-blue-50 text-blue-600">{ICONS[s.kind]}</span>
            <span className="text-sm font-semibold text-slate-800">{s.title}</span>
            <span className="mt-0.5 text-xs text-slate-500">{s.desc}</span>
          </button>
        ))}
      </div>
    </section>
  );
}

/** Ready-made sheets for finance and the department add-ons this person installed, each opened as a new workbook. */
export function ToolkitGallery() {
  const installed = useAddons(a => a.installed);
  const [addons, setAddons] = useState(false);
  const groups = TEMPLATE_GROUPS.filter(g => groupAvailable(g.group, installed));
  return (
    <section aria-labelledby="toolkit-gallery-title">
      <h2 id="toolkit-gallery-title" className="mb-1 mt-10 text-sm font-semibold uppercase tracking-wide text-slate-500">Toolkits</h2>
      <p className="mb-3 text-xs text-slate-500">Live-formula sheets that start blank: fill in the blue cells and everything else works itself out. Add toolkits for other departments as add-ons; only what you install is loaded.</p>
      <div className="grid gap-3 sm:grid-cols-2 lg:grid-cols-4">
        {groups.map(g => (
          <div key={g.group} className="rounded-lg border border-slate-200 bg-white p-3">
            <div className="mb-2 text-xs font-semibold uppercase tracking-wide text-slate-500">{g.label}</div>
            <ul className="space-y-0.5">
              {TEMPLATES.filter(t => t.group === g.group).map(t => (
                <li key={t.kind}>
                  <button type="button" onClick={() => { try { startFromTemplate(t.kind); } catch { setAddons(true); } }} title={t.about} aria-label={`Start a ${t.title} workbook`}
                    className="flex w-full items-center gap-2 rounded-md px-1.5 py-1 text-left text-sm text-slate-700 [@media(pointer:coarse)]:min-h-[44px] hover:bg-blue-50 hover:text-blue-800 focus:outline-none focus-visible:ring-2 focus-visible:ring-blue-500/50">
                    <span className="shrink-0 text-blue-600">{TEMPLATE_ICON[t.kind]}</span>{t.name}
                  </button>
                </li>
              ))}
            </ul>
          </div>
        ))}
        <button type="button" onClick={() => setAddons(true)}
          className="flex min-h-[96px] flex-col items-center justify-center gap-1 rounded-lg border border-dashed border-slate-300 p-3 text-sm text-slate-600 hover:border-blue-400 hover:bg-blue-50 hover:text-blue-800 focus:outline-none focus-visible:ring-2 focus-visible:ring-blue-500/50">
          <Puzzle className="h-5 w-5 text-blue-600" />
          <span className="font-medium">Add departments in Plug-ins</span>
          <span className="text-xs text-slate-500">{installed.length ? `${installed.length} of ${ADDONS.length} installed` : 'Treasury, HR, sales, marketing, operations, projects'}</span>
        </button>
      </div>
      {addons && <PluginManager onClose={() => setAddons(false)} />}
    </section>
  );
}
