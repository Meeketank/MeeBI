// The sample gallery on the start screen: sales, people (HR), finance and inventory workbooks,
// made on this device. Samples other than Sales get a dashboard designed for their data when
// they open, the same way any file does.

import { BarChart3, Users, Landmark, Boxes } from 'lucide-react';
import type { ReactNode } from 'react';
import { useStore } from '../../store/store';
import { SAMPLES, sampleOf, sampleKind, type SampleKind } from '../../io/samples';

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
