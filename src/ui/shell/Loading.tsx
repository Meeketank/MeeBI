// The loading screen: while a big file is read (or a saved workbook is put back
// together) the whole window shows what is happening and how far along it is,
// instead of looking frozen.

import { useEffect, useState } from 'react';
import { FileSpreadsheet } from 'lucide-react';
import { useUi } from '../../store/ui';

export function LoadingScreen() {
  const loading = useUi(s => s.loading);
  const [, tick] = useState(0);
  useEffect(() => {
    if (!loading) return;
    const t = setInterval(() => tick(x => x + 1), 500);
    return () => clearInterval(t);
  }, [loading]);
  if (!loading) return null;
  const pct = Math.round(loading.done * 100);
  const secs = Math.max(0, Math.round((Date.now() - loading.startedAt) / 1000));
  return (
    <div className="fixed inset-0 z-[200] flex items-center justify-center bg-slate-900/40 px-4 backdrop-blur-[2px]" role="alertdialog" aria-busy="true" aria-label={loading.title}>
      <div className="w-full max-w-md rounded-2xl bg-white p-6 shadow-2xl">
        <div className="flex items-center gap-3">
          <span className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-blue-600 text-white"><FileSpreadsheet className="h-5 w-5" /></span>
          <div className="min-w-0 flex-1">
            <div className="truncate text-sm font-semibold text-slate-900">{loading.title}</div>
            <div className="truncate text-xs text-slate-500">{loading.stage}</div>
          </div>
          <div className="text-2xl font-bold tabular-nums text-blue-700" aria-live="polite">{pct}%</div>
        </div>
        <div className="mt-4 h-2.5 overflow-hidden rounded-full bg-slate-100" role="progressbar" aria-valuemin={0} aria-valuemax={100} aria-valuenow={pct}>
          <div className="h-full rounded-full bg-blue-600 transition-[width] duration-300 ease-out" style={{ width: `${Math.max(2, pct)}%` }} />
        </div>
        <p className="mt-3 text-xs leading-5 text-slate-500">
          {secs >= 3 ? `${secs} seconds so far. ` : ''}{loading.note ?? 'The file is read in the background, so this page stays responsive. Once it is open it is kept in this browser, and reopening it later is much quicker.'}
        </p>
      </div>
    </div>
  );
}

export const nextFrame = () =>
  typeof requestAnimationFrame === 'function'
    ? new Promise<void>(r => requestAnimationFrame(() => setTimeout(r, 0)))
    : new Promise<void>(r => setTimeout(r, 0));

