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
    <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/40 px-4 backdrop-blur-[2px]" role="alertdialog" aria-busy="true" aria-label={loading.title}>
      <div className="w-full max-w-md rounded-2xl bg-white p-6 shadow-2xl border border-slate-100">
        <div className="flex items-center gap-3">
          <span className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-blue-600 text-white shadow-md shadow-blue-500/20"><FileSpreadsheet className="h-5 w-5" /></span>
          <div className="min-w-0 flex-1">
            <div className="truncate text-sm font-semibold text-slate-900">{loading.title}</div>
            <div className="truncate text-xs text-slate-500 mt-0.5">{loading.stage}</div>
          </div>
          <div className="flex items-center gap-2">
            <div className="h-4 w-4 animate-spin rounded-full border-2 border-blue-600 border-t-transparent shrink-0" />
            <div className="text-2xl font-bold tabular-nums text-blue-700" aria-live="polite">{pct}%</div>
          </div>
        </div>
        <div className="mt-4 h-2.5 overflow-hidden rounded-full bg-slate-100" role="progressbar" aria-valuemin={0} aria-valuemax={100} aria-valuenow={pct}>
          <div className="h-full rounded-full bg-blue-600 transition-[width] duration-300 ease-out" style={{ width: `${Math.max(2, pct)}%` }} />
        </div>
        <p className="mt-3 text-xs leading-5 text-slate-500">
          {secs >= 3 ? `${secs} seconds so far. ` : ''}{loading.note ?? 'Processing in the background. Please wait while data and visual elements are safely prepared.'}
        </p>
        {loading.cancel && (
          <div className="mt-4 flex justify-end">
            <button type="button" className="rounded-lg border border-slate-200 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50" onClick={loading.cancel}>Cancel</button>
          </div>
        )}
      </div>
    </div>
  );
}

export const nextFrame = () =>
  typeof requestAnimationFrame === 'function'
    ? new Promise<void>(r => requestAnimationFrame(() => setTimeout(r, 0)))
    : new Promise<void>(r => setTimeout(r, 0));


/** What the loading screen says under an export, so a slow file never looks like a freeze. */
const EXPORT_NOTE = 'MeeBI is still working, not frozen. Big workbooks and reports can take a minute; the file downloads by itself when it is ready.';

/**
 * Runs an export behind the loading screen. The screen is drawn before the work starts (the work
 * often holds the page for seconds: zipping a 50 MB model, drawing every chart), and `step` moves
 * it on and gives the page a frame to show the new stage. When a loading screen is already up
 * (an export started from inside other work), it is left for that work to close.
 */
export async function withLoading<T>(
  title: string,
  stage: string,
  work: (step: (done: number, stage: string) => Promise<void>) => Promise<T> | T,
  note: string = EXPORT_NOTE,
): Promise<T> {
  const ui = useUi.getState();
  const outer = !!ui.loading;
  if (!outer) ui.setLoading({ title, done: 0.05, stage, note });
  // two frames: the first lets React render the screen, the second lets the browser paint it
  await nextFrame();
  await nextFrame();
  const step = async (done: number, label: string) => {
    if (!outer) useUi.getState().setLoading({ done, stage: label });
    await nextFrame();
  };
  try {
    return await work(step);
  } finally {
    if (!outer) useUi.getState().setLoading(null);
  }
}
