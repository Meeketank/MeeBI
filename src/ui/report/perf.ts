// Performance analyzer and the report's View options (filters pane, mobile layout): state that is
// about looking at the report, not saved with it.

import { useEffect, useRef, useState } from 'react';
import { create } from 'zustand';
import type { Visual, VisualFilter } from '../../engine/types';
import { timeQuery, visualDaxQuery, type PerfEntry } from '../../engine/perfAnalyzer';
import { useStore } from '../../store/store';
import { visualQueryInput, VISUAL_LABEL } from './visualData';

interface ReportUi {
  /** the Filters pane (filters on this visual, on this page and on all pages) */
  filtersPane: boolean;
  /** the phone canvas is being edited */
  mobileEdit: boolean;
  /** the Performance analyzer pane */
  perfPane: boolean;
  recording: boolean;
  /** bumped by Refresh visuals: every visual on the page times its query and draws again */
  tick: number;
  entries: Record<string, PerfEntry>;
  set(p: Partial<Pick<ReportUi, 'filtersPane' | 'mobileEdit' | 'perfPane'>>): void;
  toggle(k: 'filtersPane' | 'mobileEdit' | 'perfPane'): void;
  startRecording(): void;
  stopRecording(): void;
  refresh(): void;
  clear(): void;
  put(e: PerfEntry): void;
}

export const useReportUi = create<ReportUi>((set, get) => ({
  filtersPane: false,
  mobileEdit: false,
  perfPane: false,
  recording: false,
  tick: 0,
  entries: {},
  set: p => set(p),
  toggle: k => set({ [k]: !get()[k] } as Partial<ReportUi>),
  startRecording: () => set(st => ({ recording: true, perfPane: true, tick: st.tick + 1 })),
  stopRecording: () => set({ recording: false }),
  refresh: () => set(st => ({ recording: true, entries: {}, tick: st.tick + 1 })),
  clear: () => set({ entries: {} }),
  put: e => set(st => ({ entries: { ...st.entries, [e.visualId]: e } })),
}));

/**
 * Times one visual while the analyzer records: its query (run again without the cache) and its
 * drawing (the visual is drawn from scratch, timed until the browser has painted it).
 * Returns a key to give the visual's body so it redraws on each refresh.
 */
export function usePerfProbe(v: Visual, shown: Visual, filters: VisualFilter[], title: string): number {
  const recording = useReportUi(s => s.recording);
  const tick = useReportUi(s => s.tick);
  const gen = useStore(s => s.gen);
  const [drawKey, setDrawKey] = useState(0);
  const pending = useRef<{ start: number; queryMs: number | null; query: string; rows?: number } | null>(null);
  // a refresh, or a change while recording (a slicer click, an edit): time the query, then redraw
  useEffect(() => {
    if (!recording) return;
    const model = useStore.getState().model;
    const q = visualQueryInput(model, shown, filters);
    const timed = q ? timeQuery(model, q) : null;
    pending.current = { start: performance.now(), queryMs: timed ? timed.ms : null, query: q ? visualDaxQuery(model, q, title) : '', rows: timed?.rows };
    setDrawKey(k => k + 1);
  }, [recording, tick, gen, shown, filters]); // eslint-disable-line react-hooks/exhaustive-deps
  // the redraw has been committed: wait for the paint, then record
  useEffect(() => {
    const p = pending.current;
    if (!p) return;
    pending.current = null;
    let raf = 0;
    const timer = window.setTimeout(() => {
      raf = requestAnimationFrame(() => {
        useReportUi.getState().put({ visualId: v.id, title: title || VISUAL_LABEL[v.type], type: VISUAL_LABEL[v.type], queryMs: p.queryMs, renderMs: performance.now() - p.start, query: p.query, rows: p.rows, at: Date.now() });
      });
    }, 0);
    return () => { clearTimeout(timer); cancelAnimationFrame(raf); };
  }, [drawKey]); // eslint-disable-line react-hooks/exhaustive-deps
  return drawKey;
}
