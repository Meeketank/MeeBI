// The play axis: a chart that steps through the values of one field (each year, each month,
// each region) like Power BI's play axis, with play, pause and a slider to pick a frame.

import { useEffect, useMemo, useState, type ReactNode } from 'react';
import { Pause, Play } from 'lucide-react';
import { useStore } from '../../store/store';
import type { Visual, VisualFilter } from '../../engine/types';
import { runQuery } from '../../engine/query';
import { PLAY_TYPES, playFilter, playFrames, playQuery } from '../../engine/reportOps';
import { useBigVisualQuery } from './bigVisual';

const STEP_MS = 1200;

export function usePlayAxis(v: Visual, filters: VisualFilter[], accent: string, muted: string): { filter?: VisualFilter; bar: ReactNode } {
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const field = v.play && PLAY_TYPES.includes(v.type) ? v.play : undefined;
  const q = useMemo(() => (field ? playQuery(field, filters) : null), [field, filters]);
  const key = useMemo(() => (q ? `play:${JSON.stringify(q)}` : ''), [q]);
  const big = useBigVisualQuery(q, key);
  const frames = useMemo(() => (q ? playFrames(big.active ? big.res : runQuery(model, q)) : []), [q, big.active, big.res, model, gen]); // eslint-disable-line react-hooks/exhaustive-deps
  const [at, setAt] = useState(0);
  const [playing, setPlaying] = useState(false);
  const i = Math.min(at, Math.max(0, frames.length - 1));

  useEffect(() => {
    if (!playing || frames.length < 2) return;
    const t = window.setTimeout(() => {
      if (i + 1 >= frames.length) setPlaying(false);
      else setAt(i + 1);
    }, STEP_MS);
    return () => window.clearTimeout(t);
  }, [playing, i, frames.length]);

  if (!field || !frames.length) return { bar: null };
  const toggle = () => {
    if (playing) { setPlaying(false); return; }
    if (i + 1 >= frames.length) setAt(0); // play again from the start
    setPlaying(true);
  };
  const label = model.fieldLabel(field);
  const bar = (
    <div className="no-print flex shrink-0 items-center gap-2 px-3 pb-2" onMouseDown={e => e.stopPropagation()}>
      <button type="button" onClick={toggle} title={playing ? 'Pause' : `Play through each ${label.toLowerCase()}`} aria-label={playing ? 'Pause' : 'Play'}
        className="flex h-6 w-6 shrink-0 items-center justify-center rounded-full text-white" style={{ background: accent }}>
        {playing ? <Pause className="h-3 w-3" /> : <Play className="ml-0.5 h-3 w-3" />}
      </button>
      <input type="range" min={0} max={frames.length - 1} value={i} aria-label={label}
        onChange={e => { setPlaying(false); setAt(+e.target.value); }} className="h-1 min-w-0 flex-1" style={{ accentColor: accent }} />
      <span className="max-w-[40%] shrink-0 truncate text-[11px] font-medium tabular-nums" style={{ color: muted }} title={`${label}: ${frames[i].label}`}>{frames[i].label}</span>
    </div>
  );
  return { filter: playFilter(field, frames[i].key), bar };
}
