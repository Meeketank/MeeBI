// Script visuals, as in Power BI: the visual's fields come in as a table called
// `dataset` and a Python script draws it with matplotlib. The picture is made in
// the background Python worker and shown as a PNG. R visuals need webR, which
// this build does not include, so they say so.

import { useEffect, useState } from 'react';
import { useTrust } from '../../security/trust';
import { Play } from 'lucide-react';
import { useStore } from '../../store/store';
import type { Visual, Value } from '../../engine/types';
import { formatValue } from '../../engine/format';
import { fingerprint } from '../../engine/pyCells';
import type { PyVisualData, PyVisualResult } from '../../python/core';
import { pythonDataset, type DatasetField } from '../../python/visual';
import { NO_MATPLOTLIB, R_UNAVAILABLE } from '../../python/messages';
import { useVisualQuery, visualQueryInput } from './visualData';
import { VisualSkeleton, TableVisual, type BodyProps } from './VisualBody';
import { useBox, Note } from './extraParts';
import { Btn, Field } from '../common';

export const PY_VISUAL_SAMPLE = `# The fields of this visual are in \`dataset\` (a pandas DataFrame,
# one row per distinct combination of the columns, as in Power BI).
import matplotlib.pyplot as plt

cols = list(dataset.columns) if hasattr(dataset, "columns") else list(dataset)
if len(cols) >= 2:
    plt.bar([str(x) for x in dataset[cols[0]]], dataset[cols[1]])
    plt.xticks(rotation=45, ha="right")
    plt.ylabel(cols[1])
else:
    plt.text(0.5, 0.5, "Add two fields", ha="center")
plt.tight_layout()
`;

export const R_VISUAL_SAMPLE = `# The fields of this visual are in \`dataset\` (a data.frame).
plot(dataset)
`;

/** Pictures already drawn, by script, data and size: a re-render never runs Python again. */
const drawn = new Map<string, PyVisualResult>();

export function ScriptVisual(props: BodyProps) {
  if (props.visual.type === 'rScript') return <Note warn text={R_UNAVAILABLE} />;
  return <PythonVisual {...props} />;
}

function PythonVisual({ visual: v, filters, showTable, cross, onCross }: BodyProps) {
  const model = useStore(s => s.model);
  const { res, pending } = useVisualQuery(v, filters);
  const [box, size] = useBox();
  const script = v.format.script ?? '';
  const q = visualQueryInput(model, v, filters);
  const fields: DatasetField[] = q ? [
    ...q.category.map(f => ({ name: model.fieldLabel({ ...f, agg: undefined }), type: f.dateLevel && f.dateLevel !== 'day' ? 'text' : model.columnType(f) ?? 'text', kind: 'key' as const })),
    ...q.values.map(f => ({ name: model.fieldLabel({ ...f, agg: undefined }), type: !f.measure && model.columnType(f) === 'date' && (f.agg === 'min' || f.agg === 'max') ? 'date' : 'number', kind: 'value' as const })),
  ] : [];
  const data: PyVisualData | null = res && !res.error ? pythonDataset(res, fields) : null;
  // sizes are rounded so a small resize doesn't draw again
  const w = Math.max(160, Math.round(size.w / 40) * 40), h = Math.max(120, Math.round(size.h / 40) * 40);
  const key = data && script.trim() ? fingerprint(JSON.stringify([script, data, w, h])) : '';
  const [out, setOut] = useState<{ key: string; r: PyVisualResult } | null>(() => (key && drawn.has(key) ? { key, r: drawn.get(key)! } : null));
  // a workbook from a file: its Python visuals wait until it is trusted
  const held = useTrust(t => t.restricted);
  const [running, setRunning] = useState(false);

  useEffect(() => {
    if (!key || !data || showTable || held) return;
    const have = drawn.get(key);
    if (have) { setOut({ key, r: have }); return; }
    let live = true;
    const t = setTimeout(() => {
      setRunning(true);
      void import('../../python/run').then(m => m.runPyVisual(script, data, { width: w, height: h })).catch(e => ({ ok: false, error: (e as Error).message, output: [] }) as PyVisualResult).then(r => {
        if (drawn.size > 50) drawn.clear();
        // a run that was stopped is not kept: it runs again next time
        if (r.ok || r.missing || !/Stopped|stopped unexpectedly/.test(r.error ?? '')) drawn.set(key, r);
        if (live) { setOut({ key, r }); setRunning(false); }
      });
    }, 250);
    return () => { live = false; clearTimeout(t); setRunning(false); };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [key, showTable, held]);

  const fmt = (x: Value) => (x === null ? '' : formatValue(x, '#,##0.##').text);
  const shown = out?.r;
  return (
    // the box is always there, so its size is known before the first picture
    <div ref={box} className="relative h-full w-full overflow-hidden">
      {(running || pending) && <div className="pointer-events-none absolute inset-x-0 top-0 z-10 h-0.5 overflow-hidden"><div className="mb-progress h-full w-1/3 bg-blue-500/70" /></div>}
      {res === undefined ? (
        <VisualSkeleton v={v} />
      ) : !res ? (
        <Note text="Add the columns and values the script needs to Values in the pane on the right. They come in as `dataset`." />
      ) : res.error ? (
        <Note warn text={res.error} />
      ) : showTable ? (
        <TableVisual v={{ ...v, type: 'table' }} res={res} fmt={fmt} labels={fields.map(f => f.name)} cross={cross} onCross={onCross} />
      ) : !script.trim() ? (
        <Note text="Write a Python script in the Format pane. It gets the fields as `dataset` and draws with matplotlib." />
      ) : held ? (
        <Note text="This Python visual runs once you trust the workbook (it came from a file). Use the bar at the top of the window." />
      ) : !shown ? (
        <Note text="Running Python…" />
      ) : shown.ok && shown.png ? (
        <img src={shown.png} alt={v.title ?? 'Python visual'} className="h-full w-full object-contain" draggable={false} />
      ) : shown.missing ? (
        <Note warn text={shown.missing === 'matplotlib' ? NO_MATPLOTLIB : shown.error ?? ''} />
      ) : (
        <div className="flex h-full flex-col items-center justify-center gap-1 px-4 text-center">
          <div className="text-xs font-medium text-amber-700">The Python script failed</div>
          <pre className="max-h-[70%] max-w-full overflow-auto whitespace-pre-wrap text-left font-mono text-[11px] text-slate-600">{shown.error}</pre>
        </div>
      )}
    </div>
  );
}

/** The script of a Python (or R) visual, in the Format pane. It runs when applied, not on every key. */
export function ScriptEditor({ v, fmtUpd }: { v: Visual; fmtUpd: (f: Partial<Visual['format']>, label?: string) => void }) {
  const [text, setText] = useState(v.format.script ?? '');
  useEffect(() => setText(v.format.script ?? ''), [v.id, v.format.script]);
  const r = v.type === 'rScript';
  const dirty = text !== (v.format.script ?? '');
  return (
    <div className="space-y-2">
      {r && <p className="rounded border border-amber-200 bg-amber-50 px-2 py-1 text-[11px] text-amber-900">{R_UNAVAILABLE}</p>}
      <Field label={r ? 'R script' : 'Python script'} hint={r ? undefined : 'The fields are in `dataset`. Draw with matplotlib; the figure is shown as a picture. Ctrl+Enter runs it.'}>
        <textarea value={text} spellCheck={false} rows={12} onChange={e => setText(e.target.value)}
          onKeyDown={e => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); fmtUpd({ script: text }, 'Script'); } }}
          className="w-full resize-y rounded-md border border-slate-300 bg-slate-50 p-2 font-mono text-[11px] leading-snug text-slate-800 focus:border-blue-500 focus:outline-none" />
      </Field>
      {!r && <Btn size="sm" variant={dirty ? 'primary' : 'secondary'} disabled={!dirty} onClick={() => fmtUpd({ script: text }, 'Script')}><Play className="h-3.5 w-3.5" />Run script</Btn>}
    </div>
  );
}
