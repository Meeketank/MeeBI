import { useMemo, useState } from 'react';
import { Download, FileOutput, GitCompareArrows, Play, Plus, Trash2 } from 'lucide-react';
import { Btn, Checkbox, Select, TextInput, cx } from '../common';
import { useStore } from '../../store/store';
import { describePick, itemsFrom, reconcileLists, reconcileRecords, type ListResult, type Pick, type RecordResult } from '../../engine/tools/reconcile';
import type { Cell, DataSet } from '../../engine/tools/tableData';
import { AddSources, MiniTable, resolve, SheetSelect, SourceChips, Stat, ToolHead, useSources, type Chosen } from './shared';
import { download, sendSheets } from './output';

type Mode = 'lists' | 'records';
type Kind = Pick['kind'];

interface Side { chosen: Chosen; kind: Kind; column: string; columns: string[]; row: number }

const KINDS: { value: Kind; label: string }[] = [
  { value: 'column', label: 'One column' },
  { value: 'columns', label: 'Several columns joined (First + Last name)' },
  { value: 'row', label: 'One row' },
  { value: 'sheet', label: 'Every row of the sheet (whole rows)' },
  { value: 'cells', label: 'Every cell of the sheet' },
];

/** The column to use when none was picked: the first one that holds words (names) rather than numbers. */
function defaultColumn(ds: DataSet | null): string {
  if (!ds) return '';
  const text = ds.headers.find((_, c) => { const v = ds.rows.map(r => r[c]).filter(x => x !== null && String(x).trim() !== ''); return v.length > 0 && v.filter(x => typeof x === 'string' && !/^[-+]?[\d,.]+$/.test(x.trim())).length >= v.length * 0.6; });
  return text ?? ds.headers[0] ?? '';
}

const pickOf = (s: Side, ds: DataSet | null): Pick => (s.kind === 'column' ? { kind: 'column', column: s.column || defaultColumn(ds) } : s.kind === 'columns' ? { kind: 'columns', columns: s.columns } : s.kind === 'row' ? { kind: 'row', row: s.row } : { kind: s.kind });

function SideEditor({ title, side, onChange, sources, tone, mode, onRemove }: { title: string; side: Side; onChange: (s: Side) => void; sources: ReturnType<typeof useSources>['sources']; tone: string; mode: Mode; onRemove?: () => void }) {
  const ds = resolve(sources, side.chosen);
  const headers = ds?.headers ?? [];
  return (
    <div className={cx('rounded-xl border p-3', tone)}>
      <div className="mb-2 flex items-center justify-between"><div className="text-sm font-semibold text-slate-800">{title}</div>{onRemove && <button type="button" aria-label={`Remove ${title}`} onClick={onRemove} className="rounded p-1 text-slate-400 hover:bg-white hover:text-red-600"><Trash2 className="h-4 w-4" /></button>}</div>
      <SheetSelect sources={sources} value={side.chosen} onChange={c => onChange({ ...side, chosen: c, column: '', columns: [] })} label="From" />
      {ds && (
        <div className="mt-2 space-y-2">
          {mode === 'lists' && (
            <>
              <div className="flex flex-wrap items-center gap-2">
                <span className="text-xs font-medium text-slate-600">Compare</span>
                <Select className="min-w-[14rem]" value={side.kind} onChange={v => onChange({ ...side, kind: v as Kind })} options={KINDS} aria-label={`${title}: what to compare`} />
              </div>
              {side.kind === 'column' && (
                <div className="flex items-center gap-2"><span className="text-xs font-medium text-slate-600">Column</span>
                  <Select className="min-w-[12rem]" value={side.column || defaultColumn(ds)} onChange={v => onChange({ ...side, column: v })} options={headers.map((h, i) => ({ value: h, label: `${h} (${String.fromCharCode(65 + (i % 26))})` }))} aria-label={`${title}: column`} /></div>
              )}
              {side.kind === 'columns' && (
                <div className="flex flex-wrap gap-x-3 gap-y-1">{headers.map(h => <Checkbox key={h} checked={side.columns.includes(h)} onChange={on => onChange({ ...side, columns: on ? [...side.columns, h] : side.columns.filter(x => x !== h) })} label={<span className="text-xs">{h}</span>} />)}</div>
              )}
              {side.kind === 'row' && (
                <div className="flex items-center gap-2"><span className="text-xs font-medium text-slate-600">Row number</span><TextInput className="w-20" type="number" min={1} value={side.row} onChange={e => onChange({ ...side, row: Math.max(1, +e.target.value || 1) })} aria-label={`${title}: row number`} /><span className="text-[11px] text-slate-500">row 1 is the heading row</span></div>
              )}
            </>
          )}
          {mode === 'records' && (
            <div className="flex items-center gap-2"><span className="text-xs font-medium text-slate-600">Key column</span>
              <Select className="min-w-[12rem]" value={side.column || defaultColumn(ds)} onChange={v => onChange({ ...side, column: v })} options={headers.map(h => ({ value: h, label: h }))} aria-label={`${title}: key column`} /></div>
          )}
          <div className="text-[11px] text-slate-500">{ds.rows.length} rows · {headers.length} columns: {headers.slice(0, 6).join(', ')}{headers.length > 6 ? ' …' : ''}</div>
        </div>
      )}
    </div>
  );
}

interface Outcome {
  label: string;
  a: string; b: string;
  lists?: ListResult;
  records?: RecordResult;
  mode: Mode; sequence: boolean;
}

const mk = (src: string, sheet = 0): Side => ({ chosen: { source: src, sheet }, kind: 'column', column: '', columns: [], row: 1 });

export function ReconcileTool() {
  const { sources, started, busy, error, addFiles, addText, remove, refreshWorkbook } = useSources();
  const [mode, setMode] = useState<Mode>('lists');
  const [sequence, setSequence] = useState(false);
  const [ignoreCase, setIgnoreCase] = useState(true);
  const [loose, setLoose] = useState(true);
  const [tolerance, setTolerance] = useState('0');
  const [a, setA] = useState<Side | null>(null);
  const [bs, setBs] = useState<Side[]>([]);
  const [out, setOut] = useState<Outcome[] | null>(null);
  const [tab, setTab] = useState<Record<number, string>>({});
  const first = sources[0]?.id ?? '';
  const sideA = a ?? mk(first);
  const sideBs = bs.length ? bs : sources.length ? [mk(sources[Math.min(1, sources.length - 1)].id, sources.length === 1 && (sources[0].sheets.length > 1) ? 1 : 0)] : [];
  const ready = sources.length > 0 && resolve(sources, sideA.chosen) && sideBs.length > 0;

  const run = () => {
    const A = resolve(sources, sideA.chosen);
    if (!A) return;
    const o = { caseSensitive: !ignoreCase, ignorePunctuation: loose, trim: true };
    const res: Outcome[] = [];
    for (const sb of sideBs) {
      const B = resolve(sources, sb.chosen);
      if (!B) continue;
      const nameA = `${sources.find(s => s.id === sideA.chosen.source)?.name ?? ''}${A.name ? ` › ${A.name}` : ''}`;
      const nameB = `${sources.find(s => s.id === sb.chosen.source)?.name ?? ''}${B.name ? ` › ${B.name}` : ''}`;
      if (mode === 'lists') {
        const ia = itemsFrom(A, pickOf(sideA, A), A.name), ib = itemsFrom(B, pickOf(sb, B), B.name);
        const lists = reconcileLists(ia.items, ib.items, { ...o, sequence });
        lists.blanksA = ia.blanks; lists.blanksB = ib.blanks;
        res.push({ label: `${describePick(pickOf(sideA, A))} of ${nameA}  vs  ${describePick(pickOf(sb, B))} of ${nameB}`, a: nameA, b: nameB, lists, mode, sequence });
      } else {
        const ka = sideA.column || defaultColumn(A), kb = sb.column || defaultColumn(B);
        const pairs = A.headers.filter(h => h !== ka).map(h => ({ a: h, b: B.headers.find(x => x.toLowerCase() === h.toLowerCase()) ?? '' })).filter(p => p.b && p.b !== kb);
        res.push({ label: `${nameA} (key ${ka})  vs  ${nameB} (key ${kb})`, a: nameA, b: nameB, records: reconcileRecords(A, B, ka, kb, pairs, { ...o, tolerance: +tolerance || 0 }), mode, sequence });
      }
    }
    setOut(res);
    setTab({});
  };

  const sheetsFor = (r: Outcome, i: number): { ds: DataSet; table?: boolean }[] => {
    const sets: { ds: DataSet; table?: boolean }[] = [];
    const sfx = sideBs.length > 1 ? ` ${i + 1}` : '';
    if (r.lists) {
      const l = r.lists;
      sets.push({ ds: { name: `Summary${sfx}`, headers: ['Check', 'Count'], rows: [['Compared', r.label], ['Matched', l.matched], [`Missing in ${r.b}`, l.missingInB.length], [`Missing in ${r.a}`, l.missingInA.length], ['Duplicates in first list', l.duplicatesA.length], ['Duplicates in second list', l.duplicatesB.length], ...(r.sequence ? [['Out of order', l.outOfOrder.length] as Cell[]] : []), ['Order checked', l.orderNotChecked ? `No: ${l.orderNotChecked}` : r.sequence ? 'Yes (with sequence)' : 'No (without sequence)']] } });
      sets.push({ ds: { name: `Missing in B${sfx}`, headers: ['Position', 'Value', 'Found at'], rows: l.missingInB.map(x => [x.pos, x.value, x.at ?? '']) } });
      sets.push({ ds: { name: `Missing in A${sfx}`, headers: ['Position', 'Value', 'Found at'], rows: l.missingInA.map(x => [x.pos, x.value, x.at ?? '']) } });
      if (l.duplicatesA.length || l.duplicatesB.length) sets.push({ ds: { name: `Duplicates${sfx}`, headers: ['List', 'Value', 'Times', 'Positions'], rows: [...l.duplicatesA.map(d => ['A', d.value, d.count, d.positions.join(', ')] as Cell[]), ...l.duplicatesB.map(d => ['B', d.value, d.count, d.positions.join(', ')] as Cell[])] } });
      if (r.sequence) sets.push({ ds: { name: `Out of order${sfx}`, headers: ['Value', 'Position in A', 'Position in B'], rows: l.outOfOrder.map(x => [x.value, x.posA, x.posB]) } });
    } else if (r.records) {
      const x = r.records;
      sets.push({ ds: { name: `Summary${sfx}`, headers: ['Check', 'Count'], rows: [['Compared', r.label], ['Matched by key', x.matched], ['Only in first', x.missingInB.length], ['Only in second', x.missingInA.length], ['Matched but different', x.mismatched.length], ['Duplicate keys', x.duplicatesA.length + x.duplicatesB.length]] } });
      sets.push({ ds: { name: `Only in A${sfx}`, headers: ['Key', 'Row'], rows: x.missingInB.map(m => [m.key, m.row]) } });
      sets.push({ ds: { name: `Only in B${sfx}`, headers: ['Key', 'Row'], rows: x.missingInA.map(m => [m.key, m.row]) } });
      sets.push({ ds: { name: `Different values${sfx}`, headers: ['Key', 'Row in A', 'Row in B', 'Column', 'Value in A', 'Value in B'], rows: x.mismatched.flatMap(m => m.changes.map(c => [m.key, m.rowA, m.rowB, c.column, c.a, c.b] as Cell[])) } });
    }
    return sets;
  };
  const allSheets = () => (out ?? []).flatMap((r, i) => sheetsFor(r, i));
  const csv = () => allSheets().map(s => `# ${s.ds.name}\n${[s.ds.headers, ...s.ds.rows].map(r => r.map(c => { const t = c === null ? '' : String(c); return /[",\n]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t; }).join(',')).join('\n')}`).join('\n\n');
  const toast = (m: string) => useStore.getState().toast(m, 'success');

  const body = useMemo(() => null, []);
  void body;

  return (
    <div>
      <ToolHead title="Reconciliation" text="Upload two or more files, pick what to compare in each (a column, several columns, a row, or a whole sheet), and see what is missing, repeated or different." />
      <div className="space-y-3">
        <AddSources onFiles={async f => { await addFiles(f); }} onText={addText} busy={busy} label="Upload files" />
        {error && <div className="rounded-md bg-red-50 px-3 py-2 text-xs text-red-700">{error}</div>}
        {started && !sources.some(s => s.id === 'this-workbook') && <Btn size="sm" onClick={refreshWorkbook}>Use this workbook's sheets</Btn>}
        {sources.length > 0 && <SourceChips sources={sources} onRemove={id => { remove(id); setA(null); setBs([]); }} />}

        {sources.length > 0 && (
          <>
            <div className="flex flex-wrap items-center gap-3 rounded-lg bg-slate-50 px-3 py-2 text-xs">
              <span className="font-semibold text-slate-700">Compare by</span>
              <label className="flex items-center gap-1"><input type="radio" name="rmode" checked={mode === 'lists'} onChange={() => setMode('lists')} />Lists of items (names, IDs, numbers)</label>
              <label className="flex items-center gap-1"><input type="radio" name="rmode" checked={mode === 'records'} onChange={() => setMode('records')} />Records (match rows by a key, then compare the other columns)</label>
            </div>
            <div className="grid gap-3 lg:grid-cols-2">
              <SideEditor title="First (A)" side={sideA} onChange={setA} sources={sources} tone="border-blue-200 bg-blue-50/40" mode={mode} />
              <div className="space-y-3">
                {sideBs.map((sb, i) => (
                  <SideEditor key={i} title={sideBs.length > 1 ? `Compare against (B${i + 1})` : 'Compare against (B)'} side={sb} mode={mode} sources={sources} tone="border-violet-200 bg-violet-50/40"
                    onChange={s => setBs(sideBs.map((x, j) => (j === i ? s : x)))} onRemove={sideBs.length > 1 ? () => setBs(sideBs.filter((_, j) => j !== i)) : undefined} />
                ))}
                <Btn size="sm" onClick={() => setBs([...sideBs, mk(first, 0)])}><Plus className="h-3.5 w-3.5" />Add another to compare against</Btn>
              </div>
            </div>
            <div className="flex flex-wrap items-center gap-x-5 gap-y-2 rounded-lg border border-slate-200 px-3 py-2 text-xs">
              {mode === 'lists' && (
                <div className="flex flex-wrap items-center gap-3" role="radiogroup" aria-label="Order">
                  <span className="font-semibold text-slate-700">Order</span>
                  <label className="flex items-center gap-1"><input type="radio" name="seq" checked={!sequence} onChange={() => setSequence(false)} />Without sequence: is each item there at all?</label>
                  <label className="flex items-center gap-1"><input type="radio" name="seq" checked={sequence} onChange={() => setSequence(true)} />With sequence: same items in the same order</label>
                </div>
              )}
              <Checkbox checked={ignoreCase} onChange={setIgnoreCase} label="Ignore capital letters" />
              <Checkbox checked={loose} onChange={setLoose} label="Ignore spaces and punctuation (S. Shah = S Shah)" />
              {mode === 'records' && <label className="flex items-center gap-1">Numbers may differ by <TextInput className="w-16" value={tolerance} onChange={e => setTolerance(e.target.value)} aria-label="Tolerance" /></label>}
              <Btn variant="primary" className="ml-auto" disabled={!ready} onClick={run}><Play className="h-4 w-4" />Find differences</Btn>
            </div>
          </>
        )}

        {out && out.map((r, i) => {
          const l = r.lists, x = r.records;
          const keys = l ? ['missingB', 'missingA', 'dups', ...(r.sequence ? ['order'] : [])] : ['onlyA', 'onlyB', 'diff', 'dups'];
          const cur = tab[i] ?? keys[0];
          const clean = l ? !l.missingInA.length && !l.missingInB.length && !l.outOfOrder.length : !!x && !x.missingInA.length && !x.missingInB.length && !x.mismatched.length;
          return (
            <div key={i} className="rounded-xl border border-slate-200 p-3">
              <div className="mb-2 flex items-start gap-2 text-sm font-semibold text-slate-800"><GitCompareArrows className="mt-0.5 h-4 w-4 shrink-0 text-blue-600" /><span className="break-words">{r.label}</span></div>
              {l?.orderNotChecked && <div className="mb-2 rounded-md bg-amber-50 px-3 py-2 text-xs font-medium text-amber-800" role="note">{l.orderNotChecked}</div>}
              {clean && <div className="mb-2 rounded-md bg-emerald-50 px-3 py-2 text-xs font-medium text-emerald-800">Everything matches{r.sequence && !l?.orderNotChecked ? ', in the same order' : ''}.</div>}
              {l && (
                <div className="mb-3 grid grid-cols-2 gap-2 sm:grid-cols-3 lg:grid-cols-6">
                  <Stat label={`In A / in B`} value={`${l.totalA} / ${l.totalB}`} />
                  <Stat label="Matched" value={l.matched} tone="green" />
                  <Stat label="Missing in B" value={l.missingInB.length} tone={l.missingInB.length ? 'red' : 'slate'} />
                  <Stat label="Missing in A" value={l.missingInA.length} tone={l.missingInA.length ? 'red' : 'slate'} />
                  <Stat label="Duplicates" value={l.duplicatesA.length + l.duplicatesB.length} tone={l.duplicatesA.length + l.duplicatesB.length ? 'amber' : 'slate'} />
                  {r.sequence && <Stat label="Out of order" value={l.outOfOrder.length} tone={l.outOfOrder.length ? 'amber' : 'slate'} />}
                </div>
              )}
              {x && (
                <div className="mb-3 grid grid-cols-2 gap-2 sm:grid-cols-5">
                  <Stat label="Matched by key" value={x.matched} tone="green" />
                  <Stat label="Only in A" value={x.missingInB.length} tone={x.missingInB.length ? 'red' : 'slate'} />
                  <Stat label="Only in B" value={x.missingInA.length} tone={x.missingInA.length ? 'red' : 'slate'} />
                  <Stat label="Different values" value={x.mismatched.length} tone={x.mismatched.length ? 'amber' : 'slate'} />
                  <Stat label="Repeated keys" value={x.duplicatesA.length + x.duplicatesB.length} tone={x.duplicatesA.length + x.duplicatesB.length ? 'amber' : 'slate'} />
                </div>
              )}
              <div className="mb-2 flex flex-wrap gap-1" role="tablist">
                {keys.map(k => {
                  const lab = { missingB: `Missing in B${l ? ` (${l.missingInB.length})` : ''}`, missingA: `Missing in A${l ? ` (${l.missingInA.length})` : ''}`, dups: 'Duplicates', order: `Out of order${l ? ` (${l.outOfOrder.length})` : ''}`, onlyA: 'Only in A', onlyB: 'Only in B', diff: 'Different values' }[k];
                  return <button key={k} role="tab" aria-selected={cur === k} type="button" onClick={() => setTab({ ...tab, [i]: k })} className={cx('rounded-md px-2.5 py-1 text-xs font-medium', cur === k ? 'bg-blue-600 text-white' : 'bg-slate-100 text-slate-700 hover:bg-slate-200')}>{lab}</button>;
                })}
              </div>
              {l && cur === 'missingB' && <MiniTable headers={['#', 'In A but not in B', 'Found at']} rows={l.missingInB.map(m => [m.pos, m.value, m.at])} max={50} />}
              {l && cur === 'missingA' && <MiniTable headers={['#', 'In B but not in A', 'Found at']} rows={l.missingInA.map(m => [m.pos, m.value, m.at])} max={50} />}
              {l && cur === 'dups' && <MiniTable headers={['List', 'Value', 'Times', 'Positions']} rows={[...l.duplicatesA.map(d => ['A', d.value, d.count, d.positions.join(', ')]), ...l.duplicatesB.map(d => ['B', d.value, d.count, d.positions.join(', ')])]} max={50} />}
              {l && cur === 'order' && <MiniTable headers={['Value', 'Position in A', 'Position in B']} rows={l.outOfOrder.map(m => [m.value, m.posA, m.posB])} max={50} />}
              {x && cur === 'onlyA' && <MiniTable headers={['Key', 'Row in A']} rows={x.missingInB.map(m => [m.key, m.row])} max={50} />}
              {x && cur === 'onlyB' && <MiniTable headers={['Key', 'Row in B']} rows={x.missingInA.map(m => [m.key, m.row])} max={50} />}
              {x && cur === 'diff' && <MiniTable headers={['Key', 'Column', 'Value in A', 'Value in B']} rows={x.mismatched.flatMap(m => m.changes.map(c => [m.key, c.column, c.a, c.b]))} max={100} />}
              {x && cur === 'dups' && <MiniTable headers={['Side', 'Key', 'Rows']} rows={[...x.duplicatesA.map(d => ['A', d.key, d.rows.join(', ')]), ...x.duplicatesB.map(d => ['B', d.key, d.rows.join(', ')])]} max={50} />}
              {l && (l.blanksA > 0 || l.blanksB > 0) && <div className="mt-1 text-[11px] text-slate-500">Blank cells skipped: {l.blanksA} in A, {l.blanksB} in B.</div>}
            </div>
          );
        })}
        {out && out.length > 0 && (
          <div className="flex flex-wrap gap-2">
            <Btn variant="primary" onClick={() => toast(sendSheets(allSheets(), 'Reconciliation report'))}><FileOutput className="h-4 w-4" />{started ? 'Add the report to this workbook' : 'Open the report as a workbook'}</Btn>
            <Btn onClick={() => download('reconciliation.csv', csv(), 'text/csv')}><Download className="h-4 w-4" />Download CSV</Btn>
          </div>
        )}
      </div>
    </div>
  );
}
