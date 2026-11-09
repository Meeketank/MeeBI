// Lineage & impact: the whole workbook as one flow, from sources and queries through tables and
// measures to the pivots, visuals and saved code built on them. Pick anything to light up where it
// comes from and what depends on it; pick a column to see what a change to it would break; jump
// straight to any item. Problems (references to things that are gone) and unused items are flagged.

import { useEffect, useLayoutEffect, useMemo, useRef, useState, type ReactNode } from 'react';
import { Database, ListOrdered, Table2, Calculator, LayoutGrid, BarChart3, Code2, Search, AlertTriangle, ArrowRight, MessageSquare, X, CircleDashed, Workflow } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { Btn, cx, EmptyState } from '../common';
import { buildLineage, upstream, downstream, columnImpact, impactSentence, type LineageGraph, type LineageKind, type LineageNode } from '../../engine/lineage';
import { useDataNav } from './ModelTools';
import { openLineageItem, askAboutLineageItem } from './lineageNav';

const LANES: { id: string; title: string; kinds: LineageKind[] }[] = [
  { id: 'sources', title: 'Sources', kinds: ['source'] },
  { id: 'queries', title: 'Queries', kinds: ['query'] },
  { id: 'tables', title: 'Tables', kinds: ['table'] },
  { id: 'measures', title: 'Measures', kinds: ['measure'] },
  { id: 'uses', title: 'Pivots, visuals & code', kinds: ['pivot', 'visual', 'script'] },
];

const KIND: Record<LineageKind, { icon: ReactNode; tone: string; word: string }> = {
  source: { icon: <Database className="h-3.5 w-3.5" />, tone: 'bg-slate-100 text-slate-600', word: 'Source' },
  query: { icon: <ListOrdered className="h-3.5 w-3.5" />, tone: 'bg-amber-50 text-amber-700', word: 'Query' },
  table: { icon: <Table2 className="h-3.5 w-3.5" />, tone: 'bg-blue-50 text-blue-700', word: 'Table' },
  measure: { icon: <Calculator className="h-3.5 w-3.5" />, tone: 'bg-violet-50 text-violet-700', word: 'Measure' },
  pivot: { icon: <LayoutGrid className="h-3.5 w-3.5" />, tone: 'bg-emerald-50 text-emerald-700', word: 'Pivot' },
  visual: { icon: <BarChart3 className="h-3.5 w-3.5" />, tone: 'bg-sky-50 text-sky-700', word: 'Visual' },
  script: { icon: <Code2 className="h-3.5 w-3.5" />, tone: 'bg-fuchsia-50 text-fuchsia-700', word: 'Saved code' },
};

type Filter = 'all' | 'problems' | 'unused';

export function LineageView() {
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);
  const g = useMemo<LineageGraph>(() => buildLineage(wb, id => model.dataset(id)?.headers), [wb, model]);
  const [sel, setSel] = useState<string | null>(null);
  const [col, setCol] = useState<string | null>(null);
  const [q, setQ] = useState('');
  const [filter, setFilter] = useState<Filter>('all');
  const focus = useDataNav(s => s.focus);
  useEffect(() => {
    if (focus && g.byId.has(focus)) { setSel(focus); setCol(null); }
    if (focus) useDataNav.getState().set({ focus: undefined });
  }, [focus, g]);

  const problemIds = useMemo(() => new Set(g.problems.map(p => p.nodeId)), [g]);
  const unusedIds = useMemo(() => new Set(g.unused), [g]);
  const selNode = sel ? g.byId.get(sel) : undefined;

  // what lights up: the picked item, where it comes from and what it feeds (or what a column feeds)
  const lit = useMemo(() => {
    if (!sel) return null;
    if (col && selNode?.kind === 'table') {
      const imp = columnImpact(g, selNode.ref.tableId!, col);
      return { up: new Set<string>(), down: new Set(imp.all), direct: new Set(imp.direct) };
    }
    return { up: upstream(g, sel), down: downstream(g, sel), direct: new Set<string>() };
  }, [g, sel, col, selNode]);

  const needle = q.trim().toLowerCase();
  const shown = (n: LineageNode) => {
    if (filter === 'problems' && !problemIds.has(n.id)) return false;
    if (filter === 'unused' && !unusedIds.has(n.id)) return false;
    return !needle || n.label.toLowerCase().includes(needle) || (n.detail ?? '').toLowerCase().includes(needle);
  };
  const lanes = LANES.map(l => ({ ...l, nodes: g.nodes.filter(n => l.kinds.includes(n.kind)) })).filter(l => l.nodes.length);

  // curves between cards, measured after layout
  const wrap = useRef<HTMLDivElement>(null);
  const cards = useRef(new Map<string, HTMLElement>());
  const [paths, setPaths] = useState<{ key: string; d: string; on: boolean }[]>([]);
  const [size, setSize] = useState({ w: 0, h: 0 });
  useLayoutEffect(() => {
    const el = wrap.current;
    if (!el) return;
    const draw = () => {
      const box = el.getBoundingClientRect();
      const out: { key: string; d: string; on: boolean }[] = [];
      for (const e of g.edges) {
        const a = cards.current.get(e.from), b = cards.current.get(e.to);
        if (!a || !b) continue;
        const ra = a.getBoundingClientRect(), rb = b.getBoundingClientRect();
        if (!ra.width || !rb.width) continue;
        const x1 = ra.right - box.left + el.scrollLeft, y1 = ra.top + ra.height / 2 - box.top + el.scrollTop;
        const x2 = rb.left - box.left + el.scrollLeft, y2 = rb.top + rb.height / 2 - box.top + el.scrollTop;
        if (x2 <= x1) continue;
        const dx = Math.max(24, (x2 - x1) / 2);
        let on = false;
        if (lit && sel) {
          const upSet = new Set([...lit.up, sel]), downSet = new Set([...lit.down, sel]);
          on = (upSet.has(e.from) && upSet.has(e.to)) || (downSet.has(e.from) && downSet.has(e.to) && (!col || e.from !== sel || lit.direct.has(e.to)));
        }
        out.push({ key: `${e.from}>${e.to}`, d: `M${x1},${y1} C${x1 + dx},${y1} ${x2 - dx},${y2} ${x2},${y2}`, on });
      }
      out.sort((x, y) => Number(x.on) - Number(y.on)); // lit curves on top
      setPaths(out);
      setSize({ w: el.scrollWidth, h: el.scrollHeight });
    };
    draw();
    const ro = new ResizeObserver(draw);
    ro.observe(el);
    if (el.firstElementChild) ro.observe(el.firstElementChild);
    return () => ro.disconnect();
  }, [g, lit, sel, col, q, filter]);

  if (!g.nodes.length) {
    return <EmptyState icon={<Workflow className="h-6 w-6" />} title="Nothing to trace yet">Add a table, a measure or a visual and its lineage appears here.</EmptyState>;
  }

  const state = (id: string) => {
    if (!lit) return 'idle';
    if (id === sel) return 'sel';
    if (lit.direct.has(id)) return 'down';
    if (lit.up.has(id)) return 'up';
    if (lit.down.has(id)) return 'down';
    return 'dim';
  };
  const pick = (id: string) => { setCol(null); setSel(s => (s === id ? null : id)); };

  return (
    <div className="flex min-h-0 flex-1 flex-col bg-slate-50/60 lg:flex-row">
      <div className="flex min-h-0 min-w-0 flex-1 flex-col">
        <div className="flex flex-wrap items-center gap-2 border-b border-slate-200 bg-white px-4 py-2.5">
          <div className="relative w-full max-w-xs">
            <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
            <input value={q} onChange={e => setQ(e.target.value)} placeholder="Find a table, measure or visual" aria-label="Find in lineage"
              className="h-8 w-full rounded-md border border-slate-200 bg-white pl-8 pr-2 text-sm focus:border-blue-500 focus:outline-none focus:ring-2 focus:ring-blue-500/20" />
          </div>
          <div className="flex items-center gap-1 rounded-lg bg-slate-100 p-0.5 text-xs" role="group" aria-label="Show">
            {([['all', `Everything (${g.nodes.length})`], ['problems', `Problems (${problemIds.size})`], ['unused', `Unused (${unusedIds.size})`]] as const).map(([id, label]) => (
              <button key={id} type="button" aria-pressed={filter === id} onClick={() => setFilter(id)}
                className={cx('rounded-md px-2.5 py-1 font-medium', filter === id ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900', id === 'problems' && problemIds.size > 0 && filter !== id && 'text-red-600')}>{label}</button>
            ))}
          </div>
          <p className="ml-auto hidden text-xs text-slate-500 xl:block">Pick anything to see where it comes from <span className="text-blue-600">(blue)</span> and what depends on it <span className="text-violet-600">(violet)</span>.</p>
        </div>
        <div ref={wrap} className="relative min-h-0 flex-1 overflow-auto">
          <svg className="pointer-events-none absolute left-0 top-0" width={size.w} height={size.h} aria-hidden>
            {paths.map(p => <path key={p.key} d={p.d} fill="none" strokeWidth={p.on ? 2 : 1.25}
              className={cx(p.on ? 'stroke-indigo-500' : lit ? 'stroke-slate-200' : 'stroke-slate-300')} strokeOpacity={p.on ? 0.9 : lit ? 0.5 : 0.8} />)}
          </svg>
          <div className="relative flex min-w-max gap-14 p-5">
            {lanes.map(l => (
              <section key={l.id} className="w-56 shrink-0" aria-label={l.title}>
                <h3 className="mb-2 flex items-center justify-between px-1 text-[11px] font-semibold uppercase tracking-wider text-slate-500">{l.title}<span className="font-normal text-slate-400">{l.nodes.length}</span></h3>
                <div className="space-y-1.5">
                  {l.nodes.filter(shown).map(n => {
                    const st = state(n.id);
                    return (
                      <button key={n.id} type="button" ref={el => { if (el) cards.current.set(n.id, el); else cards.current.delete(n.id); }}
                        onClick={() => pick(n.id)} onDoubleClick={() => openLineageItem(n, wb)} aria-pressed={sel === n.id}
                        title={`${KIND[n.kind].word}: ${n.label}${n.detail ? `\n${n.detail}` : ''}\nDouble-click to open`}
                        className={cx('group relative flex w-full items-start gap-2 rounded-lg border bg-white px-2.5 py-2 text-left shadow-sm transition-all',
                          st === 'sel' ? 'border-indigo-500 ring-2 ring-indigo-500/30' : st === 'up' ? 'border-blue-300 bg-blue-50/60' : st === 'down' ? 'border-violet-300 bg-violet-50/60' : 'border-slate-200 hover:border-slate-300 hover:shadow',
                          st === 'dim' && 'opacity-35')}>
                        <span className={cx('mt-0.5 flex h-5 w-5 shrink-0 items-center justify-center rounded', KIND[n.kind].tone)}>{KIND[n.kind].icon}</span>
                        <span className="min-w-0 flex-1">
                          <span className="block truncate text-[13px] font-medium text-slate-800">{n.label}</span>
                          {n.detail && <span className={cx('block truncate text-[11px] text-slate-500', n.kind === 'measure' && 'font-mono')}>{n.detail}</span>}
                        </span>
                        {problemIds.has(n.id) && <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-red-500" aria-label="Has a problem" />}
                        {!problemIds.has(n.id) && unusedIds.has(n.id) && <CircleDashed className="mt-0.5 h-3.5 w-3.5 shrink-0 text-slate-400" aria-label="Not used" />}
                      </button>
                    );
                  })}
                </div>
              </section>
            ))}
          </div>
        </div>
      </div>
      {selNode && <Details g={g} node={selNode} col={col} setCol={setCol} problems={g.problems.filter(p => p.nodeId === selNode.id).map(p => p.text)} unused={unusedIds.has(selNode.id)} onPick={pick} onClose={() => setSel(null)} />}
    </div>
  );
}

function Details({ g, node, col, setCol, problems, unused, onPick, onClose }: {
  g: LineageGraph; node: LineageNode; col: string | null; setCol: (c: string | null) => void; problems: string[]; unused: boolean; onPick: (id: string) => void; onClose: () => void;
}) {
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);
  const up = [...upstream(g, node.id)].map(id => g.byId.get(id)!).filter(Boolean);
  const down = [...downstream(g, node.id)].map(id => g.byId.get(id)!).filter(Boolean);
  const columns = node.kind === 'table' ? (model.dataset(node.ref.tableId!)?.headers ?? []) : [];
  const colUse = useMemo(() => new Map(columns.map(c => [c, columnImpact(g, node.ref.tableId!, c)])), [g, node, columns.join('\u0001')]); // eslint-disable-line react-hooks/exhaustive-deps
  const list = (title: string, items: LineageNode[], tone: string) => items.length > 0 && (
    <div className="mt-4">
      <h4 className={cx('mb-1 text-[11px] font-semibold uppercase tracking-wider', tone)}>{title} ({items.length})</h4>
      <ul className="space-y-0.5">{items.slice(0, 40).map(n => (
        <li key={n.id}><button type="button" onClick={() => onPick(n.id)} className="flex w-full items-center gap-2 rounded px-1.5 py-1 text-left text-[13px] text-slate-700 hover:bg-slate-100">
          <span className={cx('flex h-4 w-4 shrink-0 items-center justify-center rounded', KIND[n.kind].tone)}>{KIND[n.kind].icon}</span><span className="truncate">{n.label}</span>
        </button></li>
      ))}</ul>
    </div>
  );
  return (
    <aside className="max-h-[45vh] w-full shrink-0 overflow-auto border-t border-slate-200 bg-white p-4 lg:max-h-none lg:w-80 lg:border-l lg:border-t-0" aria-label="Details">
      <div className="flex items-start gap-2">
        <span className={cx('mt-0.5 flex h-7 w-7 shrink-0 items-center justify-center rounded-md', KIND[node.kind].tone)}>{KIND[node.kind].icon}</span>
        <div className="min-w-0 flex-1">
          <p className="text-[11px] font-medium uppercase tracking-wide text-slate-500">{KIND[node.kind].word}</p>
          <h3 className="break-words text-base font-semibold leading-snug text-slate-900">{node.label}</h3>
        </div>
        <button type="button" onClick={onClose} className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700" aria-label="Close details"><X className="h-4 w-4" /></button>
      </div>
      {node.detail && <p className={cx('mt-2 break-words rounded-md bg-slate-50 px-2 py-1.5 text-xs text-slate-600', node.kind === 'measure' && 'font-mono')}>{node.kind === 'measure' ? wb.measures.find(m => m.id === node.ref.measureId)?.formula ?? node.detail : node.detail}</p>}
      <p className="mt-3 text-sm text-slate-700">{impactSentence(g, node.id)}{unused && node.kind === 'measure' ? ' You could delete it, or put it on a page.' : ''}</p>
      {problems.length > 0 && (
        <div className="mt-3 rounded-md border border-red-200 bg-red-50 px-3 py-2 text-[13px] text-red-800">
          <p className="mb-1 flex items-center gap-1.5 font-semibold"><AlertTriangle className="h-3.5 w-3.5" />Needs a fix</p>
          <ul className="list-disc space-y-0.5 pl-4">{problems.map((p, i) => <li key={i}>{p}</li>)}</ul>
        </div>
      )}
      <div className="mt-3 flex flex-wrap gap-2">
        <Btn size="sm" variant="primary" onClick={() => openLineageItem(node, wb)}><ArrowRight className="h-3.5 w-3.5" />Open</Btn>
        {node.kind !== 'source' && node.kind !== 'query' && <Btn size="sm" onClick={() => askAboutLineageItem(node, wb)}><MessageSquare className="h-3.5 w-3.5" />Ask about it</Btn>}
        {node.kind === 'table' && <Btn size="sm" onClick={() => useUi.getState().open('ask', { q: `build a dashboard for ${node.label}` })}><BarChart3 className="h-3.5 w-3.5" />Build a dashboard</Btn>}
      </div>
      {node.kind === 'table' && columns.length > 0 && (
        <div className="mt-4">
          <h4 className="mb-1 text-[11px] font-semibold uppercase tracking-wider text-slate-500">Columns: pick one to see what a change would break</h4>
          <ul className="max-h-56 space-y-0.5 overflow-auto">{columns.map(c => {
            const n = colUse.get(c)?.all.length ?? 0;
            return (
              <li key={c}><button type="button" aria-pressed={col === c} onClick={() => setCol(col === c ? null : c)}
                className={cx('flex w-full items-center justify-between gap-2 rounded px-1.5 py-1 text-left text-[13px]', col === c ? 'bg-violet-100 text-violet-900' : 'text-slate-700 hover:bg-slate-100')}>
                <span className="truncate">{c}</span><span className={cx('shrink-0 text-[11px]', n ? 'text-violet-700' : 'text-slate-400')}>{n ? `${n} use${n === 1 ? '' : 's'}` : 'unused'}</span>
              </button></li>
            );
          })}</ul>
        </div>
      )}
      {!col && list('Built from', up, 'text-blue-700')}
      {list(col ? `Changing ${col} affects` : 'Feeds', col ? (colUse.get(col)?.all ?? []).map(id => g.byId.get(id)!).filter(Boolean) : down, 'text-violet-700')}
    </aside>
  );
}
