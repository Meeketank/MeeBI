// Paginated report (a small Power BI Report Builder): pick a table, lay it out as a
// grouped table or a matrix, preview the pages and print or save them as PDF. The
// layout and paging are worked out in engine/paginated.ts; this file reads the data
// model, draws the pages and keeps the saved report definitions (undoable commits).

import { useMemo, useState } from 'react';
import { ChevronLeft, ChevronRight, Printer, Save, Trash2, Plus, X } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, Select, Field, TextInput, Checkbox, cx } from '../common';
import { newId } from '../../engine/address';
import { runQuery } from '../../engine/query';
import { AGG_LABEL, type Model } from '../../engine/model';
import type { Agg, FieldRef, Value } from '../../engine/types';
import { headerFooterText } from '../../engine/objects';
import {
  defaultSpec, linesPerPage, matrixLayout, pageSize, paginate, tableLayout, PAGE_MARGIN, LINE_PX, PAPER_PX,
  type PaginatedSpec, type ReportLayout, type ReportLine, type TableData,
} from '../../engine/paginated';
import { printSheet } from '../grid/SheetPrint';

export function tableData(model: Model, tableId: string): TableData | null {
  const ds = model.dataset(tableId);
  if (!ds) return null;
  const rows: Value[][] = new Array(ds.rowCount);
  for (let r = 0; r < ds.rowCount; r++) rows[r] = ds.cols.map(c => c[r]);
  return { headers: ds.headers, rows, types: ds.types, formats: ds.formats };
}

/** The report's lines and column headings, from the data model as it is now. */
export function buildReport(model: Model, spec: PaginatedSpec): ReportLayout | string {
  const ds = model.dataset(spec.tableId);
  if (!ds) return 'The table this report uses no longer exists.';
  if (spec.kind === 'table') {
    const data = tableData(model, spec.tableId)!;
    return tableLayout(data, spec);
  }
  const values: FieldRef[] = spec.values.map(v => (v.measure ? { measure: v.measure } : { table: spec.tableId, column: v.column, agg: v.agg ?? 'sum' }));
  const run = (depth: number, across: boolean) => runQuery(model, {
    category: spec.groups.slice(0, depth).map(c => ({ table: spec.tableId, column: c })),
    series: across && spec.across ? { table: spec.tableId, column: spec.across } : undefined,
    values, filters: [], maxGroups: 20000,
  });
  const labels = spec.values.map(v => v.label ?? (v.measure ? model.measure(v.measure)?.name ?? 'Measure' : `${AGG_LABEL[v.agg ?? 'sum']} of ${v.column}`));
  const formats = spec.values.map(v => (v.measure ? model.measure(v.measure)?.format : v.agg === 'count' || v.agg === 'countDistinct' ? undefined : ds.formats[ds.colIndex.get(v.column ?? '') ?? -1]));
  return matrixLayout(run, spec, { groups: spec.groups, values: labels, formats });
}

export interface ReportPages { layout: ReportLayout; pages: ReportLine[][] }

export function pagesFor(model: Model, spec: PaginatedSpec): ReportPages | string {
  const layout = buildReport(model, spec);
  if (typeof layout === 'string') return layout;
  return { layout, pages: paginate(layout.lines, linesPerPage(spec, layout.head.length, { title: !!spec.title })) };
}

// ── drawing ───────────────────────────────────────────────────────────────

function HeaderFooter({ part, spec, page, pages, ctx }: { part: 'header' | 'footer'; spec: PaginatedSpec; page: number; pages: number; ctx: { file: string; sheet: string } }) {
  const hf = spec[part];
  if (!hf || !(hf.l || hf.c || hf.r)) return <div style={{ height: 28 }} />;
  return (
    <div style={{ height: 28, display: 'flex', gap: 8, alignItems: part === 'header' ? 'flex-start' : 'flex-end', fontSize: 11, color: '#475569' }}>
      {(['l', 'c', 'r'] as const).map(side => (
        <span key={side} style={{ flex: 1, textAlign: side === 'l' ? 'left' : side === 'c' ? 'center' : 'right', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>
          {hf[side] ? headerFooterText(hf[side]!, { ...ctx, page, pages }) : ''}
        </span>
      ))}
    </div>
  );
}

/** One printed page, at its real size in CSS pixels. */
export function ReportPage({ spec, layout, lines, page, pages, ctx }: { spec: PaginatedSpec; layout: ReportLayout; lines: ReportLine[]; page: number; pages: number; ctx: { file: string; sheet: string } }) {
  const { w, h } = pageSize(spec);
  const cellBase: React.CSSProperties = { padding: '0 6px', height: LINE_PX, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' };
  return (
    <div className="paginated-page" style={{ width: w, height: h, padding: PAGE_MARGIN, boxSizing: 'border-box', background: '#fff', color: '#0f172a', font: "12px 'Inter Variable', Inter, Arial, sans-serif", display: 'flex', flexDirection: 'column', overflow: 'hidden' }}>
      <HeaderFooter part="header" spec={spec} page={page} pages={pages} ctx={ctx} />
      {page === 1 && spec.title && <div style={{ height: 40, fontSize: 20, fontWeight: 700, display: 'flex', alignItems: 'center' }}>{spec.title}</div>}
      <div style={{ flex: 1, minHeight: 0 }}>
        <table style={{ width: '100%', borderCollapse: 'collapse', tableLayout: 'fixed' }}>
          <thead>
            {layout.head.map((row, ri) => (
              <tr key={ri}>
                {row.map((c, ci) => (
                  <th key={ci} colSpan={c.span} style={{ ...cellBase, height: LINE_PX + 4, textAlign: c.num ? 'right' : 'left', background: '#1f3864', color: '#fff', fontWeight: 600, printColorAdjust: 'exact', WebkitPrintColorAdjust: 'exact', borderBottom: '1px solid #cbd5e1' }}>{c.text}</th>
                ))}
              </tr>
            ))}
          </thead>
          <tbody>
            {lines.map((l, i) => {
              const indent = 6 + l.level * 14;
              const tone: React.CSSProperties = l.kind === 'group' ? { fontWeight: 700, background: '#eef2f7' } : l.kind === 'subtotal' ? { fontWeight: 600, borderTop: '1px solid #94a3b8', background: '#f8fafc' } : l.kind === 'total' ? { fontWeight: 700, borderTop: '2px solid #1f3864', background: '#e2e8f0' } : {};
              if (l.kind === 'group') {
                return <tr key={i}><td colSpan={layout.width} style={{ ...cellBase, ...tone, paddingLeft: indent, printColorAdjust: 'exact', WebkitPrintColorAdjust: 'exact' }}>{l.cells[0]?.text}{l.continued ? ' (continued)' : ''}</td></tr>;
              }
              // a subtotal's label runs on over the empty cells next to it
              let span = 1;
              if (l.kind !== 'detail') while (span < layout.width && !l.cells[span]?.text) span++;
              return (
                <tr key={i} style={{ ...tone, printColorAdjust: 'exact', WebkitPrintColorAdjust: 'exact' }}>
                  {Array.from({ length: layout.width }, (_, ci) => {
                    if (ci > 0 && ci < span) return null;
                    const c = l.cells[ci];
                    return <td key={ci} colSpan={ci === 0 ? span : undefined} style={{ ...cellBase, borderBottom: l.kind === 'detail' ? '1px solid #eef2f7' : undefined, textAlign: c?.num ? 'right' : 'left', paddingLeft: ci === 0 ? indent : 6 }}>{c?.text ?? ''}</td>;
                  })}
                </tr>
              );
            })}
          </tbody>
        </table>
        {!lines.length && <div style={{ padding: 12, color: '#64748b' }}>No rows.</div>}
      </div>
      <HeaderFooter part="footer" spec={spec} page={page} pages={pages} ctx={ctx} />
    </div>
  );
}

/** The @page rule for printing: no browser margins, every page its own sheet of paper. */
export function reportPrintCss(spec: PaginatedSpec): string {
  return `@page { size: ${PAPER_PX[spec.paper].label} ${spec.orientation}; margin: 0; } .paginated-page { break-after: page; page-break-after: always; } .paginated-page:last-child { break-after: auto; page-break-after: auto; }`;
}

export function printReport(spec: PaginatedSpec) {
  const s = useStore.getState();
  const built = pagesFor(s.model, spec);
  if (typeof built === 'string') { s.toast(built, 'error'); return; }
  const ctx = { file: s.wb.name, sheet: spec.name };
  printSheet({
    css: reportPrintCss(spec),
    render: () => built.pages.map((lines, i) => <ReportPage key={i} spec={spec} layout={built.layout} lines={lines} page={i + 1} pages={built.pages.length} ctx={ctx} />),
  });
}

// ── dialog ────────────────────────────────────────────────────────────────

const AGGS: Agg[] = ['sum', 'avg', 'count', 'countDistinct', 'min', 'max'];

function Chips({ items, onRemove }: { items: string[]; onRemove: (i: number) => void }) {
  return (
    <div className="flex flex-wrap gap-1">
      {items.map((t, i) => <span key={i} className="inline-flex items-center gap-1 rounded-full bg-blue-50 px-2 py-0.5 text-xs text-blue-800">{t}<button type="button" aria-label={`Remove ${t}`} onClick={() => onRemove(i)}><X className="h-3 w-3" /></button></span>)}
    </div>
  );
}

export function PaginatedReportDialog({ onClose, reportId }: { onClose: () => void; reportId?: string }) {
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);
  useStore(s => s.gen);
  const saved = wb.paginatedReports ?? [];
  const tables = wb.tables.filter(t => !t.big);
  const fresh = (tableId?: string): PaginatedSpec | null => {
    const t = tables.find(x => x.id === tableId) ?? tables[0];
    const d = t && tableData(model, t.id);
    return t && d ? defaultSpec(newId('pr'), t, d) : null;
  };
  const [spec, setSpec] = useState<PaginatedSpec | null>(() => saved.find(r => r.id === reportId) ?? saved[0] ?? fresh());
  const [page, setPage] = useState(0);
  const set = (p: Partial<PaginatedSpec>) => { setSpec(s => (s ? { ...s, ...p } : s)); setPage(0); };
  const ds = spec ? model.dataset(spec.tableId) : null;
  const headers = ds?.headers ?? [];
  const built = useMemo(() => (spec ? pagesFor(model, spec) : null), [model, spec]);
  if (!spec) {
    return (
      <Modal title="Paginated report" onClose={onClose} width={460} footer={<Btn onClick={onClose}>Close</Btn>}>
        <p className="text-sm text-slate-600">A paginated report is built from a table. Make one first: select your data and use Insert &gt; Table.</p>
      </Modal>
    );
  }
  const isSaved = saved.some(r => r.id === spec.id);
  const save = () => {
    useStore.getState().commit(isSaved ? 'Edit paginated report' : 'Save paginated report', w => {
      const list = w.paginatedReports ?? [];
      return { ...w, paginatedReports: list.some(r => r.id === spec.id) ? list.map(r => (r.id === spec.id ? spec : r)) : [...list, spec] };
    });
    useStore.getState().toast(`Saved ${spec.name}. Open it again from Insert > Paginated report.`, 'success');
  };
  const remove = () => {
    useStore.getState().commit('Delete paginated report', w => ({ ...w, paginatedReports: (w.paginatedReports ?? []).filter(r => r.id !== spec.id) }));
    const rest = saved.filter(r => r.id !== spec.id);
    setSpec(rest[0] ?? fresh(spec.tableId));
  };
  const { w: pw, h: ph } = pageSize(spec);
  const scale = Math.min(1, 520 / pw);
  const pages = typeof built === 'object' && built ? built.pages : [];
  const cur = Math.min(page, Math.max(0, pages.length - 1));
  const colOptions = headers.map(h => ({ value: h, label: h }));
  const addTo = (key: 'groups' | 'columns', v: string) => { if (v && !spec[key].includes(v)) set({ [key]: [...spec[key], v] } as Partial<PaginatedSpec>); };
  const measures = wb.measures;
  return (
    <Modal title="Paginated report" onClose={onClose} width={1040}
      footer={<>
        {isSaved && <Btn onClick={remove}><Trash2 className="h-4 w-4" />Delete</Btn>}
        <span className="mr-auto self-center text-xs text-slate-500">{typeof built === 'string' ? built : `${pages.length} page${pages.length === 1 ? '' : 's'}`}</span>
        <Btn onClick={onClose}>Close</Btn>
        <Btn onClick={save}><Save className="h-4 w-4" />{isSaved ? 'Save changes' : 'Save report'}</Btn>
        <Btn variant="primary" disabled={typeof built === 'string'} onClick={() => { onClose(); setTimeout(() => printReport(spec), 50); }}><Printer className="h-4 w-4" />Print / Save as PDF</Btn>
      </>}>
      <div className="grid gap-4 md:grid-cols-[300px_1fr]">
        <div className="max-h-[64vh] space-y-3 overflow-auto pr-1">
          <div className="flex items-end gap-1">
            <div className="min-w-0 flex-1">
              <Field label="Report">
                <Select value={spec.id} onChange={id => { const r = saved.find(x => x.id === id); if (r) { setSpec(r); setPage(0); } }}
                  options={[...saved.map(r => ({ value: r.id, label: r.name })), ...(isSaved ? [] : [{ value: spec.id, label: `${spec.name} (not saved)` }])]} />
              </Field>
            </div>
            <Btn size="sm" title="New report" onClick={() => { const n = fresh(spec.tableId); if (n) { setSpec(n); setPage(0); } }}><Plus className="h-4 w-4" /></Btn>
          </div>
          <Field label="Name"><TextInput value={spec.name} onChange={e => set({ name: e.target.value })} /></Field>
          <Field label="Title on page 1"><TextInput value={spec.title ?? ''} onChange={e => set({ title: e.target.value || undefined })} /></Field>
          <Field label="Table">
            <Select value={spec.tableId} onChange={id => { const n = fresh(id); if (n) setSpec({ ...n, id: spec.id, name: isSaved ? spec.name : n.name }); setPage(0); }} options={tables.map(t => ({ value: t.id, label: t.name }))} />
          </Field>
          <Field label="Layout">
            <Select value={spec.kind} onChange={v => set({ kind: v as PaginatedSpec['kind'] })} options={[{ value: 'table', label: 'Table: every row, grouped' }, { value: 'matrix', label: 'Matrix: totals by group' }]} />
          </Field>
          <Field label="Row groups" hint="Outermost first. Each group gets a heading and a subtotal.">
            <Chips items={spec.groups} onRemove={i => set({ groups: spec.groups.filter((_, k) => k !== i) })} />
            <Select className="mt-1" value="" placeholder="Add a group…" onChange={v => addTo('groups', v)} options={colOptions.filter(o => !spec.groups.includes(o.value))} />
          </Field>
          {spec.kind === 'table' ? (
            <Field label="Columns">
              <Chips items={spec.columns} onRemove={i => set({ columns: spec.columns.filter((_, k) => k !== i) })} />
              <Select className="mt-1" value="" placeholder="Add a column…" onChange={v => addTo('columns', v)} options={colOptions.filter(o => !spec.columns.includes(o.value))} />
            </Field>
          ) : (
            <>
              <Field label="Values" hint="A column summarised, or a measure.">
                <div className="space-y-1">
                  {spec.values.map((v, i) => (
                    <div key={i} className="flex items-center gap-1">
                      {v.measure
                        ? <span className="min-w-0 flex-1 truncate rounded bg-violet-50 px-2 py-1 text-xs text-violet-800">{measures.find(m => m.id === v.measure)?.name ?? 'Measure'}</span>
                        : <>
                          <div className="w-28 shrink-0"><Select value={v.agg ?? 'sum'} onChange={a => set({ values: spec.values.map((x, k) => (k === i ? { ...x, agg: a as Agg } : x)) })} options={AGGS.map(a => ({ value: a, label: AGG_LABEL[a] }))} /></div>
                          <span className="min-w-0 flex-1 truncate text-xs text-slate-700">{v.column}</span>
                        </>}
                      <button type="button" aria-label="Remove value" className="rounded p-1 text-slate-500 hover:bg-slate-100" onClick={() => set({ values: spec.values.filter((_, k) => k !== i) })}><X className="h-3.5 w-3.5" /></button>
                    </div>
                  ))}
                  <Select value="" placeholder="Add a value…" onChange={v => set({ values: [...spec.values, v.startsWith('m:') ? { measure: v.slice(2) } : { column: v.slice(2), agg: ds?.types[ds.colIndex.get(v.slice(2)) ?? -1] === 'number' ? 'sum' : 'count' }] })}
                    options={[...headers.map(h => ({ value: `c:${h}`, label: h })), ...measures.map(m => ({ value: `m:${m.id}`, label: `${m.name} (measure)` }))]} />
                </div>
              </Field>
              <Field label="Across (columns)">
                <Select value={spec.across ?? ''} onChange={v => set({ across: v || undefined })} options={[{ value: '', label: 'None' }, ...colOptions.filter(o => !spec.groups.includes(o.value))]} />
              </Field>
            </>
          )}
          <div className="flex flex-wrap gap-3">
            <Checkbox checked={spec.subtotals} onChange={b => set({ subtotals: b })} label="Subtotals" />
            <Checkbox checked={spec.grandTotal} onChange={b => set({ grandTotal: b })} label="Grand total" />
          </div>
          <div className="grid grid-cols-2 gap-2">
            <Field label="Paper"><Select value={spec.paper} onChange={v => set({ paper: v as PaginatedSpec['paper'] })} options={Object.entries(PAPER_PX).map(([k, p]) => ({ value: k, label: p.label }))} /></Field>
            <Field label="Orientation"><Select value={spec.orientation} onChange={v => set({ orientation: v as PaginatedSpec['orientation'] })} options={[{ value: 'portrait', label: 'Portrait' }, { value: 'landscape', label: 'Landscape' }]} /></Field>
          </div>
          {(['header', 'footer'] as const).map(part => (
            <Field key={part} label={part === 'header' ? 'Page header' : 'Page footer'} hint={part === 'footer' ? 'Codes: &[Page] &[Pages] &[Date] &[Time] &[File]' : undefined}>
              <div className="grid grid-cols-3 gap-1">
                {(['l', 'c', 'r'] as const).map(side => (
                  <TextInput key={side} aria-label={`${part} ${side === 'l' ? 'left' : side === 'c' ? 'centre' : 'right'}`} placeholder={side === 'l' ? 'Left' : side === 'c' ? 'Centre' : 'Right'} value={spec[part]?.[side] ?? ''}
                    onChange={e => set({ [part]: { ...spec[part], [side]: e.target.value || undefined } } as Partial<PaginatedSpec>)} />
                ))}
              </div>
            </Field>
          ))}
        </div>
        <div className="flex min-w-0 flex-col items-center gap-2">
          <div className="flex items-center gap-2 text-sm text-slate-600">
            <button type="button" aria-label="Previous page" disabled={cur <= 0} className="rounded p-1 hover:bg-slate-100 disabled:opacity-30" onClick={() => setPage(cur - 1)}><ChevronLeft className="h-4 w-4" /></button>
            <span>Page {pages.length ? cur + 1 : 0} of {pages.length}</span>
            <button type="button" aria-label="Next page" disabled={cur >= pages.length - 1} className="rounded p-1 hover:bg-slate-100 disabled:opacity-30" onClick={() => setPage(cur + 1)}><ChevronRight className="h-4 w-4" /></button>
          </div>
          <div className="flex max-h-[60vh] w-full justify-center overflow-auto rounded-lg bg-slate-200 p-4">
            {typeof built === 'string' || !built ? <div className="self-center text-sm text-red-700">{built}</div> : (
              <div className={cx('relative shrink-0 overflow-hidden shadow-lg')} style={{ width: pw * scale, height: ph * scale }} aria-label={`Page ${cur + 1} preview`}>
                <div className="absolute left-0 top-0 origin-top-left" style={{ transform: `scale(${scale})` }}>
                  <ReportPage spec={spec} layout={built.layout} lines={pages[cur] ?? []} page={cur + 1} pages={pages.length} ctx={{ file: wb.name, sheet: spec.name }} />
                </div>
              </div>
            )}
          </div>
        </div>
      </div>
    </Modal>
  );
}
