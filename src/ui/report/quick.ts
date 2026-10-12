import { useStore } from '../../store/store';
import type { FieldRef, Visual, Table } from '../../engine/types';
import { newId } from '../../engine/address';
import { isIdName, profileTable } from '../../engine/understand';
import { bigColumnTotals, realRows } from '../../engine/bigStats';

export function ensureReport(): { reportId: string; pageId: string } {
  const s = useStore.getState();
  let rep = s.wb.reports.find(r => r.id === s.activeReportId) ?? s.wb.reports[0];
  if (!rep) rep = s.addReport();
  const pageId = rep.pages.find(p => p.id === s.activePageId)?.id ?? rep.pages[0].id;
  s.setActiveReport(rep.id, pageId);
  return { reportId: rep.id, pageId };
}

/** Column roles for a table, used to pick sensible default fields. */
function profile(t: Table) {
  const { model } = useStore.getState();
  const ds = model.dataset(t.id);
  if (!ds) return null;
  // a big table: totals of every row when they are known (the sheet holds only a preview)
  const exact = (i: number) => (t.big ? bigColumnTotals(t, ds.headers[i]) : undefined);
  const distinct = (i: number) => exact(i)?.distinct ?? new Set(ds.cols[i].map(v => (typeof v === 'string' ? v.toLowerCase() : v))).size;
  const rows = realRows(model, t.id);
  const idLike = (h: string) => isIdName(h) || /id$/.test(h);
  const numsWithScore: { h: string; score: number }[] = [], dates: string[] = [], catsWithD: { h: string; d: number }[] = [], rates: string[] = [];
  ds.headers.forEach((h, i) => {
    if (ds.types[i] === 'number') {
      if (idLike(h) || /^year$/i.test(h)) return;
      if (ds.formats[i]?.includes('%')) { rates.push(h); return; }
      let sum = Math.abs(exact(i)?.sum ?? 0); if (!exact(i)) for (const v of ds.cols[i]) if (typeof v === 'number') sum += Math.abs(v);
      const money = /revenue|sales|amount|total|value|profit|income|cost|price|spend|balance/i.test(h) || /[₹$€£]/.test(ds.formats[i] ?? '');
      numsWithScore.push({ h, score: (money ? 1e15 : 0) + sum });
    } else if (ds.types[i] === 'date') dates.push(h);
    else if (ds.types[i] === 'text' && !idLike(h)) { const d = distinct(i); if (d >= 2 && d <= 60 && d < rows) catsWithD.push({ h, d }); }
  });
  const nums = numsWithScore.sort((a, b) => b.score - a.score).map(x => x.h);
  const cats = catsWithD.sort((a, b) => a.d - b.d).map(x => x.h);
  return { ds, nums, dates, cats, rates };
}

export async function quickChartFromSelection() {
  // a big table's columns are judged on all its rows
  if (useStore.getState().wb.tables.some(t => t.big)) await (await import('../../io/bigStats')).loadAllBigTotals(useStore.getState().model).catch(() => undefined);
  const s = useStore.getState();
  const rg = s.selectedRange();
  const inside = s.wb.tables.find(x => x.sheetId === s.activeSheetId && rg.c1 >= x.c1 && rg.c1 <= x.c2 && rg.r1 >= x.headerRow && rg.r1 <= x.endRow);
  if (!inside && rg.r1 === rg.r2 && rg.c1 === rg.c2 && s.wb.tables.length) {
    // nothing picked: an empty chart whose fields are chosen in the pane, rather than a guess
    ensureReport();
    const v = useStore.getState().addVisual({ type: 'column', format: { showLegend: true } });
    if (v) s.toast('Empty chart added. Pick its fields in the pane on the right.', 'success');
    return;
  }
  const t = inside ?? s.wb.tables.find(x => x.sheetId === s.activeSheetId) ?? s.wb.tables[0];
  if (!t) { s.toast('Create a table first (select your data and press Ctrl+T), then insert a chart.', 'error'); return; }
  const p = profile(t);
  if (!p) return;
  const selCol = p.ds.headers[rg.c1 - t.c1];
  const selType = selCol ? p.ds.types[rg.c1 - t.c1] : undefined;
  if (selCol && selType === 'text') {
    // a category column: count rows per value (change to Sum / Average in the field menu)
    ensureReport();
    const v = useStore.getState().addVisual({ type: 'bar', title: `Count by ${selCol}`, category: [{ table: t.id, column: selCol }], values: [{ table: t.id, column: selCol, agg: 'count', label: 'Count' }], sort: { by: 'value', dir: 'desc' }, format: { showLegend: false, showLabels: true } });
    if (v) s.toast(`Chart of rows per ${selCol} added. Click the field in the pane to count, sum or average something else.`, 'success');
    return;
  }
  const value = selCol && p.nums.includes(selCol) ? selCol : p.nums[0];
  const cat: FieldRef | undefined = p.dates[0] ? { table: t.id, column: p.dates[0], dateLevel: 'yearMonth' } : p.cats[0] ? { table: t.id, column: p.cats[0] } : undefined;
  ensureReport();
  const v = useStore.getState().addVisual({
    type: p.dates[0] ? 'line' : 'column',
    title: cat ? (value ? `${value} by ${cat.column}` : `Count by ${cat.column}`) : undefined,
    category: cat ? [cat] : [],
    values: value ? [{ table: t.id, column: value, agg: 'sum' }] : [{ table: t.id, column: cat?.column ?? p.ds.headers[0], agg: 'count', label: 'Count' }],
  });
  if (v) s.toast('Chart added to the report. Change its fields in the pane on the right.', 'success');
}

/** Build a starter dashboard page for a table. */
export function autoReport(tableId: string) {
  const s = useStore.getState();
  const t = s.wb.tables.find(x => x.id === tableId);
  if (!t) return;
  const p = profile(t);
  if (!p) return;
  const vis: Visual[] = [];
  const mk = (v: Partial<Visual> & Pick<Visual, 'type' | 'layout'>): Visual => ({ id: newId('vz'), category: [], values: [], filters: [], format: { showLegend: true }, ...v });
  const cards = p.nums.slice(0, 3);
  const main = p.nums[0];
  const cw = cards.length ? Math.floor(12 / (cards.length + 1)) : 3;
  vis.push(mk({ type: 'card', title: `${t.name} rows`, values: [{ table: t.id, column: p.ds.headers[0], agg: 'count' }], layout: { x: 0, y: 0, w: cw, h: 3 } }));
  cards.forEach((c, i) => vis.push(mk({ type: 'card', title: `Total ${c}`, values: [{ table: t.id, column: c, agg: 'sum' }], layout: { x: (i + 1) * cw, y: 0, w: cw, h: 3 } })));
  let y = 3;
  if (p.dates[0] && main) { vis.push(mk({ type: 'area', title: `${main} over time`, category: [{ table: t.id, column: p.dates[0], dateLevel: 'yearMonth' }], values: [{ table: t.id, column: main, agg: 'sum' }], layout: { x: 0, y, w: p.cats[0] ? 8 : 12, h: 8 } })); }
  if (p.cats[0]) vis.push(mk({ type: 'slicer', title: p.cats[0], category: [{ table: t.id, column: p.cats[0] }], layout: { x: p.dates[0] && main ? 8 : 0, y, w: 4, h: 8 } }));
  y += 8;
  p.cats.slice(0, 2).forEach((c, i) => vis.push(mk({ type: i === 0 ? 'bar' : 'donut', title: main ? `${main} by ${c}` : `Rows by ${c}`, category: [{ table: t.id, column: c }], values: [main ? { table: t.id, column: main, agg: 'sum' } : { table: t.id, column: c, agg: 'count' }], sort: { by: 'value', dir: 'desc' }, topN: i === 0 ? 15 : undefined, layout: { x: i * 6, y, w: 6, h: 8 }, format: { showLegend: true, showLabels: i === 0 } })));
  y += 8;
  // a column of countries or US states gets a map
  const place = profileTable(s.model, t)?.places[0];
  if (place) { vis.push(mk({ type: 'filledMap', title: main ? `${main} by ${place.name}` : `Rows by ${place.name}`, category: [{ table: t.id, column: place.name }], values: [main ? { table: t.id, column: main, agg: 'sum' } : { table: t.id, column: place.name, agg: 'count' }], layout: { x: 0, y, w: 12, h: 10 } })); y += 10; }
  if (p.cats[0] && p.nums.length) vis.push(mk({ type: 'table', title: `Summary by ${p.cats[0]}`, category: [{ table: t.id, column: p.cats[0] }], values: p.nums.slice(0, 4).map(c => ({ table: t.id, column: c, agg: 'sum' as const })), sort: { by: 'value', dir: 'desc' }, layout: { x: 0, y, w: 12, h: 8 } }));
  ensureReport();
  const st = useStore.getState();
  const page = { id: newId('pg'), name: `${t.name} overview`, visuals: vis, filters: [] };
  const rep = st.wb.reports.find(r => r.id === st.activeReportId)!;
  const cur = rep.pages.find(pg => pg.id === st.activePageId);
  const replaceEmpty = cur && !cur.visuals.length;
  st.updateReport(rep.id, r => ({ ...r, pages: replaceEmpty ? r.pages.map(pg => (pg.id === cur!.id ? { ...page, id: pg.id } : pg)) : [...r.pages, page] }), 'Auto-generate report');
  useStore.setState({ activePageId: replaceEmpty ? cur!.id : page.id, selectedVisualId: undefined, crossFilter: undefined, view: 'report' });
}
