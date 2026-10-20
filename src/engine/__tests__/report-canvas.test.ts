import { describe, it, expect } from 'vitest';
import { sampleWorkbook } from '../../io/sample';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { runQuery } from '../query';
import type { FieldRef, Report, Visual } from '../types';
import { toggleSelection, syncSlicers, addSlicerToAllPages, drillTargets, splitMultiples, treeLevels, treeFilters, bestSplit, syncGroupFor, playQuery, playFrames, playFilter } from '../reportOps';
import { THEMES, DEFAULT_THEME, parseTheme, themeToJson, luminance } from '../reportTheme';
import { buildPdf, jpegSize } from '../../io/pdf';
import { PBI_VISUAL, buildPowerBiProject } from '../../io/powerbi';
import { effectiveFilters, wellsFor, VISUAL_LABEL } from '../../ui/report/visualData';

const wb = sampleWorkbook();
const model = new Model(wb, new CalcEngine(wb));
const [S, C, P] = wb.tables;
const col = (table: string, column: string, extra: Partial<FieldRef> = {}): FieldRef => ({ table, column, ...extra });
const revenue = col(S.id, 'Revenue', { agg: 'sum' });
const vis = (v: Partial<Visual> & Pick<Visual, 'type'>): Visual => ({ id: Math.random().toString(36).slice(2), category: [], values: [], filters: [], format: {}, layout: { x: 0, y: 0, w: 4, h: 4 }, ...v });

describe('click to filter', () => {
  const region = col(C.id, 'Region');
  it('selects one point, and clears it when clicked again', () => {
    const a = toggleSelection(undefined, 'v1', region, 'North', false);
    expect(a).toEqual({ visualId: 'v1', filters: [{ field: region, values: ['North'] }] });
    expect(toggleSelection(a, 'v1', region, 'North', false)).toBeUndefined();
    expect(toggleSelection(a, 'v1', region, 'South', false)!.filters[0].values).toEqual(['South']);
  });
  it('adds and removes points with Ctrl', () => {
    let sel = toggleSelection(undefined, 'v1', region, 'North', true);
    sel = toggleSelection(sel, 'v1', region, 'East', true);
    expect(sel!.filters[0].values).toEqual(['North', 'East']);
    sel = toggleSelection(sel, 'v1', region, 'North', true);
    expect(sel!.filters[0].values).toEqual(['East']);
    expect(toggleSelection(sel, 'v1', region, 'East', true)).toBeUndefined();
  });
  it('starts a new selection when another visual is clicked', () => {
    const a = toggleSelection(undefined, 'v1', region, 'North', false);
    expect(toggleSelection(a, 'v2', region, 'East', true)).toEqual({ visualId: 'v2', filters: [{ field: region, values: ['East'] }] });
  });
  it('lets a visual ignore clicks in other visuals', () => {
    const page = { id: 'p', name: 'P', filters: [], visuals: [] };
    const cross = { visualId: 'other', filters: [{ field: region, values: ['North'] }] };
    expect(effectiveFilters(page, vis({ type: 'column' }), cross)).toHaveLength(1);
    expect(effectiveFilters(page, vis({ type: 'column', format: { interactions: 'none' } }), cross)).toHaveLength(0);
    // a drill-through filter always applies
    expect(effectiveFilters(page, vis({ type: 'column', format: { interactions: 'none' } }), cross, [{ field: region, values: ['West'] }])).toHaveLength(1);
  });
});

describe('synced slicers', () => {
  const region = col(C.id, 'Region');
  const mk = (): Report => {
    const a = vis({ id: 'a', type: 'slicer', category: [region], format: { syncGroup: 'g' } });
    const b = vis({ id: 'b', type: 'slicer', category: [region], format: { syncGroup: 'g' } });
    const c = vis({ id: 'c', type: 'slicer', category: [region] });
    return { id: 'r', name: 'R', pages: [{ id: 'p1', name: '1', filters: [], visuals: [a, c] }, { id: 'p2', name: '2', filters: [], visuals: [b] }] };
  };
  it('share a selection across pages', () => {
    const r = syncSlicers(mk(), 'a', [{ field: region, values: ['East'] }]);
    expect(r.pages[1].visuals[0].filters[0].values).toEqual(['East']);
    // a slicer outside the group keeps its own selection
    expect(r.pages[0].visuals[1].filters).toEqual([]);
  });
  it('a slicer that is not synced changes only itself', () => {
    const r = syncSlicers(mk(), 'c', [{ field: region, values: ['East'] }]);
    expect(r.pages[0].visuals[0].filters).toEqual([]);
    expect(r.pages[1].visuals[0].filters).toEqual([]);
  });
  it('copies a slicer to every page, synced', () => {
    const r0 = mk();
    r0.pages.push({ id: 'p3', name: '3', filters: [], visuals: [] }, { id: 'p4', name: 'tip', filters: [], visuals: [], tooltip: true });
    let n = 0;
    const out = addSlicerToAllPages(r0, 'c', () => `new${n++}`);
    expect(out.added).toBe(2);
    expect(out.report.pages[3].visuals).toHaveLength(0);   // not on tooltip pages
    const group = syncGroupFor(r0.pages[0].visuals[1]);
    expect(out.report.pages[2].visuals[0].format.syncGroup).toBe(group);
    expect(out.report.pages[0].visuals[1].format.syncGroup).toBe(group);
  });
});

describe('drill-through', () => {
  const report: Report = {
    id: 'r', name: 'R', pages: [
      { id: 'main', name: 'Main', filters: [], visuals: [] },
      { id: 'cust', name: 'Customer details', filters: [], visuals: [], drillThrough: [col(C.id, 'Region')] },
      { id: 'prod', name: 'Product details', filters: [], visuals: [], drillThrough: [col(P.id, 'Category')] },
    ],
  };
  it('finds the pages set up for the clicked field', () => {
    expect(drillTargets(model, report, 'main', col(C.id, 'Region')).map(p => p.id)).toEqual(['cust']);
    expect(drillTargets(model, report, 'main', col(P.id, 'Category')).map(p => p.id)).toEqual(['prod']);
    expect(drillTargets(model, report, 'main', col(S.id, 'Units'))).toEqual([]);
  });
  it('never offers the page you are on', () => {
    expect(drillTargets(model, report, 'cust', col(C.id, 'Region'))).toEqual([]);
  });
  it('matches the same column on a related table', () => {
    const r2: Report = { ...report, pages: [report.pages[0], { id: 'x', name: 'X', filters: [], visuals: [], drillThrough: [col(P.id, 'Product')] }] };
    expect(drillTargets(model, r2, 'main', col(S.id, 'Product')).map(p => p.id)).toEqual(['x']);
  });
});

describe('small multiples', () => {
  it('splits a query into one panel per value, largest first, on a shared axis', () => {
    const res = runQuery(model, { category: [col(C.id, 'Region'), col(P.id, 'Category')], values: [revenue], filters: [] });
    const sm = splitMultiples(res);
    expect(sm.panels.map(p => p.key.label).sort()).toEqual(['East', 'North', 'South', 'West']);
    for (let i = 1; i < sm.panels.length; i++) expect(sm.panels[i - 1].total).toBeGreaterThanOrEqual(sm.panels[i].total);
    const panel = sm.panels[0];
    expect(panel.res.rows.every(r => r.keys.length === 1)).toBe(true);
    expect(sm.yMax).toBe(Math.max(...res.rows.map(r => r.values[0] as number)));
    // the panels add back up to the whole
    const whole = res.rows.reduce((a, r) => a + (r.values[0] as number), 0);
    expect(sm.panels.reduce((a, p) => a + p.total, 0)).toBeCloseTo(whole, 6);
  });
  it('caps the number of panels and says how many were left out', () => {
    const res = runQuery(model, { category: [col(C.id, 'Customer'), col(P.id, 'Category')], values: [revenue], filters: [] });
    const sm = splitMultiples(res, 6);
    expect(sm.panels).toHaveLength(6);
    expect(sm.hidden).toBeGreaterThan(0);
  });
  it('stacks series when finding the shared axis', () => {
    const res = runQuery(model, { category: [col(C.id, 'Region'), col(S.id, 'Date', { dateLevel: 'year' })], series: col(P.id, 'Category'), values: [revenue], filters: [] });
    const sm = splitMultiples(res);
    const biggest = Math.max(...res.rows.map(r => r.values[0] as number));
    expect(sm.yMax).toBeGreaterThan(biggest);
  });
});

describe('decomposition tree', () => {
  const dims = [col(C.id, 'Region'), col(P.id, 'Category'), col(C.id, 'Segment')];
  it('starts from the total and splits the chosen node level by level', () => {
    const t0 = treeLevels(model, revenue, dims, [], []);
    const total = runQuery(model, { category: [], values: [revenue], filters: [] }).totals[0] as number;
    expect(t0.total).toBeCloseTo(total, 6);
    expect(t0.levels).toEqual([]);
    const t1 = treeLevels(model, revenue, dims, [], [{ dim: 0 }]);
    expect(t1.levels).toHaveLength(1);
    expect(t1.levels[0].nodes.reduce((a, n) => a + n.value, 0)).toBeCloseTo(total, 6);
    // nodes come largest first
    const vals = t1.levels[0].nodes.map(n => n.value);
    expect([...vals].sort((a, b) => b - a)).toEqual(vals);
    const east = t1.levels[0].nodes.find(n => n.label === 'East')!;
    const t2 = treeLevels(model, revenue, dims, [], [{ dim: 0, key: east.key }, { dim: 1 }]);
    expect(t2.levels).toHaveLength(2);
    expect(t2.levels[0].selected).toBe(east.key);
    expect(t2.levels[1].nodes.reduce((a, n) => a + n.value, 0)).toBeCloseTo(east.value, 6);
  });
  it('stops at a level with no node chosen', () => {
    const t = treeLevels(model, revenue, dims, [], [{ dim: 0 }, { dim: 1 }]);
    expect(t.levels).toHaveLength(1);
  });
  it('turns the path into filters for the other visuals', () => {
    expect(treeFilters(dims, [{ dim: 0, key: 'East' }, { dim: 1 }])).toEqual([{ field: dims[0], values: ['East'] }]);
  });
  it('High value picks the field whose biggest group stands out most, and selects it', () => {
    const hi = bestSplit(model, revenue, dims, [], [], 'high')!;
    expect(hi).not.toBeNull();
    const t = treeLevels(model, revenue, dims, [], [hi]);
    expect(t.levels[0].selected).toBe(hi.key);
    expect(t.levels[0].nodes[0].key).toBe(hi.key);   // the largest
    // the chosen field beats the others on how far its top group is above the average
    const score = (d: number) => { const n = treeLevels(model, revenue, dims, [], [{ dim: d }], 1000).levels[0].nodes; const avg = n.reduce((a, x) => a + x.value, 0) / n.length; return (n[0].value - avg) / avg; };
    for (const d of [0, 1, 2]) expect(score(hi.dim)).toBeGreaterThanOrEqual(score(d) - 1e-9);
  });
  it('Low value picks the smallest group and still shows it', () => {
    const lo = bestSplit(model, revenue, dims, [], [], 'low')!;
    const t = treeLevels(model, revenue, dims, [], [lo], 2);
    expect(t.levels[0].selected).toBe(lo.key);
    expect(t.levels[0].nodes.some(n => n.key === lo.key)).toBe(true);
  });
  it('skips fields already used', () => {
    const r = bestSplit(model, revenue, dims, [0, 1], [], 'high');
    expect(r?.dim).toBe(2);
    expect(bestSplit(model, revenue, dims, [0, 1, 2], [], 'high')).toBeNull();
  });
});

describe('report themes', () => {
  it('every built-in theme has readable text on its visuals', () => {
    const contrast = (a: string, b: string) => { const [x, y] = [luminance(a), luminance(b)].sort((p, q) => q - p); return (x + 0.05) / (y + 0.05); };
    for (const t of THEMES) {
      expect(t.dataColors.length).toBeGreaterThanOrEqual(8);
      expect(new Set(t.dataColors).size).toBe(t.dataColors.length);
      expect(contrast(t.foreground, t.card), t.name).toBeGreaterThanOrEqual(7);
      expect(contrast(t.muted, t.card), t.name).toBeGreaterThanOrEqual(3);
      expect(!!t.dark, t.name).toBe(luminance(t.card) < 0.2);
    }
  });
  it('reads a Power BI theme file and fills in what it leaves out', () => {
    const t = parseTheme(JSON.stringify({ name: 'Brand', dataColors: ['#112233', '#ABCDEF', 'not a colour', { solid: { color: '#00ff00' } }], foreground: '#222222' }));
    if (typeof t === 'string') throw new Error(t);
    expect(t.name).toBe('Brand');
    expect(t.dataColors).toEqual(['#112233', '#abcdef', '#00ff00']);
    expect(t.foreground).toBe('#222222');
    expect(t.card).toBe('#ffffff');
    expect(t.dark).toBe(false);
  });
  it('recognises a dark theme file', () => {
    const t = parseTheme(JSON.stringify({ dataColors: ['#ff0000'], background: '#101010' }));
    if (typeof t === 'string') throw new Error(t);
    expect(t.dark).toBe(true);
    expect(luminance(t.foreground)).toBeGreaterThan(0.5);
  });
  it('explains what is wrong with a bad file', () => {
    expect(parseTheme('{oops')).toMatch(/not a valid theme/);
    expect(parseTheme('{"name":"x"}')).toMatch(/dataColors/);
  });
  it('saves a theme that reads back the same', () => {
    for (const t of THEMES) {
      const back = parseTheme(themeToJson(t));
      if (typeof back === 'string') throw new Error(back);
      expect({ ...back, dark: !!back.dark }).toEqual({ ...t, dark: !!t.dark });
    }
  });
});

describe('PDF export', () => {
  // smallest valid JPEG header with a start-of-frame giving 30 x 20
  const jpeg = new Uint8Array([0xff, 0xd8, 0xff, 0xe0, 0x00, 0x04, 0x4a, 0x46, 0xff, 0xc0, 0x00, 0x11, 0x08, 0x00, 0x14, 0x00, 0x1e, 0x03, 0x01, 0x22, 0x00, 0x02, 0x11, 0x01, 0x03, 0x11, 0x01, 0xff, 0xd9]);
  it('reads the size of a JPEG', () => {
    expect(jpegSize(jpeg)).toEqual({ width: 30, height: 20 });
    expect(jpegSize(new Uint8Array([1, 2, 3]))).toBeNull();
  });
  it('writes one page per picture with a correct cross-reference table', () => {
    const pdf = buildPdf([{ jpeg, width: 1200, height: 700 }, { jpeg, width: 600, height: 1400 }], 'Sales (2024) report');
    const text = new TextDecoder('latin1').decode(pdf);
    expect(text.startsWith('%PDF-1.4')).toBe(true);
    expect(text.trimEnd().endsWith('%%EOF')).toBe(true);
    expect(text).toContain('/Count 2');
    expect(text).toContain('/MediaBox [0 0 842 595]');   // wide picture: landscape
    expect(text).toContain('/MediaBox [0 0 595 842]');   // tall picture: portrait
    expect(text).toContain('/Title (Sales \\(2024\\) report)');
    // every object offset in the xref points at that object
    const xrefAt = Number(/startxref\n(\d+)/.exec(text)![1]);
    const rows = text.slice(xrefAt).split('\n').slice(3).filter(l => / n $/.test(l));
    rows.forEach((row, i) => expect(text.slice(Number(row.slice(0, 10)), Number(row.slice(0, 10)) + 10)).toMatch(new RegExp(`^${i + 1} 0 obj`)));
  });
  it('keeps the picture inside the page margins', () => {
    const text = new TextDecoder('latin1').decode(buildPdf([{ jpeg, width: 4000, height: 1000 }]));
    const m = /q ([\d.]+) 0 0 ([\d.]+) ([\d.]+) ([\d.]+) cm/.exec(text)!;
    const [w, h, x, y] = m.slice(1).map(Number);
    expect(x).toBeGreaterThanOrEqual(18);
    expect(x + w).toBeLessThanOrEqual(842 - 18 + 0.01);
    expect(y).toBeGreaterThanOrEqual(0);
    expect(y + h).toBeLessThanOrEqual(595 - 18 + 0.01);
    expect(w / h).toBeCloseTo(4, 2);
  });
});

describe('new visuals', () => {
  it('have labels, field wells and Power BI equivalents', () => {
    for (const t of ['kpi', 'decomposition'] as const) {
      expect(VISUAL_LABEL[t]).toBeTruthy();
      expect(PBI_VISUAL[t]).toBeTruthy();
      expect(wellsFor(t).values).toBeTruthy();
    }
  });
  /** The visual.json files Power BI gets for these visuals, in order. */
  const exported = (visuals: Visual[]) => {
    const report = { id: 'r', name: 'Report', pages: [{ id: 'p', name: 'Page 1', visuals, filters: [] }] };
    const out = buildPowerBiProject(wb, model, report, ['#2a78d6']);
    return out.entries.filter(e => e.path.endsWith('/visual.json')).map(e => JSON.parse(e.data as string) as { visual: { visualType: string; query: { queryState: Record<string, { projections: unknown[] }> } } });
  };
  it('export to Power BI with their roles filled', () => {
    const [kpi, tree] = exported([
      vis({ type: 'kpi', values: [revenue], category: [col(S.id, 'Date', { dateLevel: 'yearMonth' })], secondary: [revenue] }),
      vis({ type: 'decomposition', values: [revenue], category: [col(C.id, 'Region'), col(P.id, 'Category')] }),
    ]);
    expect(kpi.visual.visualType).toBe('kpi');
    expect(Object.keys(kpi.visual.query.queryState).sort()).toEqual(['Goal', 'Indicator', 'TrendLine']);
    expect(tree.visual.visualType).toBe('decompositionTreeVisual');
    expect(tree.visual.query.queryState.ExplainBy.projections).toHaveLength(2);
  });
  it('carries a small multiples split to Power BI', () => {
    const [v] = exported([vis({ type: 'column', title: 'By region', values: [revenue], category: [col(P.id, 'Category')], multiples: col(C.id, 'Region') })]);
    expect(v.visual.query.queryState.SmallMultiples.projections).toHaveLength(1);
  });
  it('the default theme keeps the palette charts used before themes', () => {
    expect(DEFAULT_THEME.dataColors[0]).toBe('#2a78d6');
  });
});

describe('play axis', () => {
  const year = col(S.id, 'Date', { dateLevel: 'year' });
  const region = col(C.id, 'Region');
  it('has one frame per value, in order, and each frame shows only that value', () => {
    const frames = playFrames(runQuery(model, playQuery(year, [])));
    expect(frames.length).toBeGreaterThan(1);
    expect(frames.map(f => f.sort)).toEqual([...frames.map(f => f.sort)].sort());
    const all = runQuery(model, { category: [region], values: [revenue], filters: [] }).totals[0] as number;
    const parts = frames.map(f => runQuery(model, { category: [region], values: [revenue], filters: [playFilter(year, f.key)] }).totals[0] as number);
    expect(parts.reduce((a, b) => a + (b ?? 0), 0)).toBeCloseTo(all, 6);
  });
  it('keeps the page filters but not a filter on the play field itself', () => {
    const q = playQuery(year, [{ field: region, values: ['North'] }, playFilter(year, 'x')]);
    expect(q.filters).toEqual([{ field: region, values: ['North'] }]);
  });
});
