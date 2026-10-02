import { describe, it, expect } from 'vitest';
import { histogram, boxStats, pareto, waterfall, percentOfCategory, squarify, niceMax } from '../chartMath';
import { distributionData, type CellReader } from '../sheetChart';
import { sampleWorkbook } from '../../io/sample';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { buildPowerBiProject, pbiFormat, daxTable, PBI_VISUAL } from '../../io/powerbi';
import { makeZip, readZip, crc32 } from '../../io/zip';
import type { Value } from '../types';

describe('chart maths', () => {
  it('bins numbers into round ranges, the largest in the last bin', () => {
    const h = histogram([1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);
    expect(h.counts.reduce((a, b) => a + b, 0)).toBe(10);
    expect(h.edges[0]).toBeLessThanOrEqual(1);
    expect(h.edges[h.edges.length - 1]).toBeGreaterThanOrEqual(10);
    expect(h.labels[0]).toMatch(/ to /);
    expect(histogram([20, 25, 30, 35, 40], 2).counts).toEqual([2, 3]);
    expect(histogram([]).counts).toEqual([]);
    expect(histogram([5, 5, 5]).counts).toEqual([3]);
  });
  it('finds quartiles, whiskers and outliers', () => {
    const b = boxStats([1, 2, 3, 4, 5, 6, 7, 8, 9, 100])!;
    expect(b.median).toBe(5.5);
    expect(b.outliers).toEqual([100]);
    expect(b.max).toBe(9);
    expect(b.min).toBe(1);
    expect(boxStats([null, null])).toBeNull();
  });
  it('orders a Pareto chart and runs the share to 100%', () => {
    const p = pareto({ categories: ['a', 'b', 'c'], series: [{ name: 'x', values: [10, 30, 60] }] });
    expect(p.categories).toEqual(['c', 'b', 'a']);
    expect(p.cumulative).toEqual([60, 90, 100]);
  });
  it('builds waterfall steps with a closing total', () => {
    const w = waterfall(['Start', 'Sales', 'Costs'], [100, 50, -30]);
    expect(w.map(s => [s.from, s.to, s.kind])).toEqual([[0, 100, 'up'], [100, 150, 'up'], [150, 120, 'down'], [0, 120, 'total']]);
    // a last row called Total is the running total, not one more step
    expect(waterfall(['A', 'B', 'Total'], [5, 5, 999]).map(s => s.to)).toEqual([5, 10, 10]);
  });
  it('turns series into shares for 100% stacked charts', () => {
    const p = percentOfCategory([{ name: 'a', values: [1, 3] }, { name: 'b', values: [3, 1] }]);
    expect(p[0].values).toEqual([25, 75]);
    expect(p[1].values).toEqual([75, 25]);
  });
  it('lays out a treemap that fills the box', () => {
    const r = squarify([6, 6, 4, 3, 2, 2, 1], 0, 0, 600, 400);
    expect(r).toHaveLength(7);
    expect(Math.round(r.reduce((t, x) => t + x.w * x.h, 0))).toBe(240000);
    for (const x of r) { expect(x.x).toBeGreaterThanOrEqual(-1e-6); expect(x.x + x.w).toBeLessThanOrEqual(600 + 1e-6); }
    expect(niceMax(22800)).toBeGreaterThan(22800);
  });
  it('reads raw numbers for histograms and box charts, grouped by a column', () => {
    const grid: Value[][] = [['Region', 'Revenue'], ['N', 10], ['S', 20], ['N', 30], ['S', 40], ['N', 50]];
    const read: CellReader = { value: (r, c) => grid[r]?.[c] ?? null, text: (r, c) => String(grid[r]?.[c] ?? ''), isDate: () => false };
    const range = { r1: 0, c1: 0, r2: 5, c2: 1 };
    const box = distributionData(read, { type: 'boxWhisker', source: { range }, summarize: { by: 0, value: 1, fn: 'avg' } });
    expect(box.categories).toEqual(['N', 'S']);
    expect(box.boxes?.[0]?.median).toBe(30);
    const hist = distributionData(read, { type: 'histogram', source: { range }, summarize: { by: 1, fn: 'count' } });
    expect(hist.series[0].values.reduce((a, b) => (a ?? 0) + (b ?? 0), 0)).toBe(5);
    expect(hist.series[0].name).toBe('Count of Revenue');
  });
});

describe('zip', () => {
  it('writes stored entries any unzip tool reads', () => {
    expect(crc32(new TextEncoder().encode('123456789'))).toBe(0xcbf43926);
    const z = makeZip([{ path: 'a/b.txt', data: 'héllo' }, { path: 'c.bin', data: new Uint8Array([1, 2, 3]) }]);
    const back = readZip(z);
    expect(new TextDecoder().decode(back.get('a/b.txt'))).toBe('héllo');
    expect([...back.get('c.bin')!]).toEqual([1, 2, 3]);
  });
});

describe('Power BI export', () => {
  const wb = sampleWorkbook();
  const model = new Model(wb, new CalcEngine(wb));
  const out = buildPowerBiProject(wb, model, wb.reports[0], ['#2a78d6', '#eb6834']);
  const files = new Map(out.entries.map(e => [e.path.split('/').slice(1).join('/'), typeof e.data === 'string' ? e.data : new TextDecoder().decode(e.data)]));
  const name = out.name;

  it('writes a complete Power BI project folder', () => {
    for (const f of [`${name}.pbip`, `${name}.Report/definition.pbir`, `${name}.Report/report.json`, `${name}.SemanticModel/definition.pbism`, `${name}.SemanticModel/model.bim`, 'README.txt', 'Measures.dax', 'MeeBI theme.json']) expect(files.has(f), f).toBe(true);
    const pbip = JSON.parse(files.get(`${name}.pbip`)!);
    expect(pbip.artifacts[0].report.path).toBe(`${name}.Report`);
    const pbir = JSON.parse(files.get(`${name}.Report/definition.pbir`)!);
    expect(pbir.datasetReference.byPath.path).toBe(`../${name}.SemanticModel`);
    expect(files.get('README.txt')).not.toMatch(/—/);
  });

  it('carries every table with its data, the relationships and the measures', () => {
    const bim = JSON.parse(files.get(`${name}.SemanticModel/model.bim`)!);
    expect(bim.model.tables).toHaveLength(wb.tables.length);
    expect(bim.model.relationships.length).toBe(wb.relationships.length);
    const names = new Set(bim.model.tables.map((t: { name: string }) => t.name));
    for (const r of bim.model.relationships) { expect(names.has(r.fromTable)).toBe(true); expect(names.has(r.toTable)).toBe(true); }
    const measures = bim.model.tables.flatMap((t: { measures: { name: string }[] }) => t.measures.map(m => m.name));
    for (const m of wb.measures) expect(measures).toContain(m.name);
    expect(new Set(measures.map((m: string) => m.toLowerCase())).size).toBe(measures.length);
    // the rows travel inside the M query and decode back to the table
    const t0 = bim.model.tables[0];
    const m = t0.partitions[0].source.expression.join('\n');
    const b64 = /Binary\.FromText\("([^"]+)"/.exec(m)![1];
    const rows = JSON.parse(Buffer.from(b64, 'base64').toString('utf8'));
    const ds = model.dataset(wb.tables[0].id)!;
    expect(rows).toHaveLength(ds.rowCount);
    expect(rows[0]).toHaveLength(ds.headers.length);
    expect(m).toMatch(/Table\.TransformColumnTypes/);
    const dateCol = t0.columns.find((c: { dataType: string }) => c.dataType === 'dateTime');
    if (dateCol) expect(rows[0][t0.columns.indexOf(dateCol)]).toMatch(/^\d{4}-\d{2}-\d{2}$/);
  });

  it('maps every visual to a Power BI visual whose fields point at its query', () => {
    const rep = JSON.parse(files.get(`${name}.Report/report.json`)!);
    expect(rep.sections).toHaveLength(wb.reports[0].pages.length);
    const containers = rep.sections.flatMap((s: { visualContainers: { config: string }[] }) => s.visualContainers);
    expect(containers.length).toBe(out.visuals);
    expect(out.visuals).toBe(wb.reports[0].pages.reduce((n, p) => n + p.visuals.length, 0));
    const bim = JSON.parse(files.get(`${name}.SemanticModel/model.bim`)!);
    const fields = new Set<string>(bim.model.tables.flatMap((t: { name: string; columns: { name: string }[]; measures: { name: string }[] }) => [...t.columns, ...t.measures].map(c => `${t.name}.${c.name}`)));
    for (const c of containers) {
      const cfg = JSON.parse(c.config);
      const sv = cfg.singleVisual;
      expect(Object.values(PBI_VISUAL)).toContain(sv.visualType);
      if (sv.visualType === 'textbox') continue;
      const names = new Set(sv.prototypeQuery.Select.map((x: { Name: string }) => x.Name));
      for (const role of Object.values(sv.projections) as { queryRef: string }[][]) for (const p of role) expect(names.has(p.queryRef), p.queryRef).toBe(true);
      for (const n of names) expect(fields.has(n as string), n as string).toBe(true);
      const aliases = new Set(sv.prototypeQuery.From.map((f: { Name: string }) => f.Name));
      for (const sel of sv.prototypeQuery.Select) expect(aliases.has((sel.Column ?? sel.Measure).Expression.SourceRef.Source)).toBe(true);
    }
  });

  it('converts formats and quotes table names for DAX', () => {
    expect(pbiFormat('#,##0.00', 'number')).toBe('#,0.00');
    expect(pbiFormat('"₹"#,##0', 'number')).toBe('\\₹#,0');
    expect(pbiFormat('0.0%', 'number')).toBe('0.0%');
    expect(pbiFormat(undefined, 'date')).toBe('dd-mm-yyyy');
    expect(daxTable('Sales')).toBe('Sales');
    expect(daxTable("Bob's Sales")).toBe("'Bob''s Sales'");
  });
});
