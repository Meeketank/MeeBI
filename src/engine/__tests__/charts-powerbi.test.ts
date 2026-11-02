import { inflateSync } from 'fflate';
import { describe, it, expect } from 'vitest';
import { histogram, boxStats, pareto, waterfall, percentOfCategory, squarify, niceMax } from '../chartMath';
import { distributionData, type CellReader } from '../sheetChart';
import { sampleWorkbook } from '../../io/sample';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { buildPowerBiProject, pbiFormat, daxTable, PBI_VISUAL } from '../../io/powerbi';
import { makeZip, readZip, crc32 } from '../../io/zip';
import { validatePbip } from '../../io/pbiValidate';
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
    for (const f of [`${name}.pbip`, `${name}.Report/definition.pbir`, `${name}.Report/definition/report.json`, `${name}.SemanticModel/definition.pbism`, `${name}.SemanticModel/definition/model.tmdl`, 'README.txt', 'Measures.dax', 'MeeBI theme.json']) expect(files.has(f), f).toBe(true);
    expect(files.has(`${name}.SemanticModel/model.bim`)).toBe(false);
    const pbip = JSON.parse(files.get(`${name}.pbip`)!);
    expect(pbip.artifacts[0].report.path).toBe(`${name}.Report`);
    const pbir = JSON.parse(files.get(`${name}.Report/definition.pbir`)!);
    expect(pbir.datasetReference.byPath.path).toBe(`../${name}.SemanticModel`);
    expect(files.get('README.txt')).not.toMatch(/\u2014/);
  });

  it('carries every table with its data, the relationships and the measures', () => {
    const tables = [...files.keys()].filter(f => f.startsWith(`${name}.SemanticModel/definition/tables/`));
    expect(tables).toHaveLength(wb.tables.length);
    const rels = files.get(`${name}.SemanticModel/definition/relationships.tmdl`)!;
    expect(rels.match(/^relationship /gm)).toHaveLength(wb.relationships.length);
    const all = tables.map(t => files.get(t)!).join('\n');
    for (const m of wb.measures) expect(all).toMatch(new RegExp(`\tmeasure '?${m.name}'? =`));
    // the rows travel inside the M query, deflated as Power BI's own typed-in tables are, and decode back to the table
    const t0 = files.get(`${name}.SemanticModel/definition/tables/${wb.tables[0].name}.tmdl`)!;
    expect(t0).toMatch(/Binary\.Decompress\(Binary\.FromText\(.*BinaryEncoding\.Base64\), Compression\.Deflate\)/s);
    const b64 = [.../Binary\.FromText\(([\s\S]*?), BinaryEncoding/.exec(t0)![1].matchAll(/"([^"]+)"/g)].map(m => m[1]).join('');
    const rows = JSON.parse(new TextDecoder().decode(inflateSync(Buffer.from(b64, 'base64'))));
    const ds = model.dataset(wb.tables[0].id)!;
    expect(rows).toHaveLength(ds.rowCount);
    expect(t0).toMatch(/Table\.TransformColumnTypes/);
    expect(rows[0][ds.types.indexOf('date')]).toMatch(/^\d{4}-\d{2}-\d{2}$/);
  });

  it('maps every visual to a Power BI visual whose fields are in the model', () => {
    const visuals = [...files.keys()].filter(f => f.endsWith('/visual.json'));
    expect(visuals.length).toBe(out.visuals);
    expect(out.visuals).toBe(wb.reports[0].pages.reduce((n, p) => n + p.visuals.length, 0));
    for (const v of visuals) expect(Object.values(PBI_VISUAL)).toContain(JSON.parse(files.get(v)!).visual.visualType);
    expect(validatePbip(out.entries).problems).toEqual([]);
  });

  it('converts formats and quotes table names for DAX', () => {
    expect(pbiFormat('#,##0.00', 'number')).toBe('#,0.00');
    expect(pbiFormat('"₹"#,##0', 'number')).toBe('\\₹#,0');
    expect(pbiFormat('0.0%', 'number')).toBe('0.0%');
    expect(pbiFormat(undefined, 'date')).toBe('dd-mm-yyyy');
    expect(daxTable('Sales')).toBe('Sales');
    expect(daxTable("Bob's Sales")).toBe("'Bob''s Sales'");
  });

  it('populates Report/Layout with complete projections, prototypeQuery, query and dataTransforms', () => {
    const layoutEntry = out.entries.find(e => e.path === 'Report/Layout')!;
    expect(layoutEntry).toBeTruthy();
    const layoutJson = new TextDecoder('utf-16le').decode(layoutEntry.data as Uint8Array);
    const layout = JSON.parse(layoutJson);
    expect(layout.sections.length).toBeGreaterThan(0);
    for (const section of layout.sections) {
      expect(section.visualContainers.length).toBeGreaterThan(0);
      for (const vc of section.visualContainers) {
        const cfg = JSON.parse(vc.config);
        const sv = cfg.singleVisual;
        expect(sv.visualType).toBeTruthy();
        if (sv.visualType !== 'textbox' && sv.visualType !== 'basicShape' && sv.visualType !== 'image') {
          expect(Object.keys(sv.projections).length).toBeGreaterThan(0);
          expect(sv.prototypeQuery).toBeTruthy();
          expect(sv.prototypeQuery.From.length).toBeGreaterThan(0);
          expect(sv.prototypeQuery.Select.length).toBeGreaterThan(0);
          expect(vc.query).toBeTruthy();
          expect(vc.dataTransforms).toBeTruthy();
          const q = JSON.parse(vc.query);
          expect(q.Commands[0].SemanticQueryDataShapeCommand).toBeTruthy();
          const dt = JSON.parse(vc.dataTransforms);
          expect(dt.projectionOrdering).toBeTruthy();
          expect(dt.selects.length).toBeGreaterThan(0);
          if (sv.visualType === 'tableEx') {
            // In table visuals, all values must be active to render side-by-side
            expect(sv.projections.Values?.every((p: { active?: boolean }) => !p.active)).toBe(true);
            expect(dt.projectionActiveItems?.Values).toBeUndefined();
            expect(dt.visualElements[0]?.DataRoles?.every((r: { isActive: boolean }) => !r.isActive)).toBe(true);
          }
        }
      }
    }
  });

  it('recommends smart regional graphs including waterfall, funnel, and decomposition tree', async () => {
    const { recommendDashboards } = await import('../recommend');
    const plans = recommendDashboards(wb, model);
    const regPlan = plans.find(p => p.id === 'where');
    expect(regPlan).toBeTruthy();
    expect(regPlan!.title).toBe('Regional Analytics');
    const vTypes = regPlan!.visuals.map(v => v.type);
    // the sample's regions (North, South…) are not places a map can draw, so no filled map
    expect(vTypes).not.toContain('filledMap');
    expect(vTypes).toContain('decomposition');
    expect(vTypes).toContain('waterfall');
    expect(vTypes).toContain('funnel');
    expect(vTypes).toContain('table');
  });
});


