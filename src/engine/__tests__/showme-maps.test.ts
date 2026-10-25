import { describe, it, expect } from 'vitest';
import { showMe } from '../showMe';
import { recommendDashboards } from '../recommend';
import { profileTable } from '../understand';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { PBI_VISUAL, buildPowerBiProject } from '../../io/powerbi';
import { validatePbip } from '../../io/pbiValidate';
import type { Workbook, Raw, Visual, VisualType, FieldRef } from '../types';

function wbOf(rows: Raw[][]): Workbook {
  const sheet = { id: 's1', name: 'Data', rows, styles: {}, colStyles: {}, colWidths: {}, rowHeights: {}, hiddenCols: {}, hiddenRows: {}, merges: [], freeze: { rows: 0, cols: 0 }, condFormats: [], rowCount: rows.length + 5, colCount: rows[0].length + 2 };
  return {
    id: 'w', name: 'T', sheets: [sheet], relationships: [], measures: [], reports: [], pivots: [], version: 2,
    tables: [{ id: 't1', name: 'Orders', sheetId: 's1', headerRow: 0, c1: 0, c2: rows[0].length - 1, endRow: rows.length - 1 }],
    settings: { dateOrder: 'dmy', currency: '$', locale: 'en-US' },
  };
}

const countries = ['France', 'Germany', 'India', 'Brazil', 'Japan', 'Canada', 'Kenya', 'Mexico'];
const rows: Raw[][] = [['Country', 'Segment', 'Order Date', 'Amount', 'Lat', 'Long']];
for (let i = 0; i < 160; i++) {
  rows.push([countries[i % countries.length], ['Retail', 'Online', 'Trade'][i % 3], 45000 + i * 3, 100 + ((i * 37) % 90), 10 + (i % 40), -20 + (i % 60)]);
}
const wb = wbOf(rows);
wb.sheets[0].colStyles = { 2: { nf: 'yyyy-mm-dd' } };
const model = new Model(wb, new CalcEngine(wb));
const f = (column: string): FieldRef => ({ table: 't1', column });

describe('reading places in a table', () => {
  it('marks the country column and the coordinates', () => {
    const p = profileTable(model, wb.tables[0])!;
    expect(p.places.map(c => c.name)).toEqual(['Country']);
    expect(p.coords?.lat.name).toBe('Lat');
    expect(p.coords?.lon.name).toBe('Long');
    expect(p.measures.map(c => c.name)).not.toContain('Lat');
  });
});

describe('show me', () => {
  it('ranks a map first for a number by country', () => {
    const s = showMe(model, [f('Amount'), f('Country')]);
    expect(s[0].type).toBe('filledMap');
    expect(s.map(x => x.type)).toContain('bar');
    for (let i = 1; i < s.length; i++) expect(s[i - 1].score).toBeGreaterThanOrEqual(s[i].score);
    expect(s.every(x => x.why.length > 0)).toBe(true);
  });
  it('offers spread charts for a number alone and a line for a date', () => {
    expect(showMe(model, [f('Amount')]).map(x => x.type)).toContain('histogram');
    expect(showMe(model, [f('Amount'), f('Order Date')])[0].type).toMatch(/line|area/);
  });
  it('places points by latitude and longitude', () => {
    expect(showMe(model, [f('Lat'), f('Long')]).map(x => x.type)).toContain('map');
  });
  it('returns nothing for no fields', () => {
    expect(showMe(model, [])).toEqual([]);
  });
});

describe('auto dashboards with places', () => {
  it('adds a map plan when the data has countries', () => {
    const where = recommendDashboards(wb, model).find(p => p.id === 'where');
    expect(where).toBeTruthy();
    expect(where!.visuals.some(v => v.type === 'filledMap')).toBe(true);
  });
});

describe('Power BI export of the new visuals', () => {
  /** The visual.json Power BI gets for one visual, and the notes of what did not carry over. */
  const exported = (v: Visual) => {
    const report = { id: 'r', name: 'Report', pages: [{ id: 'p', name: 'Page 1', visuals: [v], filters: [] }] };
    const out = buildPowerBiProject(wb, model, report, ['#2a78d6']);
    expect(validatePbip(out.entries).problems).toEqual([]);
    const e = out.entries.find(x => x.path.endsWith('/visual.json'))!;
    return { json: String(e.data), skipped: out.skipped };
  };
  const vis = (type: VisualType, extra: Partial<Visual> = {}): Visual => ({ id: 'v', type, layout: { x: 0, y: 0, w: 6, h: 6 }, category: [f('Country')], values: [{ ...f('Amount'), agg: 'sum' }], filters: [], format: {}, ...extra });
  it('has a Power BI visual for every type', () => {
    for (const t of ['filledMap', 'map', 'sankey', 'gantt', 'boxPlot', 'histogram', 'heatmap', 'bullet', 'radar', 'ribbon', 'keyInfluencers', 'qa'] as VisualType[]) expect(PBI_VISUAL[t]).toBeTruthy();
  });
  it('writes a filled map and a bubble map with their roles', () => {
    const filled = exported(vis('filledMap')).json;
    expect(filled).toMatch(/filledMap|azureMap/);
    expect(filled).toContain('Location');
    const bubble = exported(vis('map', { secondary: [f('Lat'), f('Long')] })).json;
    expect(bubble).toContain('Size');
  });
  it('turns the Q&A visual into a text box and says so', () => {
    const qa = exported(vis('qa', { format: { question: 'total amount by country' } }));
    expect(qa.json).toContain('textbox');
    expect(qa.json).toContain('total amount by country');
    expect(qa.skipped.join(' ')).toMatch(/Q&A/);
  });
  it('exports every new visual type to a project Power BI can open', () => {
    for (const t of ['sankey', 'gantt', 'boxPlot', 'histogram', 'heatmap', 'bullet', 'radar', 'ribbon', 'keyInfluencers'] as VisualType[]) expect(exported(vis(t, { series: f('Segment') })).json).toContain(PBI_VISUAL[t]);
  });
});
