import { describe, it, expect, beforeEach } from 'vitest';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { createWorkbook, createTable } from '../workbook';
import { translateEnglish } from '../../macros/english';
import { translateMore } from '../../macros/more-english';
import { runMacro } from '../../macros/runtime';
import { drillHierarchy, hierarchyFields, suggestHierarchies, resolveParams, paramsIn, perspectiveScope, calcTableGrid, describeRoleFilter } from '../modelExtras';
import { setViewAs } from '../../store/viewAs';
import type { Raw, Workbook, Visual } from '../types';

function load() {
  let wb: Workbook = createWorkbook('Shop');
  const rows: Raw[][] = [['Region', 'Country', 'City', 'Product', 'Owner', 'Amount']];
  const geo: [string, string, string][] = [['Europe', 'UK', 'London'], ['Europe', 'UK', 'Leeds'], ['Europe', 'France', 'Paris'], ['Asia', 'India', 'Pune'], ['Asia', 'India', 'Delhi'], ['Asia', 'Japan', 'Osaka']];
  geo.forEach(([r, c, city], i) => {
    rows.push([r, c, city, 'Fan', i % 2 ? 'ben@x.com' : 'asha@x.com', 100 + i * 10]);
    rows.push([r, c, city, 'Lamp', 'asha@x.com', 50]);
  });
  wb.sheets[0] = { ...wb.sheets[0], name: 'Sales', rows };
  wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: rows.length - 1, c2: 5 }, 'Sales').wb;
  wb = { ...wb, measures: [{ id: 'm1', name: 'Total', tableId: wb.tables[0].id, formula: 'SUM(Sales[Amount])' }, { id: 'm2', name: 'Orders', tableId: wb.tables[0].id, formula: 'COUNTROWS(Sales)' }] };
  useStore.getState().openWorkbook(wb);
  setViewAs();
  return wb.tables[0].id;
}

const say = async (sentence: string) => {
  const s = useStore.getState();
  const p = translateEnglish(sentence, s.wb.sheets.map(x => x.name));
  expect(p.problems, sentence).toEqual([]);
  expect(p.steps.length, sentence).toBeGreaterThan(0);
  const r = await runMacro({ name: 't', code: p.code });
  expect(r.error ?? '', sentence).toBe('');
};
const st = useStore.getState;

describe('hierarchies', () => {
  let tid = '';
  beforeEach(() => { tid = load(); });

  it('finds the natural hierarchy in the data', () => {
    const found = suggestHierarchies(st().model);
    expect(found).toEqual([{ tableId: tid, name: 'Region hierarchy', levels: ['Region', 'Country', 'City'] }]);
  });

  it('is made in plain English and drills one level at a time', async () => {
    await say('add a hierarchy called Geography with Region, Country and City');
    const h = st().wb.hierarchies![0];
    expect(h).toMatchObject({ name: 'Geography', tableId: tid, levels: ['Region', 'Country', 'City'] });
    const top = hierarchyFields(h)[0];
    expect(top).toEqual({ table: tid, column: 'Region', hier: h.id });
    const d1 = drillHierarchy(st().wb, top, ['sasia'])!;
    expect(d1.category.column).toBe('Country');
    expect(d1.filters).toEqual([{ field: { table: tid, column: 'Region' }, values: ['sasia'] }]);
    expect(d1.more).toBe(true);
    const d2 = drillHierarchy(st().wb, top, ['sasia', 'sindia'])!;
    expect(d2.category.column).toBe('City');
    expect(d2.more).toBe(false);
  });

  it('"find hierarchies" makes them all', async () => {
    await say('find hierarchies');
    expect(st().wb.hierarchies?.map(h => h.levels.join('>'))).toEqual(['Region>Country>City']);
  });
});

describe('roles and View as', () => {
  beforeEach(() => { load(); });

  it('a role sees only its rows, in every measure, until View as stops', async () => {
    expect(st().model.evalMeasure('[Total]', [])).toBe(1050);
    await say('make a role Europe team that only sees Region Europe');
    expect(describeRoleFilter(st().wb.roles![0].filters[st().wb.tables[0].id])).toBe('Region is Europe');
    await say('view as Europe team');
    // Europe rows: 100 + 110 + 120 and three lamps
    expect(st().model.evalMeasure('[Total]', [])).toBe(480);
    // ALL cannot see past the role
    expect(st().model.evalMeasure('CALCULATE([Total], ALL(Sales))', [])).toBe(480);
    await say('stop viewing as');
    expect(st().model.evalMeasure('[Total]', [])).toBe(1050);
  });

  it('a role can show each person their own rows', async () => {
    await say('add a role Owners that sees their own rows by Owner');
    await say('view as Owners as ben@x.com');
    expect(st().model.evalMeasure('[Orders]', [])).toBe(3);
    setViewAs();
  });

  it('a role can use a DAX filter', async () => {
    await say('add a role Big with the filter Sales[Amount] >= 120');
    await say('view as Big');
    expect(st().model.evalMeasure('[Orders]', [])).toBe(4);
    setViewAs();
  });
});

describe('field parameters, perspectives, folders and calculated tables', () => {
  let tid = '';
  beforeEach(() => { tid = load(); });

  it('a field parameter swaps the field a visual shows', async () => {
    await say('add a field parameter called Breakdown for Region, Country and Product');
    const p = st().wb.fieldParams![0];
    expect(p.fields).toEqual([{ table: tid, column: 'Region' }, { table: tid, column: 'Country' }, { table: tid, column: 'Product' }]);
    const v = { category: [{ table: tid, column: 'Region', param: p.id }], values: [{ measure: 'm1' }] } as Pick<Visual, 'category' | 'values'>;
    expect(paramsIn(v, st().wb).map(x => x.name)).toEqual(['Breakdown']);
    expect(resolveParams(v, st().wb).category[0].column).toBe('Region');
    await say('switch the parameter Breakdown to Product');
    expect(resolveParams(v, st().wb).category[0].column).toBe('Product');
  });

  it('a perspective narrows the field list', async () => {
    await say('create a perspective Sales team with the Sales table');
    const ps = st().wb.perspectives![0];
    const scope = perspectiveScope(st().wb, ps.id);
    expect(scope.table(tid)).toBe(true);
    expect(scope.table('other')).toBe(false);
    expect(perspectiveScope(st().wb).table('other')).toBe(true);
  });

  it('display folders hold columns and measures', async () => {
    await say('put Total in the folder Money');
    await say('move the column City into the display folder Places');
    expect(st().wb.measures.find(m => m.name === 'Total')?.folder).toBe('Money');
    expect(st().wb.tables[0].columnFolders).toEqual({ City: 'Places' });
  });

  it('a calculated table is written to its own sheet and kept up to date', async () => {
    const grid = calcTableGrid(st().model, 'SUMMARIZECOLUMNS(Sales[Region], "Total", SUM(Sales[Amount]))');
    expect('grid' in grid && grid.grid[0]).toEqual(['Region', 'Total']);
    const sheetsBefore = st().wb.sheets.map(s => ({ id: s.id, rows: s.rows }));
    await say('add a calculated table Region totals = SUMMARIZECOLUMNS(Sales[Region], "Total", SUM(Sales[Amount]))');
    const t = st().wb.tables.find(x => x.name === 'Region_totals')!;
    expect(t.calcTable).toBeTruthy();
    expect(st().wb.calcTables?.[0].name).toBe('Region_totals');
    // the original sheet is not changed
    expect(st().wb.sheets.find(s => s.id === sheetsBefore[0].id)!.rows).toBe(sheetsBefore[0].rows);
    const ds = st().model.dataset(t.id)!;
    expect(ds.rowCount).toBe(2);
    await say('refresh the calculated tables');
    expect(st().model.dataset(st().wb.tables.find(x => x.name === 'Region_totals')!.id)!.rowCount).toBe(2);
    expect(calcTableGrid(st().model, 'NOPE(')).toHaveProperty('error');
  });
});

describe('the app in plain English', () => {
  beforeEach(() => { load(); useUi.setState({ dialog: null } as never); });
  const code = (s: string) => translateMore(s)?.code.split('\n').filter(l => l && !l.startsWith('//')).join('\n');

  it('opens the helpers', async () => {
    expect(code('open the help centre')).toBe('wb.app.help("");');
    expect(code('how do I make a pivot table?')).toBe('wb.app.help("make a pivot table");');
    expect(code('start the tour')).toBe('wb.app.tour();');
    expect(code('show keyboard shortcuts')).toBe('wb.app.shortcuts();');
    expect(code('show the undo history')).toBe('wb.app.history();');
    expect(code('open my automations')).toBe('wb.app.automations();');
    expect(code('turn on high contrast')).toBe('wb.app.highContrast(true);');
    expect(code('switch off high contrast mode')).toBe('wb.app.highContrast(false);');
    expect(code('open the HR sample')).toBe('await wb.app.sample("hr");');
    expect(code('load the sample workbook for inventory')).toBe('await wb.app.sample("inventory");');
    await say('show keyboard shortcuts');
    expect(useUi.getState().dialog?.kind).toBe('shortcuts');
    await say('how do I add a slicer');
    expect(useUi.getState().dialog?.kind).toBe('help');
  });

  it('leaves other sentences to the rest of the English reader', () => {
    expect(translateMore('sort by Amount')).toBeNull();
    expect(translateMore('make a chart of Amount by Region')).toBeNull();
  });
});
