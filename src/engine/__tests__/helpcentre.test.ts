import { describe, it, expect, beforeAll } from 'vitest';
import { useStore } from '../../store/store';
import { createWorkbook, createTable } from '../workbook';
import { translateEnglish } from '../../macros/english';
import { blockHeaders, blockValues } from '../../macros/block';
import { HELP_TOPICS, searchHelp } from '../helpTopics';
import { SAMPLES, sampleOf, sampleKind } from '../../io/samples';
import { Model } from '../model';
import { CalcEngine } from '../calc';
import type { Raw, Workbook } from '../types';

function load() {
  let wb: Workbook = createWorkbook('Help test');
  const rows: Raw[][] = [['Region', 'Country', 'City', 'Product', 'Status', 'Amount']];
  const geo = [['North', 'UK', 'Leeds'], ['North', 'UK', 'York'], ['South', 'France', 'Nice'], ['South', 'Spain', 'Seville']];
  geo.forEach(([r, c, city], i) => rows.push([r, c, city, i % 2 ? 'Fan' : 'Lamp', i % 2 ? 'Done' : 'Open', 100 * (i + 1)]));
  wb.sheets[0] = { ...wb.sheets[0], name: 'Sales', rows };
  wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: rows.length - 1, c2: 5 }, 'Sales').wb;
  useStore.getState().openWorkbook(wb);
}

describe('the help centre', () => {
  beforeAll(load);

  it('has a unique id, a title and steps for every topic', () => {
    const ids = HELP_TOPICS.map(t => t.id);
    expect(new Set(ids).size).toBe(ids.length);
    for (const t of HELP_TOPICS) { expect(t.title, t.id).toBeTruthy(); expect(t.steps.length, t.id).toBeGreaterThan(0); }
  });

  it('every English example is understood', () => {
    const s = useStore.getState();
    const sh = (n: string | null) => (n ? s.wb.sheets.find(x => x.name.toLowerCase() === n.toLowerCase()) : s.wb.sheets.find(x => x.id === s.activeSheetId)) ?? s.wb.sheets[0];
    const failed: string[] = [];
    for (const t of HELP_TOPICS) for (const say of t.say ?? []) {
      const p = translateEnglish(say, s.wb.sheets.map(x => x.name), n => blockHeaders(sh(n), s.wb.tables), n => blockValues(sh(n), s.wb.tables, (r, c) => s.engine.getValue(sh(n).id, r, c)));
      if (!p.steps.length || p.problems.length) failed.push(`${t.id}: ${say} (${p.problems.join('; ')})`);
    }
    expect(failed).toEqual([]);
  });

  it('finds topics from everyday questions', () => {
    expect(searchHelp('how do I make a pivot table?')[0].id).toBe('pivot');
    expect(searchHelp('row level security')[0].id).toBe('roles');
    expect(searchHelp('drill down')[0].id).toBe('hierarchies');
    expect(searchHelp('when a cell changes run something').map(t => t.id)).toContain('automations');
    expect(searchHelp('undo').map(t => t.id)[0]).toBe('undo');
    expect(searchHelp('').length).toBe(HELP_TOPICS.length);
    expect(searchHelp('zzqx')).toEqual([]);
  });
});

describe('sample workbooks', () => {
  it('each sample is made with related tables and working measures', () => {
    for (const s of SAMPLES) {
      const wb = sampleOf(s.kind);
      expect(wb.tables.length, s.kind).toBeGreaterThan(1);
      expect(wb.relationships.length, s.kind).toBeGreaterThan(0);
      const model = new Model(wb, new CalcEngine(wb));
      for (const m of wb.measures) {
        const v = model.evalMeasure(m, []);
        expect(typeof v, `${s.kind} ${m.name}`).toBe('number');
      }
    }
  });
  it('the same sample comes out the same every time', () => {
    expect(JSON.stringify(sampleOf('hr').sheets[0].rows)).toBe(JSON.stringify(sampleOf('hr').sheets[0].rows));
  });
  it('reads close words', () => {
    expect(sampleKind('staff')).toBe('hr');
    expect(sampleKind('stock')).toBe('inventory');
    expect(sampleKind('budget')).toBe('finance');
    expect(sampleKind('anything')).toBe('sales');
  });
});
