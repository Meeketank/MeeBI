import { it, expect, describe } from 'vitest';
import { sampleWorkbook } from '../../io/sample';
import { CalcEngine } from '../calc';
import { exportXlsx, exportCsv } from '../../io/exporter';
import { importSpreadsheet, importCsv, mergeImport } from '../../io/importer';
import { legacyTankToWorkbook } from '../../io/persist';
import { createWorkbook } from '../workbook';
import { formatValue } from '../format';

it('round-trips the sample workbook through .xlsx', async () => {
  const wb = sampleWorkbook();
  const eng = new CalcEngine(wb);
  const blob = await exportXlsx(wb, eng);
  const buf = new Uint8Array(await blob.arrayBuffer());
  const res = importSpreadsheet(buf);
  expect(res.sheets.map(s => s.name).slice(0, 3)).toEqual(['Sales', 'Customers', 'Products']);
  // each pivot comes along as its own sheet (an Excel PivotTable with its numbers)
  expect(res.sheets.slice(3).map(s => s.name)).toEqual(wb.pivots.map(p => expect.stringMatching(new RegExp('^Pivot ' + p.name.slice(0, 5)))));
  const back = mergeImport(createWorkbook(), res, true);
  const eng2 = new CalcEngine(back);
  const s0 = back.sheets[0];
  // structured refs were rewritten to A1 refs and still compute the same values
  expect(String(s0.rows[1][6])).toMatch(/^=E2\*XLOOKUP\(D2,Products!\$A\$2:\$A\$9/);
  for (let r = 1; r <= 5; r++) expect(eng2.getValue(s0.id, r, 6)).toBe(eng.getValue(wb.sheets[0].id, r, 6));
  expect(back.tables.filter(t => back.sheets.findIndex(s => s.id === t.sheetId) < 3).length).toBe(3);
  expect(s0.colStyles[1]?.nf ?? s0.styles['1:1']?.nf).toMatch(/yy/);
});

it('imports CSV with types, formats and a table', () => {
  const res = importCsv('Date,Region,Amount,Rate\n13/01/2025,North,"1,200.50",5%\n14/01/2025,South,300,10%\n', 'data', 'mdy');
  const wb = mergeImport(createWorkbook(), res, true);
  const s = wb.sheets[0];
  expect(s.rows[1][0]).toBe(45670);           // day-first detected from 13/01
  expect(s.rows[1][2]).toBe(1200.5);
  expect(s.rows[2][3]).toBe(0.1);
  expect(s.colStyles[0]?.nf).toBe('dd-mm-yyyy');
  expect(wb.tables[0].name).toBe('data');
  const eng = new CalcEngine(wb);
  expect(exportCsv(s, eng).split('\r\n')[1]).toBe('2025-01-13,North,1200.5,0.05');
});

it('converts legacy .tank workspaces', () => {
  const { wb } = legacyTankToWorkbook({ allCleanedTables: { Sales_T1: { headers: ['A', 'B'], rows: [{ A: 'x', B: '12' }, { A: 'y', B: 3 }] } } });
  expect(wb.sheets[0].name).toBe('Sales');
  expect(wb.sheets[0].rows[1]).toEqual(['x', 12]);
  expect(wb.tables).toHaveLength(1);
});

it('round-trips notes, links, data validation and names through .xlsx', async () => {
  const wb = createWorkbook();
  const s = wb.sheets[0];
  s.rows = [['Status', 'Site'], ['Open', 'example.com']];
  s.notes = { '1:0': 'Check with finance' };
  s.links = { '1:1': 'https://example.com' };
  s.validations = [
    { id: 'v1', range: { r1: 1, c1: 0, r2: 9, c2: 0 }, rule: { kind: 'list', source: 'Open,Closed' }, allowBlank: true, strict: true, errorMessage: 'Pick from the list' },
    { id: 'v2', range: { r1: 1, c1: 2, r2: 9, c2: 2 }, rule: { kind: 'whole', op: 'between', v1: '1', v2: '10' }, allowBlank: true, strict: false },
  ];
  wb.names = [{ name: 'Statuses', ref: 'Sheet1!$A$2:$A$10' }];
  const blob = await exportXlsx(wb, new CalcEngine(wb));
  const res = importSpreadsheet(new Uint8Array(await blob.arrayBuffer()));
  const back = mergeImport(createWorkbook(), res, true);
  const b = back.sheets[0];
  expect(b.notes?.['1:0']).toContain('Check with finance');
  expect(b.links?.['1:1']).toMatch(/^https:\/\/example\.com/);
  const list = b.validations?.find(v => v.rule.kind === 'list');
  expect(list?.rule).toEqual({ kind: 'list', source: 'Open,Closed' });
  expect(list?.range).toMatchObject({ r1: 1, c1: 0, r2: 9, c2: 0 });
  expect(list?.strict).toBe(true);
  const whole = b.validations?.find(v => v.rule.kind === 'whole');
  expect(whole?.rule).toMatchObject({ op: 'between', v1: '1', v2: '10' });
  expect(whole?.strict).toBe(false);
  expect(back.names?.map(n => n.name)).toEqual(['Statuses']);
});

describe('autosave in row chunks', () => {
  it('rewrites only the chunks an edit touched', async () => {
    const { planRowChunks, ROW_CHUNK } = await import('../../io/persist');
    const { createWorkbook: mk, createSheet: sheetOf, setCells: set } = await import('../workbook');
    const rows = Array.from({ length: ROW_CHUNK * 3 + 10 }, (_, i) => [i, `r${i}`]);
    const wb0 = mk();
    const wb = { ...wb0, sheets: [sheetOf('Big', rows)] };
    const first = planRowChunks(wb, undefined, 'rows:x');
    expect(first.writes).toHaveLength(4);
    expect(first.manifest.sheets[0].rows).toEqual([]);
    expect(first.writes.flatMap(w => w.rows)).toEqual(wb.sheets[0].rows);
    // one edit in the third chunk
    const edited = { ...wb, sheets: [set(wb.sheets[0], [{ r: ROW_CHUNK * 2 + 5, c: 0, v: 'changed' }])] };
    const second = planRowChunks(edited, first.now, 'rows:x');
    expect(second.writes).toHaveLength(1);
    expect(second.writes[0].rows[5][0]).toBe('changed');
    expect(second.stale).toEqual([first.writes[2].key]);
    // nothing changed: nothing to write
    expect(planRowChunks(edited, second.now, 'rows:x').writes).toHaveLength(0);
  });
  it('saves a sheet with a cell in row 1,000,000,000 without storing the empty chunks in between', async () => {
    const { planRowChunks, EMPTY_CHUNK } = await import('../../io/persist');
    const { createWorkbook: mk, setCells: set } = await import('../workbook');
    const wb0 = mk();
    const wb = { ...wb0, sheets: [set(wb0.sheets[0], [{ r: 0, c: 0, v: 'near' }, { r: 999_999_999, c: 5, v: 'far' }])] };
    const plan = planRowChunks(wb, undefined, 'rows:far');
    // the new sheet's own blank rows fill the first chunks; past them only the far chunk is written
    expect(plan.writes.length).toBeLessThan(100);
    expect(plan.writes.at(-1)!.rows.at(-1)?.[5]).toBe('far');
    const keys = (plan.manifest.sheets[0] as { rowChunks?: string[] }).rowChunks!;
    expect(keys).toHaveLength(500_000);
    expect(keys.filter(k => k !== EMPTY_CHUNK)).toHaveLength(plan.writes.length);
    expect(planRowChunks(wb, plan.now, 'rows:far').writes).toHaveLength(0);
  });
});

it('shows CSV dates typed day first as dd-mm-yyyy, never yyyy-mm-dd', () => {
  const res = importCsv('Joined,Left\n05-03-2024,07-08-24\n15-11-2023,09-01-25\n', 'dates', 'dmy');
  const s = mergeImport(createWorkbook(), res, true).sheets[0];
  expect(s.colStyles[0]?.nf).toBe('dd-mm-yyyy');
  expect(s.colStyles[1]?.nf).toBe('dd-mm-yy');
  expect(formatValue(s.rows[1][0] as number, s.colStyles[0]!.nf).text).toBe('05-03-2024');
});
