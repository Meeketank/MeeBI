import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { createWorkbook, setCells } from '../workbook';
import type { Raw, Workbook } from '../types';
import { isError } from '../types';
import { seriesFor, detectSeries, fillModesFor } from '../fill';
import { pasteSpecial, type CopiedBlock } from '../paste';
import { findAll, replaceAll, findPattern, type FindOptions } from '../findReplace';
import { formulaSpans, matchingBracket, prettyFormula, compactFormula } from '../formula/pretty';
import { parse, shiftFormula } from '../formula/parser';
import { dateToSerial, serialToParts } from '../values';
import { checkValidation, errorStyleOf } from '../validation';
import { useStore } from '../../store/store';
import { fitTargets } from '../../ui/grid/autofit';

function wbWith(rows: Raw[][]): Workbook {
  const wb = createWorkbook();
  wb.sheets[0] = { ...wb.sheets[0], rows };
  return wb;
}

describe('dynamic arrays', () => {
  it('reads a whole spill with A1#', () => {
    const wb = wbWith([['=SEQUENCE(4)', '=SUM(A1#)', '=ROWS(A1#)', '=A1#*10']]);
    const eng = new CalcEngine(wb);
    const sid = wb.sheets[0].id;
    expect(eng.getValue(sid, 0, 1)).toBe(10);
    expect(eng.getValue(sid, 0, 2)).toBe(4);
    expect(eng.getValue(sid, 3, 3)).toBe(40);   // the A1#*10 result spills too
  });

  it('follows a spill that grows or shrinks', () => {
    let wb = wbWith([[3, '=SUM(B2#)'], [null, '=SEQUENCE(A1)']]);
    const eng = new CalcEngine(wb);
    const sid = wb.sheets[0].id;
    expect(eng.getValue(sid, 0, 1)).toBe(6);
    wb = { ...wb, sheets: [setCells(wb.sheets[0], [{ r: 0, c: 0, v: 5 }])] };
    eng.update(wb);
    expect(eng.getValue(sid, 0, 1)).toBe(15);
  });

  it('gives #REF! for A1# when nothing spills there', () => {
    const wb = wbWith([[7, '=SUM(A1#)']]);
    const eng = new CalcEngine(wb);
    const v = eng.getValue(wb.sheets[0].id, 0, 1);
    expect(isError(v) && v.code).toBe('#REF!');
  });

  it('keeps the # when formulas are moved', () => {
    expect(shiftFormula('=SUM(A1#)', 2, 1)).toBe('=SUM(B3#)');
    expect(() => parse('A1#+B2')).not.toThrow();
    expect(() => parse('IFERROR(A1,#N/A)')).not.toThrow();
  });

  it('applies implicit intersection with @', () => {
    const wb = wbWith([[1, '=@A1:A3'], [2, '=@A1:A3'], [3, '=@A1:A3'], [null, '=@A1:A3']]);
    const eng = new CalcEngine(wb);
    const sid = wb.sheets[0].id;
    expect(eng.getValue(sid, 1, 1)).toBe(2);
    expect(eng.getValue(sid, 2, 1)).toBe(3);
    const v = eng.getValue(sid, 3, 1);
    expect(isError(v) && v.code).toBe('#VALUE!');
  });

  it('spills SUMIFS and COUNTIFS when the criteria are a spill', () => {
    const wb = wbWith([
      ['East', 10, null, '=UNIQUE(A1:A4)', '=SUMIFS(B1:B4,A1:A4,D1#)', '=COUNTIF(A1:A4,D1#)'],
      ['West', 5], ['East', 7], ['North', 1],
    ]);
    const eng = new CalcEngine(wb);
    const sid = wb.sheets[0].id;
    expect([0, 1, 2].map(r => eng.getValue(sid, r, 4))).toEqual([17, 5, 1]);
    expect([0, 1, 2].map(r => eng.getValue(sid, r, 5))).toEqual([2, 1, 1]);
  });

  it('reports what blocks a #SPILL!', () => {
    const wb = wbWith([['=SEQUENCE(3,2)'], [null, 'x'], [5]]);
    const eng = new CalcEngine(wb);
    const sid = wb.sheets[0].id;
    const v = eng.getValue(sid, 0, 0);
    expect(isError(v) && v.code).toBe('#SPILL!');
    expect(eng.blockedRangeAt(sid, 0, 0)).toEqual({ r1: 0, c1: 0, r2: 2, c2: 1 });
    expect(eng.spillBlockers(sid, 0, 0)).toEqual([{ r: 1, c: 1 }, { r: 2, c: 0 }]);
  });

  it('runs the dynamic array, lookup, text and LAMBDA functions', () => {
    const rows: Raw[][] = [['Region', 'Units'], ['North', 10], ['South', 5], ['North', 7], ['East', 3]];
    const eng = new CalcEngine(wbWith(rows));
    const sid = eng.wb.sheets[0].id;
    const ev = (f: string) => { const v = eng.evaluateFormula(f, sid, 40, 40) as unknown; return v && typeof v === 'object' && 'rows' in v ? (v as { rows: unknown[][] }).rows : v; };
    expect(ev('=FILTER(A2:A5,B2:B5>4)')).toEqual([['North'], ['South'], ['North']]);
    expect(ev('=UNIQUE(A2:A5)')).toEqual([['North'], ['South'], ['East']]);
    expect(ev('=SORT(B2:B5,1,-1)')).toEqual([[10], [7], [5], [3]]);
    expect(ev('=SORTBY(A2:A5,B2:B5,1)')).toEqual([['East'], ['South'], ['North'], ['North']]);
    expect(ev('=SEQUENCE(2,2,0,5)')).toEqual([[0, 5], [10, 15]]);
    expect(ev('=XLOOKUP("North",A2:A5,B2:B5,,0,-1)')).toBe(7);
    expect(ev('=XLOOKUP("So*",A2:A5,B2:B5,,2)')).toBe(5);
    expect(ev('=XMATCH("East",A2:A5)')).toBe(4);
    expect(ev('=TEXTSPLIT("a,b;c,d",",",";")')).toEqual([['a', 'b'], ['c', 'd']]);
    expect(ev('=TEXTBEFORE("x-y-z","-",-1)')).toBe('x-y');
    expect(ev('=TEXTAFTER("x-y-z","-")')).toBe('y-z');
    expect(ev('=REDUCE(0,B2:B5,LAMBDA(a,b,a+b))')).toBe(25);
    expect(ev('=SCAN(0,B2:B5,LAMBDA(a,b,a+b))')).toEqual([[10], [15], [22], [25]]);
    expect(ev('=MAKEARRAY(2,3,LAMBDA(r,c,r*c))')).toEqual([[1, 2, 3], [2, 4, 6]]);
    expect(ev('=BYCOL(B2:B5,LAMBDA(c,MAX(c)))')).toEqual([[10]]);
    expect(ev('=MAP(B2:B3,LAMBDA(x,x*2))')).toEqual([[20], [10]]);
  });
});

describe('fill series', () => {
  const take = (f: ((i: number) => Raw) | null, n: number) => (f ? Array.from({ length: n }, (_, i) => f(i)) : null);
  it('copies a single number by default but counts with Fill Series', () => {
    expect(take(seriesFor([5], 'auto', false), 3)).toBeNull();
    expect(take(seriesFor([5], 'series', false), 3)).toEqual([6, 7, 8]);
    expect(take(seriesFor([5], 'series', false, -1), 2)).toEqual([4, 3]);
    expect(take(seriesFor([1, 3], 'auto', false), 3)).toEqual([5, 7, 9]);
    expect(take(seriesFor(['Item 9'], 'auto', false), 2)).toEqual(['Item 10', 'Item 11']);
  });
  it('fills weekdays, months and years from dates', () => {
    const fri = dateToSerial(2026, 10, 2);   // a Friday
    const days = take(seriesFor([fri], 'weekdays', true), 3)!.map(v => serialToParts(v as number));
    expect(days.map(d => d.dow)).toEqual([1, 2, 3]);
    const jan31 = dateToSerial(2026, 1, 31);
    expect(take(seriesFor([jan31], 'months', true), 2)!.map(v => { const p = serialToParts(v as number); return `${p.m}-${p.d}`; })).toEqual(['2-28', '3-31']);
    expect(take(seriesFor([jan31], 'years', true), 1)!.map(v => serialToParts(v as number).y)).toEqual([2027]);
    const q = [dateToSerial(2026, 1, 15), dateToSerial(2026, 4, 15)];
    expect(take(seriesFor(q, 'months', true), 1)!.map(v => serialToParts(v as number).m)).toEqual([7]);
  });
  it('extends linear and growth trends', () => {
    const lin = take(seriesFor([1, 2, 4], 'linear', false), 2) as number[];
    expect(lin[0]).toBeCloseTo(16 / 3, 9);
    expect(lin[1]).toBeCloseTo(41 / 6, 9);
    const g = take(seriesFor([2, 4, 8], 'growth', false), 2) as number[];
    expect(g[0]).toBeCloseTo(16, 6);
    expect(g[1]).toBeCloseTo(32, 6);
  });
  it('offers date choices only for dates', () => {
    expect(fillModesFor([1], true)).toContain('weekdays');
    expect(fillModesFor([1, 2], false)).toContain('growth');
    expect(fillModesFor(['a'], false)).not.toContain('months');
    expect(detectSeries(['Mon', 'Tue'])!(0)).toBe('Wed');
  });
  it('fills through the store with a chosen mode', () => {
    const s = useStore.getState();
    s.newWorkbook();
    const sid = useStore.getState().activeSheetId;
    useStore.getState().setCellInput(sid, 0, 0, '10');
    useStore.getState().autoFill(sid, { r1: 0, c1: 0, r2: 0, c2: 0 }, { r1: 1, c1: 0, r2: 3, c2: 0 }, 'series');
    const sh = useStore.getState().wb.sheets.find(x => x.id === sid)!;
    expect([1, 2, 3].map(r => sh.rows[r]?.[0])).toEqual([11, 12, 13]);
    useStore.getState().styleRange(sid, { r1: 0, c1: 0, r2: 0, c2: 0 }, { b: true });
    useStore.getState().autoFill(sid, { r1: 0, c1: 0, r2: 0, c2: 0 }, { r1: 1, c1: 0, r2: 1, c2: 0 }, 'formats');
    const sh2 = useStore.getState().wb.sheets.find(x => x.id === sid)!;
    expect(sh2.rows[1]?.[0]).toBe(11);
    expect(sh2.styles['1:0']?.b).toBe(true);
  });
});

describe('paste special', () => {
  const block = (rows: Raw[][], extra: Partial<CopiedBlock> = {}): CopiedBlock => ({
    sheetId: 'src', sheetName: 'Data', range: { r1: 0, c1: 0, r2: rows.length - 1, c2: rows[0].length - 1 },
    rows, values: rows, styles: rows.map(r => r.map(() => undefined)), notes: rows.map(r => r.map(() => undefined)), comments: rows.map(r => r.map(() => undefined)),
    validations: [], colWidths: rows[0].map(() => undefined), ...extra,
  });
  const target = () => createWorkbook().sheets[0];

  it('adds, multiplies and divides into what is there', () => {
    const t = setCells(target(), [{ r: 0, c: 0, v: 10 }, { r: 1, c: 0, v: '=B9' }, { r: 2, c: 0, v: 'text' }]);
    const add = pasteSpecial(t, 0, 0, block([[5], [2], [3]]), { what: 'values', op: 'add', skipBlanks: false, transpose: false });
    expect(add.rows[0][0]).toBe(15);
    expect(add.rows[1][0]).toBe('=(B9)+2');
    expect(add.rows[2][0]).toBe('text');
    const mul = pasteSpecial(t, 0, 0, block([[3]]), { what: 'values', op: 'multiply', skipBlanks: false, transpose: false });
    expect(mul.rows[0][0]).toBe(30);
    const div = pasteSpecial(t, 0, 0, block([[0]]), { what: 'values', op: 'divide', skipBlanks: false, transpose: false });
    expect(div.rows[0][0]).toBe('=10/0');
  });

  it('skips blanks and transposes', () => {
    const t = setCells(target(), [{ r: 0, c: 1, v: 'keep' }]);
    const out = pasteSpecial(t, 0, 0, block([[1, null, 3]]), { what: 'all', op: 'none', skipBlanks: true, transpose: false });
    expect(out.rows[0]).toEqual([1, 'keep', 3]);
    const tr = pasteSpecial(target(), 0, 0, block([[1, 2, 3]]), { what: 'all', op: 'none', skipBlanks: false, transpose: true });
    expect([0, 1, 2].map(r => tr.rows[r]?.[0])).toEqual([1, 2, 3]);
  });

  it('pastes formulas moved, values, formats, notes, validation and widths separately', () => {
    const b = block([['=A1*2', 'x']], {
      range: { r1: 0, c1: 1, r2: 0, c2: 2 }, values: [[8, 'x']],
      styles: [[{ b: true, nf: '0.00', bd: { b: '#000' } }, undefined]], notes: [[undefined, 'hello']],
      validations: [{ id: 'v', range: { r1: 0, c1: 0, r2: 0, c2: 0 }, rule: { kind: 'whole', op: 'gt', v1: '0' }, allowBlank: true, strict: true }],
      colWidths: [140, undefined],
    });
    const f = pasteSpecial(target(), 3, 1, b, { what: 'formulas', op: 'none', skipBlanks: false, transpose: false });
    expect(f.rows[3][1]).toBe('=A4*2');
    expect(f.styles['3:1']).toBeUndefined();
    const v = pasteSpecial(target(), 3, 1, b, { what: 'valuesAndNumberFormats', op: 'none', skipBlanks: false, transpose: false });
    expect(v.rows[3][1]).toBe(8);
    expect(v.styles['3:1']).toEqual({ nf: '0.00' });
    const nb = pasteSpecial(target(), 3, 1, b, { what: 'allExceptBorders', op: 'none', skipBlanks: false, transpose: false });
    expect(nb.styles['3:1']?.bd).toBeUndefined();
    expect(nb.styles['3:1']?.b).toBe(true);
    const n = pasteSpecial(target(), 3, 1, b, { what: 'notes', op: 'none', skipBlanks: false, transpose: false });
    expect(n.notes?.['3:2']).toBe('hello');
    expect(n.rows[3]?.[1] ?? null).toBeNull();
    const dv = pasteSpecial(target(), 3, 1, b, { what: 'validation', op: 'none', skipBlanks: false, transpose: false });
    expect(dv.validations?.[0].range).toEqual({ r1: 3, c1: 1, r2: 3, c2: 1 });
    const w = pasteSpecial(target(), 3, 4, b, { what: 'colWidths', op: 'none', skipBlanks: false, transpose: false });
    expect(w.colWidths[4]).toBe(140);
    const link = pasteSpecial(target(), 0, 0, b, { what: 'all', op: 'none', skipBlanks: false, transpose: false, link: true });
    expect(link.rows[0]).toEqual(['=Data!B1', '=Data!C1']);
  });
});

describe('find and replace', () => {
  const wb = () => {
    const w = createWorkbook();
    w.sheets[0] = { ...w.sheets[0], name: 'One', rows: [['INV-0001', 'inv-22'], ['=UPPER("abc")', 'Total'], ['Ref 77', null]], notes: { '0:0': 'check invoice' } };
    w.sheets.push({ ...w.sheets[0], id: 'two', name: 'Two', rows: [['INV-0009']], notes: {}, comments: { '0:0': { id: 'c', replies: [{ id: 'r', author: 'A', text: 'invoice is late', at: 0 }] } } });
    return w;
  };
  const opts = (o: Partial<FindOptions> = {}): FindOptions => ({ matchCase: false, whole: false, regex: false, scope: 'sheet', lookIn: 'formulas', sheetId: wb().sheets[0].id, selection: { r1: 0, c1: 0, r2: 0, c2: 0 }, ...o });

  it('searches with regular expressions across the workbook', () => {
    const w = wb();
    const eng = new CalcEngine(w);
    const hits = findAll(w, '^INV-\\d{4}$', opts({ regex: true, matchCase: true, scope: 'workbook', sheetId: w.sheets[0].id }), (s, r, c) => eng.getValue(s, r, c));
    expect(Array.isArray(hits) && hits.map(h => `${h.sheetName}!${h.r}:${h.c}`)).toEqual(['One!0:0', 'Two!0:0']);
    expect(typeof findPattern('(', { regex: true, matchCase: false, whole: false })).toBe('string');
  });

  it('looks in shown values, formulas, or notes and comments', () => {
    const w = wb();
    const eng = new CalcEngine(w);
    const gv = (s: string, r: number, c: number) => eng.getValue(s, r, c);
    const sid = w.sheets[0].id;
    expect((findAll(w, 'ABC', opts({ lookIn: 'values', sheetId: sid }), gv) as unknown[]).length).toBe(1);
    expect((findAll(w, 'UPPER', opts({ lookIn: 'values', sheetId: sid }), gv) as unknown[]).length).toBe(0);
    expect((findAll(w, 'UPPER', opts({ lookIn: 'formulas', sheetId: sid }), gv) as unknown[]).length).toBe(1);
    const notes = findAll(w, 'invoice', opts({ lookIn: 'notes', scope: 'workbook', sheetId: sid }), gv) as { where: string }[];
    expect(notes.map(h => h.where)).toEqual(['note', 'comment']);
  });

  it('replaces with groups, within the selection only', () => {
    const w = wb();
    const sid = w.sheets[0].id;
    const res = replaceAll(w, 'INV-(\\d+)', 'Invoice $1', opts({ regex: true, scope: 'selection', sheetId: sid, selection: { r1: 0, c1: 0, r2: 2, c2: 0 } }));
    expect(res.count).toBe(1);
    expect(res.wb.sheets[0].rows[0]).toEqual(['Invoice 0001', 'inv-22']);
    expect(res.wb.sheets[1].rows[0][0]).toBe('INV-0009');
    const whole = replaceAll(w, 'total', 'Sum', opts({ whole: true, sheetId: sid }));
    expect(whole.wb.sheets[0].rows[1][1]).toBe('Sum');
    const n = replaceAll(w, 'late', 'on time', opts({ lookIn: 'notes', scope: 'workbook', sheetId: sid }));
    expect(n.wb.sheets[1].comments?.['0:0'].replies[0].text).toBe('invoice is on time');
  });
});

describe('formula bar', () => {
  it('colours tokens and pairs brackets', () => {
    const sp = formulaSpans('=SUM(A1:B2,IF(C1>0,"x",1))');
    expect(sp.find(s => s.kind === 'fn')?.text).toBe('SUM');
    expect(sp.filter(s => s.kind === 'ref').map(s => s.text)).toEqual(['A1:B2', 'C1']);
    expect(sp.find(s => s.kind === 'str')?.text).toBe('"x"');
    const parens = sp.filter(s => s.kind === 'paren');
    expect(parens.map(p => p.depth)).toEqual([0, 1, 1, 0]);
    expect(matchingBracket(sp, 5)).toEqual([4, 25]);
    expect(formulaSpans('=SUM((A1').filter(s => s.kind === 'paren').every(p => p.depth === -1)).toBe(true);
    expect(formulaSpans('="abc').some(s => s.kind === 'plain')).toBe(true);
  });
  it('lays a long formula out over lines and back', () => {
    const f = '=LET(total,SUM(Sales[Amount]),count,COUNTA(Sales[Region]),IF(count=0,0,total/count))';
    const pretty = prettyFormula(f);
    expect(pretty.split('\n').length).toBeGreaterThan(3);
    expect(compactFormula(pretty)).toBe(f);
    expect(prettyFormula('=SUM(A1:A3)')).toBe('=SUM(A1:A3)');
    const eng = new CalcEngine(wbWith([[1], [2], [3], [prettyFormula('=IF(SUM(A1:A3)>5,"a long label to break the line","another long label here")')]]));
    expect(eng.getValue(eng.wb.sheets[0].id, 3, 0)).toBe('a long label to break the line');
  });
});

describe('grid helpers', () => {
  it('fits every column of every Ctrl+click block', () => {
    expect(fitTargets(1, 0, 1, [[4, 5]])).toEqual([0, 1, 4, 5]);
    expect(fitTargets(4, 0, 1, [[4, 5]])).toEqual([0, 1, 4, 5]);
    expect(fitTargets(7, 0, 1, [[4, 5]])).toEqual([7]);
  });
  it('validates times and knows the alert style', () => {
    const wb = createWorkbook();
    const eng = new CalcEngine(wb);
    const dv = { id: 'd', range: { r1: 0, c1: 0, r2: 0, c2: 0 }, rule: { kind: 'time' as const, op: 'between' as const, v1: '09:00', v2: '17:00' }, allowBlank: true, strict: false, errorStyle: 'information' as const };
    expect(checkValidation(dv, 0.5, eng, wb.sheets[0].id, 0, 0)).toBeNull();
    expect(checkValidation(dv, 0.9, eng, wb.sheets[0].id, 0, 0)).toMatch(/time/);
    expect(errorStyleOf(dv)).toBe('information');
    expect(errorStyleOf({ ...dv, errorStyle: undefined, strict: true })).toBe('stop');
  });
  it('keeps threaded comments with replies, resolve and delete', () => {
    useStore.getState().newWorkbook();
    const sid = useStore.getState().activeSheetId;
    useStore.getState().addComment(sid, 2, 1, 'Is this right?');
    useStore.getState().replyComment(sid, 2, 1, 'Yes, checked.');
    useStore.getState().resolveComment(sid, 2, 1, true);
    let th = useStore.getState().wb.sheets.find(x => x.id === sid)!.comments!['2:1'];
    expect(th.replies.map(r => r.text)).toEqual(['Is this right?', 'Yes, checked.']);
    expect(th.resolved).toBe(true);
    useStore.getState().insertRows(0, 1);
    th = useStore.getState().wb.sheets.find(x => x.id === sid)!.comments!['3:1'];
    expect(th).toBeDefined();
    useStore.getState().clearRange(sid, { r1: 3, c1: 1, r2: 3, c2: 1 }, 'notes');
    expect(useStore.getState().wb.sheets.find(x => x.id === sid)!.comments!['3:1']).toBeUndefined();
  });
  it('applies formatting to every Ctrl+click block', () => {
    useStore.getState().newWorkbook();
    const sid = useStore.getState().activeSheetId;
    useStore.getState().select(sid, { r: 0, c: 0 });
    useStore.getState().addSelection(sid, { r: 4, c: 3 }, { r: 5, c: 3 });
    useStore.getState().styleSelection({ b: true });
    const st = useStore.getState().wb.sheets.find(x => x.id === sid)!.styles;
    expect([st['0:0']?.b, st['4:3']?.b, st['5:3']?.b, st['1:0']?.b]).toEqual([true, true, true, undefined]);
  });
});
