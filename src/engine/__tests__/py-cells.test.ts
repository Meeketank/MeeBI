import { describe, it, expect, beforeAll, afterEach } from 'vitest';
import path from 'node:path';
import { loadPyodide, type PyodideInterface } from 'pyodide';
import { CalcEngine } from '../calc';
import { createWorkbook, createSheet } from '../workbook';
import { Matrix } from '../formula/evaluator';
import { CellError, type Workbook, type Raw } from '../types';
import {
  xlRefs, normXlRef, pyAnswerResult, takePyCellJobs, putPyCellAnswer, whenPyCellsWanted, clearPyCellAnswers, type PyCellJob,
} from '../pyCells';
import { runPyCellIn, runPyVisualIn, setupPyodide } from '../../python/core';
import { pythonDataset } from '../../python/visual';
import { NO_MATPLOTLIB } from '../../python/messages';
import { toFileFormula, fromFileFormula } from '../../io/xlsxFormulas';
import { workbookToBlob, workbookFromFile } from '../../io/persist';
import type { QueryResult } from '../query';

let py: PyodideInterface;
beforeAll(async () => { py = await loadPyodide({ indexURL: path.resolve('node_modules/pyodide') + '/' }); setupPyodide(py); }, 60_000);

const DATA: Raw[][] = [
  ['Region', 'Units'],
  ['North', 5],
  ['South', 3],
  ['North', 2],
];

function book(extra: Record<string, Raw> = {}): { wb: Workbook; sid: string } {
  const rows = DATA.map(r => [...r]);
  for (const [a1, v] of Object.entries(extra)) {
    const c = a1.charCodeAt(0) - 65, r = +a1.slice(1) - 1;
    (rows[r] ??= [])[c] = v;
  }
  const sh = createSheet('Data', rows);
  return { wb: { ...createWorkbook('t'), sheets: [sh] }, sid: sh.id };
}

const flush = () => new Promise(r => setTimeout(r, 0));

afterEach(() => { whenPyCellsWanted(null); takePyCellJobs(); clearPyCellAnswers(); });

describe('=PY() cells: references and results', () => {
  it('finds every xl() reference in the code, once each', () => {
    const refs = xlRefs(`df = xl("A1:B4", headers=True)\nx = xl('$C$1')\ny = xl("a1:b4")\nz = xl("'My Sheet'!A1:A3", True)\nw = xl(r"Sales[#All]")`);
    expect(refs).toEqual([
      { text: 'A1:B4', key: 'a1:b4', headers: true },
      { text: '$C$1', key: 'c1', headers: false },
      { text: "'My Sheet'!A1:A3", key: "'my sheet'!a1:a3", headers: true },
      { text: 'Sales[#All]', key: 'sales[#all]', headers: false },
    ]);
    expect(normXlRef(' Data!$A$1:$B$2 ')).toBe('data!a1:b2');
    expect(xlRefs('x = 1 + 1')).toEqual([]);
  });

  it('turns answers into values, spilled arrays and #PYTHON! errors', () => {
    expect(pyAnswerResult({ ok: true, value: 42 })).toBe(42);
    expect(pyAnswerResult({ ok: true, value: { $date: 45658 } })).toBe(45658);
    const m = pyAnswerResult({ ok: true, rows: [['Region', 'Units'], ['North', 7], ['South']] }) as Matrix;
    expect(m).toBeInstanceOf(Matrix);
    expect(m.rows).toEqual([['Region', 'Units'], ['North', 7], ['South', null]]);
    expect(pyAnswerResult({ ok: true, rows: [[{ $error: '#DIV/0!' }]] })).toMatchObject({ code: '#DIV/0!' });
    expect(pyAnswerResult({ ok: true, rows: [] })).toBe('');
    const e = pyAnswerResult({ ok: false, error: "Line 2: NameError: name 'q' is not defined" }) as CellError;
    expect(e.code).toBe('#PYTHON!');
    expect(e.detail).toMatch(/NameError/);
  });

  it('shows #BUSY! while running, spills the answer, and runs again only when what it reads changes', async () => {
    let wanted = 0;
    whenPyCellsWanted(() => { wanted++; });
    const { wb, sid } = book({ D1: '=PY("rows = xl(""A1:B4"", headers=True)\nlen(rows)")', D9: '=D1+1' });
    const e = new CalcEngine(wb);
    expect(e.getValue(sid, 0, 3)).toMatchObject({ code: '#BUSY!' });
    expect(e.getValue(sid, 8, 3)).toMatchObject({ code: '#BUSY!' });   // errors flow on, as in Excel
    expect(e.pythonCount).toBe(1);
    await flush();
    expect(wanted).toBe(1);
    const [job] = takePyCellJobs();
    expect(job.code).toBe('rows = xl("A1:B4", headers=True)\nlen(rows)');
    expect(job.returnType).toBe(1);
    expect(job.inputs).toEqual({ 'a1:b4': DATA });

    // the answer is a table: it spills from D1
    putPyCellAnswer(job.key, { ok: true, rows: [['Region', 'Units'], ['North', 7], ['South', 3]] });
    e.recalcPython();
    expect(e.getValue(sid, 0, 3)).toBe('Region');
    expect(e.getValue(sid, 1, 4)).toBe(7);
    expect(e.spillRangeAt(sid, 2, 4)).toEqual({ r1: 0, c1: 3, r2: 2, c2: 4 });
    expect(e.getValue(sid, 8, 3)).toMatchObject({ code: '#VALUE!' });   // "Region" + 1

    // an edit outside the range it reads changes nothing
    const other = { ...wb, sheets: [{ ...wb.sheets[0], rows: wb.sheets[0].rows.map((r, i) => (i === 5 ? ['x'] : r)) }] };
    e.update(other);
    expect(e.getValue(sid, 0, 3)).toBe('Region');
    await flush();
    expect(takePyCellJobs()).toEqual([]);

    // an edit inside it runs the code again
    const edited = { ...other, sheets: [{ ...other.sheets[0], rows: other.sheets[0].rows.map((r, i) => (i === 1 ? ['North', 50] : r)) }] };
    e.update(edited);
    expect(e.getValue(sid, 0, 3)).toMatchObject({ code: '#BUSY!' });
    expect(e.spillRangeAt(sid, 1, 4)).toBeNull();
    await flush();
    const again = takePyCellJobs();
    expect(again).toHaveLength(1);
    expect(again[0].inputs['a1:b4'][1]).toEqual(['North', 50]);
    putPyCellAnswer(again[0].key, { ok: false, error: 'Line 1: ValueError: bad' });
    e.recalcPython();
    expect(e.getValue(sid, 0, 3)).toMatchObject({ code: '#PYTHON!', detail: 'Line 1: ValueError: bad' });
  });

  it('checks its arguments and its references', () => {
    const { wb, sid } = book();
    const e = new CalcEngine(wb);
    expect(e.evaluateFormula('=PY()', sid)).toMatchObject({ code: '#VALUE!' });
    expect(e.evaluateFormula('=PY("1", 5)', sid)).toMatchObject({ code: '#VALUE!' });
    expect(e.evaluateFormula('=PY("")', sid)).toBe('');
    expect(e.evaluateFormula('=PY("xl(""Nope!A1"")")', sid)).toMatchObject({ code: '#PYTHON!' });
    expect(e.evaluateFormula('=PY("xl(""A1:B"")")', sid)).toMatchObject({ code: '#PYTHON!' });
  });

  it('keeps the formula when saving, and writes it as Excel does', async () => {
    const f = '=PY("xl(""A1:B4"", headers=True)", 1)';
    const { wb } = book({ D1: f });
    const back = (await workbookFromFile(await workbookToBlob(wb))).wb;
    expect(back.sheets[0].rows[0][3]).toBe(f);
    expect(toFileFormula(f.slice(1))).toBe('_xlfn._xlws.PY("xl(""A1:B4"", headers=True)", 1)');
    expect(fromFileFormula(toFileFormula(f.slice(1)))).toBe(f.slice(1));
  });
});

describe('=PY() cells in Python', () => {
  const inputs = { 'a1:b4': DATA, 'b2': [[5]] };

  it('gives xl() as rows when pandas is not there, and a single cell as its value', async () => {
    const r = await runPyCellIn(py, 't = xl("A1:B4", headers=True)\n[len(t), t[0][0], xl("$B$2") * 2]', inputs);
    // without pandas, headers=True still gives every row: the first one holds the names
    expect(r).toMatchObject({ ok: true, rows: [[4], ['Region'], [10]] });
    const sum = await runPyCellIn(py, 'sum(r[1] for r in xl("A1:B4")[1:])', inputs);
    expect(sum).toMatchObject({ ok: true, value: 10 });
  }, 30_000);

  it('spills lists of rows, dicts and dates, and describes objects for return_type 0', async () => {
    const rows = await runPyCellIn(py, '[[r[0], r[1] * 10] for r in xl("A1:B4")[1:]]', inputs);
    expect(rows).toMatchObject({ ok: true, rows: [['North', 50], ['South', 30], ['North', 20]] });
    const d = await runPyCellIn(py, 'import datetime\n{"When": [datetime.date(2025, 1, 1)], "N": [1]}', inputs);
    expect(d).toMatchObject({ ok: true, rows: [['When', 'N'], [{ $date: 45658 }, 1]] });
    const obj = await runPyCellIn(py, 'xl("A1:B4")', inputs, { returnType: 0 });
    expect(obj).toMatchObject({ ok: true, value: 'list (4)' });
    const none = await runPyCellIn(py, 'x = 1', inputs);
    expect(none).toMatchObject({ ok: true, value: '' });
  }, 30_000);

  it('reports Python errors with their line, and packages the build lacks', async () => {
    const bad = await runPyCellIn(py, 'x = 1\ny = x + missing_name', inputs);
    expect(bad).toMatchObject({ ok: false, error: "Line 2: NameError: name 'missing_name' is not defined" });
    const unknown = await runPyCellIn(py, 'xl("Z9")', inputs);
    expect(unknown.ok).toBe(false);
    const pandas = await runPyCellIn(py, 'import pandas as pd\npd.__version__', inputs, { available: [] });
    expect(pandas).toMatchObject({ ok: false, error: expect.stringMatching(/pandas is not included/) });
  }, 30_000);

  it('works end to end: the formula engine asks, Python answers, the cell spills', async () => {
    const { wb, sid } = book({ D1: '=PY("[[r[0].upper()] for r in xl(""A2:A4"")]")' });
    const e = new CalcEngine(wb);
    const done = new Promise<void>(resolve => {
      whenPyCellsWanted(async () => {
        for (const j of takePyCellJobs() as PyCellJob[]) putPyCellAnswer(j.key, await runPyCellIn(py, j.code, j.inputs, { returnType: j.returnType }));
        e.recalcPython();
        resolve();
      });
    });
    expect(e.getValue(sid, 0, 3)).toMatchObject({ code: '#BUSY!' });
    await done;
    expect([0, 1, 2].map(r => e.getValue(sid, r, 3))).toEqual(['NORTH', 'SOUTH', 'NORTH']);
  }, 30_000);
});

describe('Python visuals', () => {
  const res: QueryResult = {
    rows: [
      { keys: [{ key: 'snorth', label: 'North', sort: 'north' }, { key: 'n45658', label: '45658', sort: 45658 }], values: [7, 2] },
      { keys: [{ key: '\u0000blank', label: '(Blank)', sort: '￿' }, { key: 'n45659', label: '45659', sort: 45659 }], values: [3, null] },
    ],
    totals: [10, 2], seriesKeys: [],
  };

  it('hands the fields over as dataset columns, one row per group', () => {
    const d = pythonDataset(res, [
      { name: 'Region', type: 'text', kind: 'key' }, { name: 'Date', type: 'date', kind: 'key' },
      { name: 'Units', type: 'number', kind: 'value' }, { name: 'Units', type: 'number', kind: 'value' },
    ]);
    expect(d.headers).toEqual(['Region', 'Date', 'Units', 'Units (2)']);
    expect(d.types).toEqual(['text', 'date', 'number', 'number']);
    expect(d.cols).toEqual([['North', null], [45658, 45659], [7, 3], [2, null]]);
    const totals = pythonDataset({ rows: [], totals: [10], seriesKeys: [] }, [{ name: 'Units', type: 'number', kind: 'value' }]);
    expect(totals.cols).toEqual([[10]]);
  });

  it('says plainly when the build has no matplotlib', async () => {
    const data = pythonDataset(res, [{ name: 'Region', type: 'text', kind: 'key' }, { name: 'Date', type: 'date', kind: 'key' }, { name: 'Units', type: 'number', kind: 'value' }, { name: 'Other', type: 'number', kind: 'value' }]);
    const listed = await runPyVisualIn(py, 'import matplotlib.pyplot as plt\nplt.plot([1, 2])', data, { available: ['numpy'] });
    expect(listed).toMatchObject({ ok: false, missing: 'matplotlib', error: NO_MATPLOTLIB });
    // with no list of packages, the import itself finds out. A build made with internet access bundles
    // matplotlib, so then the script runs; without it the answer must say matplotlib is what's missing.
    const tried = await runPyVisualIn(py, 'import matplotlib.pyplot as plt\nplt.plot([1, 2])', data);
    if (!tried.ok) expect(tried, tried.error).toMatchObject({ missing: 'matplotlib' });
  }, 60_000);

  it('says matplotlib is missing when downloading the packages fails outright', async () => {
    const data = pythonDataset(res, [{ name: 'Units', type: 'number', kind: 'value' }]);
    const load = py.loadPackage;
    py.loadPackage = (async () => { throw new Error('fetch failed'); }) as typeof py.loadPackage;
    try {
      const r = await runPyVisualIn(py, 'import matplotlib.pyplot as plt\nplt.plot([1, 2])', data);
      expect(r).toMatchObject({ ok: false, missing: 'matplotlib', error: NO_MATPLOTLIB });
    } finally {
      py.loadPackage = load;
    }
  });
});
