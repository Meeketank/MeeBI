import { describe, it, expect, beforeAll } from 'vitest';
import path from 'node:path';
import { loadPyodide, type PyodideInterface } from 'pyodide';
import { useStore } from '../../store/store';
import { createWorkbook, createSheet, createTable } from '../workbook';
import { runInPyodide, setupPyodide, packagesFor, shortError } from '../../python/core';
import { buildSnapshot, stringLiterals, toGrid } from '../../python/bridge';
import { applyPythonOps } from '../../python/run';
import { recordedJs, recordedPython } from '../../macros/recorded';

let py: PyodideInterface;
beforeAll(async () => { py = await loadPyodide({ indexURL: path.resolve('node_modules/pyodide') + '/' }); setupPyodide(py); }, 60_000);

function load() {
  let wb = createWorkbook('t');
  const sales = createSheet('Sales', [
    ['Region', 'Revenue', 'Date'],
    ['North', 120, 45658],
    ['South', 80, 45659],
    ['North', 30, 45660],
  ]);
  sales.colStyles[2] = { nf: 'dd-mm-yyyy' };
  const other = createSheet('Notes', [['Hello', 5, '=B1*2']]);
  wb = { ...wb, sheets: [sales, other] };
  wb = createTable(wb, sales.id, { r1: 0, c1: 0, r2: 3, c2: 2 }, 'Transactions').wb;
  useStore.getState().openWorkbook(wb);
  useStore.getState().setActiveSheet(useStore.getState().wb.sheets[0].id);
}

const snap = (code: string) => { const s = useStore.getState(); return buildSnapshot(s.wb, s.model, s.engine, s.activeSheetId, code); };

describe('Python scripts', () => {
  it('works out which packages a script needs', () => {
    expect(packagesFor('import pandas as pd\nimport numpy as np, math')).toEqual(['pandas', 'numpy']);
    expect(packagesFor('from scipy import stats')).toEqual(['scipy']);
    expect(packagesFor('df = meebi.table("Sales")')).toEqual(['pandas']);
    expect(packagesFor('x = 1 + 1')).toEqual([]);
  });

  it('only hands the script the tables and sheets it names', () => {
    load();
    expect(stringLiterals(`meebi.table("Transactions"); x = 'Notes'`)).toEqual(new Set(['transactions', 'notes']));
    const a = snap('x = 1');
    expect(a.tables).toEqual([]);
    expect(a.sheets.map(s => s.name)).toEqual(['Sales']);   // the active sheet is always there
    expect(a.tableNames).toEqual(['Transactions']);
    const b = snap(`t = meebi.table("transactions")\ns = meebi.sheet("Notes")`);
    expect(b.tables[0].headers).toEqual(['Region', 'Revenue', 'Date']);
    expect(b.tables[0].types).toEqual(['text', 'number', 'date']);
    expect(b.sheets.find(s => s.name === 'Notes')!.values[0]).toEqual(['Hello', 5, 10]);
    expect(b.sheets.find(s => s.name === 'Notes')!.formulas['0:2']).toBe('=B1*2');
    expect(snap('for n in meebi.tables(): pass').tables).toHaveLength(1);
  });

  it('reads cells, writes values, formulas and formats, and applies them as one undo step', async () => {
    load();
    const code = `
s = meebi.sheet("Notes")
total = s.get_value("B1") + s.get_value("C1")
s.set_value("A3", "Total")
s.set_value("B3", total)
s.set_value("C3", "=B3*10")
s.format("A3:C3", bold=True, fill="#dbeafe")
print("total is", total)
s.get_formula("C1")`;
    const res = await runInPyodide(py, code, snap(code));
    expect(res.error).toBeUndefined();
    expect(res.output).toEqual(['total is 15']);
    expect(res.result).toBe("'=B1*2'");
    const undoBefore = useStore.getState().undoStack.length;
    expect(applyPythonOps(res.ops, 'test')).toBeNull();
    const s = useStore.getState();
    const notes = s.wb.sheets.find(x => x.name === 'Notes')!;
    expect(notes.rows[2]).toEqual(['Total', 15, '=B3*10']);
    expect(s.engine.getValue(notes.id, 2, 2)).toBe(150);
    expect(notes.styles['2:0']).toMatchObject({ b: true, bg: '#dbeafe' });
    expect(s.undoStack.length).toBe(undoBefore + 1);
    s.undo();
    expect(useStore.getState().wb.sheets.find(x => x.name === 'Notes')!.rows[2]).toBeUndefined();
  }, 30_000);

  it('turns a result into its own table on a new sheet, and replaces it on the next run', async () => {
    load();
    const code = `
rows = {}
for r in meebi.sheet("Sales").get_values("A2:B4"):
    rows[r[0]] = rows.get(r[0], 0) + r[1]
import datetime
meebi.set_table("Summary", [{"Region": k, "Revenue": v, "As of": datetime.date(2025, 1, 31)} for k, v in rows.items()])`;
    const sales = () => useStore.getState().wb.sheets.find(x => x.name === 'Sales')!.rows.map(r => [...r]);
    const before = sales();
    for (let run = 0; run < 2; run++) {
      const res = await runInPyodide(py, code, snap(code));
      expect(res.error).toBeUndefined();
      expect(applyPythonOps(res.ops, 'test')).toBeNull();
    }
    const s = useStore.getState();
    const out = s.wb.sheets.filter(x => x.name.startsWith('Summary'));
    expect(out).toHaveLength(1);
    expect(out[0].scriptOutput).toBe(true);
    expect(out[0].rows.slice(0, 3)).toEqual([['Region', 'Revenue', 'As of'], ['North', 150, 45688], ['South', 80, 45688]]);
    expect(out[0].colStyles[2]?.nf).toBe('dd-mm-yyyy');
    expect(s.wb.tables.some(t => t.sheetId === out[0].id)).toBe(true);
    expect(sales()).toEqual(before);   // the source sheet is never changed
  }, 30_000);

  it('reports the line a script failed on and changes nothing', async () => {
    load();
    const res = await runInPyodide(py, 'x = 1\ny = x + undefined_name', snap(''));
    expect(res.ok).toBe(false);
    expect(res.error).toBe("Line 2: NameError: name 'undefined_name' is not defined");
    expect(res.ops).toEqual([]);
    const missing = await runInPyodide(py, 'meebi.table("Nope")', snap(''), { available: [] });
    expect(missing.error).toMatch(/pandas is not included/);
    const nope = await runInPyodide(py, 'meebi.sheet("Sales").get_value("not a cell")', snap(''));
    expect(nope.error).toMatch(/is not a cell address/);
  }, 30_000);

  it('gives tables as rows when pandas is not loaded, with dates as datetimes', async () => {
    load();
    const code = 't = __import__("meebi").table("Transactions")\nt[0]["Date"].strftime("%d-%m-%Y")';
    const res = await runInPyodide(py, code, snap('"Transactions"'));
    expect(res.error).toBeUndefined();
    expect(res.result).toBe("'01-01-2025'");
  }, 30_000);

  it('shortens tracebacks and converts dates back to serials', () => {
    expect(shortError('Traceback (most recent call last):\n  File "/lib/x.py", line 3\n  File "<exec>", line 7, in <module>\nKeyError: \'x\'')).toBe("Line 7: KeyError: 'x'");
    expect(toGrid([['When'], [{ $date: 45658 }]])).toEqual({ grid: [['When'], [45658]], dateCols: new Set([0]) });
  });
});

describe('Macro recorder', () => {
  it('writes clean JavaScript and Python that repeat the same steps', async () => {
    load();
    const st = () => useStore.getState();
    const notes = () => st().wb.sheets.find(x => x.name === 'Notes')!;
    st().setActiveSheet(notes().id);
    st().startRecording();
    st().setCellInput(notes().id, 1, 0, 'Total');
    st().setCellInput(notes().id, 1, 1, '42');
    st().setCellInput(notes().id, 1, 2, '01-04-2025');
    st().select(notes().id, { r: 1, c: 0 }, { r: 1, c: 2 });
    st().styleSelection({ b: true, bg: '#fef08a' });
    st().setFreeze(1, 0);
    const rec = st().stopRecording()!;
    const after = { rows: notes().rows.map(r => [...r]), style: notes().styles['1:0'], freeze: notes().freeze };

    const js = recordedJs(rec.steps, rec.startSheet);
    expect(js).toContain('sheet.setValue("B2", 42);');
    expect(js).toContain('sheet.format("A2:C2", { bold: true, fill: "#fef08a" });');
    const python = recordedPython(rec.steps, rec.startSheet);
    expect(python.split('\n').slice(1, 7)).toEqual([
      'notes = meebi.sheet("Notes")',
      'notes.set_value("A2", "Total")',
      'notes.set_value("B2", 42)',
      'notes.enter("C2", "01-04-2025")',
      'notes.format("A2:C2", bold=True, fill="#fef08a")',
      'notes.freeze(1)',
    ]);

    // replay the Python on a fresh copy: same result
    load();
    const res = await runInPyodide(py, python, snap(python));
    expect(res.error).toBeUndefined();
    expect(applyPythonOps(res.ops, 'replay')).toBeNull();
    expect(notes().rows.map(r => [...r])).toEqual(after.rows);
    expect(notes().styles['1:0']).toEqual(after.style);
    expect(notes().freeze).toEqual(after.freeze);
  }, 30_000);
});
