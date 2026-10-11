import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { createWorkbook, createSheet, createTable } from '../workbook';
import { evaluateSteps } from '../evalSteps';
import { translateExcelTools } from '../../macros/excel-english';
import { translateEnglish } from '../../macros/english';
import { runMacro } from '../../macros/runtime';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { useWatch } from '../../ui/grid/toolActions';

function eng() {
  const wb = createWorkbook('e');
  wb.sheets[0] = { ...wb.sheets[0], rows: [[2, 3, 10], ['x', null, '=A1*B1']] };
  return { e: new CalcEngine(wb), sid: wb.sheets[0].id };
}

describe('Evaluate Formula steps', () => {
  it('works out cells, then the innermost part, left to right', () => {
    const { e, sid } = eng();
    const r = evaluateSteps('=A1+B1*C1', e, sid, 5, 5);
    expect(r.steps.map(s => [s.text.slice(s.start, s.end), s.value])).toEqual([['A1', '2'], ['B1', '3'], ['C1', '10'], ['3*10', '30'], ['2+30', '32']]);
    expect(r.steps[3].text).toBe('=2+3*10');
    expect(r.result).toBe('32');
  });

  it('marks a single cell so Step In can open its formula', () => {
    const { e, sid } = eng();
    const r = evaluateSteps('=C2+SUM(A1:B1)+Sheet9!B4', e, sid, 5, 5);
    expect(r.steps[0].cell).toEqual({ sheet: undefined, r: 1, c: 2 });
    expect(r.steps.find(s => s.text.slice(s.start, s.end) === 'A1:B1')?.cell).toBeUndefined();
    expect(r.steps.find(s => s.text.slice(s.start, s.end).endsWith('B4'))?.cell).toEqual({ sheet: 'Sheet9', r: 3, c: 1 });
  });

  it('keeps brackets that matter and shows text and arrays like Excel', () => {
    const { e, sid } = eng();
    const r = evaluateSteps('=(A1+B1)*2&"!"', e, sid, 5, 5);
    expect(r.steps[2].text).toBe('=(2+3)*2&"!"');
    expect(r.result).toBe('"10!"');
    expect(evaluateSteps('=SUM(A1:C1)', e, sid, 5, 5).steps[0].value).toBe('{2,3,10}');
  });

  it('only works out the branch IF takes', () => {
    const { e, sid } = eng();
    const r = evaluateSteps('=IF(A1>1,B1*2,C1/0)', e, sid, 5, 5);
    const parts = r.steps.map(s => s.text.slice(s.start, s.end));
    expect(parts).toEqual(['A1', '2>1', 'B1', '3*2', 'IF(TRUE,6,C1/0)']);
    expect(r.result).toBe('6');
    const f = evaluateSteps('=IFERROR(A2*2,0)', e, sid, 5, 5);
    expect(f.steps.map(s => s.value)).toEqual(['"x"', '#VALUE!', '0']);
  });

  it('takes LET and LAMBDA in one step', () => {
    const { e, sid } = eng();
    const r = evaluateSteps('=LET(x,A1,x*10)+1', e, sid, 5, 5);
    expect(r.steps.map(s => [s.text.slice(s.start, s.end), s.value])).toEqual([['LET(x,A1,x*10)', '20'], ['20+1', '21']]);
    expect(evaluateSteps('=MAP(A1:B1,LAMBDA(v,v*2))', e, sid, 5, 5).steps).toHaveLength(1);
    expect(evaluateSteps('=(', e, sid, 5, 5).error).toBeTruthy();
  });
});

describe('plain-English Excel tools', () => {
  const code = (t: string) => translateExcelTools(t)?.code.split('\n').filter(l => !l.startsWith('//') && l.trim()).join(' ');
  it('reads outline, Total Row, watch and evaluate commands', () => {
    expect(code('group rows 3 to 8')).toBe('wb.excel.group("3:8", "rows");');
    expect(code('Ungroup columns C to E')).toBe('wb.excel.ungroup("C:E", "cols");');
    expect(code('group the selected rows')).toBe('wb.excel.group(undefined, "rows");');
    expect(code('collapse the group at row 9')).toBe('wb.excel.collapse("9:9", "rows");');
    expect(code('expand rows 3 to 8')).toBe('wb.excel.expand("3:8", "rows");');
    expect(code('hide detail')).toBe('wb.excel.collapse();');
    expect(code('show outline level 1')).toBe('wb.excel.showLevel(1);');
    expect(code('clear the outline')).toBe('wb.excel.clearOutline();');
    expect(code('turn on the total row for the Sales table')).toBe('wb.excel.totalRow("Sales", true);');
    expect(code('remove the table total row')).toBe('wb.excel.totalRow(undefined, false);');
    expect(code('show the average of Units in the total row')).toBe('wb.excel.setTotal(undefined, "Units", "average");');
    expect(code('set the total for Price to max')).toBe('wb.excel.setTotal(undefined, "Price", "max");');
    expect(code('watch B10')).toBe('wb.excel.watch("B10");');
    expect(code('add C3 to the watch window')).toBe('wb.excel.watch("C3");');
    expect(code('open the watch window')).toBe('wb.excel.showWatchWindow();');
    expect(code('evaluate the formula in D4 step by step')).toBe('wb.excel.evaluate("D4");');
    // other commands are left to the rest of the English reader
    expect(translateExcelTools('add a total row')).toBeNull();
    expect(translateExcelTools('sort by amount')).toBeNull();
  });

  it('runs them on a workbook', async () => {
    const wb = createWorkbook('t');
    const sh = createSheet('Sales', [['Region', 'Units', 'Price'], ['East', 5, 2], ['West', 7, 3], ['East', 3, 4], ['North', 2, 5]]);
    const made = createTable({ ...wb, sheets: [sh] }, sh.id, { r1: 0, c1: 0, r2: 4, c2: 2 }, 'Sales');
    useStore.getState().openWorkbook(made.wb);
    const run = async (t: string) => {
      const p = translateEnglish(t, ['Sales']);
      expect(p.problems).toEqual([]);
      const r = await runMacro({ name: 't', code: p.code });
      expect(r.error ?? '').toBe('');
    };
    const sheet = () => useStore.getState().wb.sheets[0];
    await run('group rows 2 to 4. collapse rows 2 to 4');
    expect(sheet().rowLevels).toEqual({ 1: 1, 2: 1, 3: 1 });
    expect(sheet().hiddenRows[2]).toBe(true);
    await run('expand rows 2 to 4');
    expect(sheet().hiddenRows[2]).toBeFalsy();
    await run('clear the outline');
    expect(sheet().rowLevels).toBeUndefined();
    await run('turn on the total row for the Sales table');
    expect(useStore.getState().engine.getValue(sheet().id, 5, 1)).toBe(17);
    await run('show the average of Units in the total row of Sales');
    expect(useStore.getState().engine.getValue(sheet().id, 5, 1)).toBe(4.25);
    await run('watch C6');
    expect(useStore.getState().wb.watches).toEqual([{ sheetId: sheet().id, r: 5, c: 2 }]);
    expect(useWatch.getState().open).toBe(true);
    await run('evaluate the formula in B6');
    expect(useUi.getState().dialog?.kind).toBe('evaluate');
    await run('turn off the total row for Sales');
    expect(useStore.getState().wb.tables[0].totals).toBeUndefined();
  });
});
