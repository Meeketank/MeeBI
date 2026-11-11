// A row formula on a big table is worked out by DuckDB; the same formula on a sheet by MeeBI's own
// engine. These run each formula both ways, row by row, and expect the same answer, so a function
// added to big tables behaves as it does on a sheet.

import { describe, it, expect, beforeAll } from 'vitest';
import { createRequire } from 'module';
import { formulaToSql, flashFillSql, flashSourceText, editSql } from '../bigEdits';
import { learn, runProgram } from '../flashfill';
import { BIG_ROW_FUNCTIONS } from '../bigFormulaSql';
import { CalcEngine } from '../calc';
import { createWorkbook } from '../workbook';
import { isError, type Raw } from '../types';
import { arrowToFrame, type ArrowTable } from '../../io/arrowFrame';

const COLS = ['Name', 'Region', 'Units', 'Price', 'Start', 'End', 'Paid', 'Note'];
const TYPES = ['VARCHAR', 'VARCHAR', 'DOUBLE', 'DOUBLE', 'DATE', 'DATE', 'BOOLEAN', 'VARCHAR'];
// dates as Excel serials (45292 = 1 Jan 2024)
const ROWS: Raw[][] = [
  ['Asha Rao', 'North', 12, 2.5, 45292, 45351, true, '  two   spaces '],
  ['bob lee', 'south', 3, 99.99, 45337, 45337, false, 'x-17-y'],
  ['Chen  Wu', 'NORTH', -7, 0.125, 45412, 45657, true, null],
  ['Dee', 'East', 0, 1000, 45473, 45535, null, 'Ünïcode'],
  ['Eve Ann Smith', null, 100, 3.3333, 45657, 45747, false, '42'],
];

const FORMULAS = [
  // arithmetic and joining
  '=[Units]*[Price]', '=[Units]+[Price]-1', '=[Units]/4', '=[Units]^2', '=-[Units]^2', '=[Units]*10%', '=[Name]&" ("&[Region]&")"', '=[Units]&"/"&[Price]',
  '=[Region]&"-"', '=[Paid]&""',
  // an empty cell multiplied is 0, as on a sheet
  '=[Paid]*[Units]', '=[Paid]*2', '=-[Paid]',
  // comparisons, as Excel makes them: text without case
  '=[Region]="north"', '=[Region]<>"North"', '=[Units]>5', '=[Units]<=0', '=[Region]=""', '=[Note]<>""', '=[Name]>"C"',
  // logic
  '=IF([Units]>10,"Bulk","Normal")', '=IF([Region]="North",[Units],0)', '=IF([Units],1,2)', '=IFS([Units]>50,"A",[Units]>5,"B",TRUE,"C")',
  '=SWITCH([Region],"North",1,"South",2,0)', '=SWITCH([Units],12,"twelve","other")', '=AND([Units]>0,[Price]<100)', '=OR([Units]>50,[Price]>50)',
  '=XOR([Units]>0,[Price]>50)', '=NOT([Paid])', '=IFERROR([Price]/[Units],-1)', '=CHOOSE(2,"a","b","c")', '=CHOOSE(MOD(ABS([Units]),3)+1,"x","y","z")',
  // numbers
  '=ROUND([Price],1)', '=ROUND([Price]*100,-2)', '=ROUNDUP([Price],1)', '=ROUNDDOWN([Price],1)', '=TRUNC([Price])', '=INT([Units]/5)', '=INT(-2.5)',
  '=MOD([Units],5)', '=MOD(-7,3)', '=MOD(7,-3)', '=QUOTIENT([Units],5)', '=CEILING([Price],0.5)', '=FLOOR([Price],0.5)', '=MROUND([Price],0.25)',
  '=ABS([Units])', '=SIGN([Units])', '=SQRT(ABS([Units]))', '=POWER([Units],2)', '=LOG([Price]+1)', '=LOG10([Price])', '=LN([Price])', '=EXP(1)',
  '=SUM([Units],[Price],1)', '=AVERAGE([Units],[Price])', '=MIN([Units],[Price])', '=MAX([Units],[Price])', '=PRODUCT([Units],[Price])',
  '=EVEN([Price])', '=ODD([Price])', '=ISEVEN([Units])', '=ISODD([Units])', '=ATAN2(1,1)', '=DEGREES(PI())',
  // what a value is
  '=ISBLANK([Note])', '=ISNUMBER([Units])', '=ISNUMBER([Name])', '=ISTEXT([Name])', '=ISTEXT([Units])', '=ISLOGICAL([Paid])', '=ISNONTEXT([Units])', '=COUNTA([Region],[Note])', '=COUNTBLANK([Region],[Note])',
  // text
  '=LEN([Name])', '=LEFT([Name])', '=LEFT([Name],3)', '=RIGHT([Name],2)', '=MID([Name],2,3)', '=UPPER([Region])', '=LOWER([Name])', '=PROPER([Name])',
  '=TRIM([Note])', '=CONCAT([Name],"-",[Units])', '=CONCATENATE([Region]," ",[Units])', '=TEXTJOIN(", ",TRUE,[Name],[Region],[Note])', '=TEXTJOIN("|",FALSE,[Region],[Note])',
  '=REPT("*",3)', '=SUBSTITUTE([Name]," ","_")', '=REPLACE([Name],1,1,"X")', '=FIND("e",[Name])', '=SEARCH("E",[Name])', '=IFERROR(FIND("z",[Name]),0)',
  '=EXACT([Region],"North")', '=TEXTBEFORE([Name]," ")', '=TEXTAFTER([Name]," ")', '=CHAR(65)', '=CODE([Name])', '=VALUE("1,234.5")', '=VALUE([Note])',
  '=TEXT([Price],"0.00")', '=TEXT([Units]*1000,"#,##0")', '=TEXT([Price]/100,"0.0%")', '=TEXT([Start],"yyyy-mm-dd")', '=TEXT([Start],"mmm yyyy")', '=TEXT([Start],"dd/mm/yy")', '=TEXT([End],"dddd")',
  '=REGEXEXTRACT([Note],"[0-9]+")', '=REGEXREPLACE([Note],"[0-9]","#")', '=REGEXTEST([Name],"^[A-C]")',
  // dates
  '=YEAR([Start])', '=MONTH([Start])', '=DAY([End])', '=WEEKDAY([Start])', '=WEEKDAY([Start],2)', '=WEEKDAY([Start],3)', '=WEEKNUM([End])', '=WEEKNUM([End],2)', '=ISOWEEKNUM([End])',
  '=[End]-[Start]', '=[Start]+30', '=DATE(2024,13,1)', '=DATE(YEAR([Start]),MONTH([Start])+1,0)', '=EDATE([Start],1)', '=EOMONTH([Start],0)', '=EOMONTH([Start],-1)',
  '=DAYS([End],[Start])', '=DATEDIF([Start],[End],"d")', '=DATEDIF([Start],[End],"m")', '=DATEDIF([Start],[End],"y")', '=DATEDIF([Start],[End],"ym")',
  '=HOUR([Start])', '=YEAR([Start])&"-Q"&ROUNDUP(MONTH([Start])/3,0)',
];

/** The sheet's answer: the row's values put in place of its columns, worked out by the engine. */
function sheetAnswer(eng: CalcEngine, formula: string, row: Raw[]): Raw | string {
  // outside quoted text, each column becomes the row's value; a blank is an empty cell, as on a sheet
  const text = formula.split('"').map((part, k) => (k % 2 ? part : part.replace(/\[@?([^\]]+)\]/g, (m, name: string) => {
    const i = COLS.indexOf(name);
    if (i < 0) return m;
    const v = row[i];
    if (v === null) return 'ZZ9999';
    return typeof v === 'number' ? `(${v})` : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : `"${String(v).replace(/"/g, '""')}"`;
  }))).join('"');
  const v = eng.evaluateFormula(text, eng.wb.sheets[0].id, 50, 50) as Raw;
  return isError(v as never) ? 'error' : v;
}

describe('big table row formulas give what a sheet gives', () => {
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  let conn: any;
  const eng = new CalcEngine(createWorkbook());
  beforeAll(async () => {
    const require = createRequire(import.meta.url);
    const duckdb = require('@duckdb/duckdb-wasm/dist/duckdb-node-blocking.cjs');
    const dir = require.resolve('@duckdb/duckdb-wasm/dist/duckdb-eh.wasm').replace(/duckdb-eh\.wasm$/, '');
    const db = await duckdb.createDuckDB({
      mvp: { mainModule: dir + 'duckdb-mvp.wasm', mainWorker: dir + 'duckdb-node-mvp.worker.cjs' },
      eh: { mainModule: dir + 'duckdb-eh.wasm', mainWorker: dir + 'duckdb-node-eh.worker.cjs' },
    }, new duckdb.VoidLogger(), duckdb.NODE_RUNTIME);
    await db.instantiate();
    db.open({ query: { castBigIntToDouble: true, castDecimalToDouble: true } });
    conn = db.connect();
    const lit = (v: Raw, ty: string) => (v === null ? `NULL::${ty}` : ty === 'DATE' ? `(DATE '1899-12-30' + ${v}::INTEGER)` : typeof v === 'string' ? `'${v.replace(/'/g, "''")}'` : `${v}::${ty}`);
    conn.query(`CREATE TABLE t AS ${ROWS.map((r, k) => `SELECT ${k} AS k, ${r.map((v, i) => `${lit(v, TYPES[i])} AS "${COLS[i]}"`).join(', ')}`).join(' UNION ALL ')}`);
  }, 60_000);

  const duckAnswers = (sql: string): Raw[] => arrowToFrame(conn.query(`SELECT ${sql} AS v FROM t ORDER BY k`) as ArrowTable).rows.map(r => r[0] as Raw);

  it.each(FORMULAS)('%s', formula => {
    const f = formulaToSql(formula, COLS);
    if ('error' in f) throw new Error(f.error);
    const got = duckAnswers(f.sql);
    ROWS.forEach((row, k) => {
      const want = sheetAnswer(eng, formula, row);
      const have = got[k];
      // a mistake on the sheet (#VALUE!, #DIV/0!) is a blank in DuckDB
      if (want === 'error') { expect(have, `row ${k + 1}`).toBeNull(); return; }
      if (typeof want === 'number') { expect(typeof have, `row ${k + 1}: ${have} vs ${want}`).toBe('number'); expect(have as number, `row ${k + 1}`).toBeCloseTo(want, 6); return; }
      expect(have ?? '', `row ${k + 1}`).toEqual(want ?? '');
    });
  });

  it.each([
    [['Asha', 'Bob'], 'first names'],
    [['RAO, Asha', 'LEE, Bob'], 'last name in capitals, first name'],
    [['A.R.', 'B.L.'], 'initials'],
    [['asha@north', 'bob@south'], 'name and region, lower case'],
  ])('Flash Fill gives on every row what it gives on a sheet: %s (%s)', (outputs: string[]) => {
    const srcCols = COLS.map((c, i) => ({ c, i })).filter(x => x.c === 'Name' || x.c === 'Region' || x.c === 'Units');
    const sources = (row: Raw[]) => srcCols.map(x => flashSourceText(row[x.i], TYPES[x.i]));
    const prog = learn(outputs.map((o, k) => ({ sources: sources(ROWS[k]), output: o })));
    expect(prog).not.toBeNull();
    const sql = flashFillSql(prog!.map(p => (p.kind === 'lit' ? p : { ...p, col: srcCols[p.col].c })));
    expect(sql).not.toBeNull();
    const got = duckAnswers(sql!);
    ROWS.forEach((row, k) => expect(got[k] ?? null, `row ${k + 1}`).toEqual(runProgram(prog!, sources(row))));
  });

  it('Flash Fill fills only the blank cells of the column', () => {
    conn.query('CREATE TABLE ff AS SELECT * FROM t');
    conn.query(`UPDATE ff SET "Note" = NULL WHERE k > 0`);
    const pieces = [{ kind: 'word' as const, col: 'Name', idx: 0, fromEnd: false, mode: 'upper' as const, initial: false }];
    for (const q of editSql('ff', { id: 'f', op: 'flashFill', col: 'Note', type: 'VARCHAR', pieces })) conn.query(q);
    const notes = arrowToFrame(conn.query('SELECT "Note" FROM ff ORDER BY k') as ArrowTable).rows.map(r => r[0]);
    expect(notes).toEqual(['  two   spaces ', 'BOB', 'CHEN', 'DEE', 'EVE']);
  });

  it('covers many more functions than the first version did', () => {
    expect(BIG_ROW_FUNCTIONS.length).toBeGreaterThan(100);
  });

  it('says which part can\'t be worked out in DuckDB, so the sheet engine takes it', () => {
    const e = formulaToSql('=XLOOKUP([Name],Other[Name],Other[Units])', COLS);
    expect('error' in e && e.error).toMatch(/XLOOKUP/);
    expect('error' in formulaToSql('=SUM(Sales[Units])', COLS)).toBe(true);
    expect(formulaToSql('=[Qty]*2', COLS)).toEqual({ error: 'There is no column called Qty.' });
  });
});
