// QA finding (P2): the CSV formula-injection guard let a leading line feed and a full-width equals
// sign through unchanged. Every prefix on OWASP's list, their full-width forms and the same after
// leading spaces are now protected, in the regular export, the chart/table export and the
// big-table (DuckDB) export alike; plain numbers and phone numbers are still written as they are.

import { describe, it, expect, beforeAll } from 'vitest';
import { createRequire } from 'module';
import { CalcEngine } from '../calc';
import { createWorkbook } from '../workbook';
import { exportCsvReport } from '../../io/exporter';
import { guardCsvRows, guardCsvSql, guardCsvText, isRiskyCsvText } from '../../security/csvSafety';
import type { Workbook } from '../types';

const RISKY = [
  '\n=1+1', '\r=1+1', '\t=1+1', '\n-2+3', '\r\n@SUM(1)',
  '＝1+1', '＋SUM(A1)', '－2+3', '＠SUM(1)',
  ' =1+1', ' =1+1', '​=HYPERLINK("x")', '﻿@cmd', '  +cmd|"/C calc"!A0',
  '=1+1', '+SUM(A1)', '-2+3+cmd|x', '@SUM(1)',
  ' \t=1+1', ' \n=1+1', '  \r\n@SUM(1)', ' \t-2+3', '\u00a0\n+cmd|x', ' \t \n=1',
];
const SAFE = ['-42', '+3.5', '-1,234.50', '-5%', '+91 98765 43210', '-', 'plain', 'a=b', 'x\n=1', '42', ' -42', ' plain\t=1', '-0.5', '-7'];

describe('CSV guard covers the documented prefixes (QA P2)', () => {
  it('marks every risky prefix, and leaves numbers and phone numbers alone', () => {
    for (const t of RISKY) expect(isRiskyCsvText(t), JSON.stringify(t)).toBe(true);
    for (const t of SAFE) expect(isRiskyCsvText(t), JSON.stringify(t)).toBe(false);
  });

  it('regular sheet export and chart/table export put an apostrophe in front', () => {
    const wb: Workbook = createWorkbook();
    wb.sheets[0] = { ...wb.sheets[0], rows: [['Text'], ...RISKY.filter(t => !/^=|^[+\-@]/.test(t)).map(t => [t]), ...SAFE.map(t => [t])] };
    const e = new CalcEngine(wb); e.fullRecalc(wb);
    const r = exportCsvReport(wb.sheets[0], e, 'protect');
    expect(r.guarded).toBe(RISKY.filter(t => !/^=|^[+\-@]/.test(t)).length);
    expect(r.csv).toContain("'＝1+1");
    expect(r.csv).toContain(`"'\n=1+1"`);
    const g = guardCsvRows([RISKY, SAFE]);
    expect(g.rows[0]).toEqual(RISKY.map(t => `'${t}`));
    expect(g.rows[1]).toEqual(SAFE);
    expect(g.guarded).toBe(RISKY.length);
  });
});

describe('big-table export gives the same result (QA P2)', () => {
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  let conn: any;
  beforeAll(async () => {
    const require = createRequire(import.meta.url);
    const duckdb = require('@duckdb/duckdb-wasm/dist/duckdb-node-blocking.cjs');
    const dir = require.resolve('@duckdb/duckdb-wasm/dist/duckdb-eh.wasm').replace(/duckdb-eh\.wasm$/, '');
    const db = await duckdb.createDuckDB({
      mvp: { mainModule: dir + 'duckdb-mvp.wasm', mainWorker: dir + 'duckdb-node-mvp.worker.cjs' },
      eh: { mainModule: dir + 'duckdb-eh.wasm', mainWorker: dir + 'duckdb-node-eh.worker.cjs' },
    }, new duckdb.VoidLogger(), duckdb.NODE_RUNTIME);
    await db.instantiate();
    db.open({});
    conn = db.connect();
  }, 60_000);

  it('cell by cell, for every risky and every safe case', () => {
    const lit = (c: string) => `'${c.replace(/'/g, "''")}'`.replace(/[\t\r\n]/g, ch => `' || chr(${ch.charCodeAt(0)}) || '`);
    const cases = [...RISKY, ...SAFE];
    const sql = `SELECT ${guardCsvSql('v')} AS g FROM (VALUES ${cases.map(c => `(${lit(c)})`).join(', ')}) t(v)`;
    const got = conn.query(sql).toArray().map((r: { g: string }) => r.g);
    expect(got).toEqual(cases.map(c => guardCsvText(c)));
    expect(got.slice(0, RISKY.length).every((x: string) => x.startsWith("'"))).toBe(true);
    // blanks stay blank
    expect(conn.query(`SELECT ${guardCsvSql('v')} AS g FROM (VALUES (NULL::VARCHAR)) t(v)`).toArray()[0].g).toBeNull();
  });
});
