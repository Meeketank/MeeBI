// Second audit, part D: security and protection (items 34–39; 32 and 33 are in audit2-data).
import { describe, it, expect, beforeAll } from 'vitest';
import { createRequire } from 'module';
import { guardLoops, loopGuard, GUARD } from '../../macros/loopGuard';
import { guardCsvSql, guardCsvText } from '../../security/csvSafety';
import { importedActiveContent, contentFingerprint } from '../../security/trust';
import { sharedAllow, allowGlobal } from '../../../api/understand';
import { unlockPlan, UNLOCK_CELL_LIMIT } from '../../store/store';
import { createWorkbook, createSheet } from '../workbook';

/* eslint-disable @typescript-eslint/no-implied-eval */
const run = (code: string, limit = 1000) => {
  let t = 0;
  const g = loopGuard(limit, () => t);
  const tick = Object.assign(() => { t += 1; return g(); }, { of: g.of, ofAsync: g.ofAsync });
  return new Function(GUARD, guardLoops(code))(tick);
};

describe('D34: the macro time limit covers every loop', () => {
  it('a while with lots of spaces before its bracket is guarded', () => {
    expect(guardLoops('while              (true) {}')).toContain(`${GUARD}()`);
    expect(() => run('while              (true) {}')).toThrow(/ran for more than/);
    expect(() => run('while /* forever */ (true) {}')).toThrow(/ran for more than/);
  });
  it('a loop inside a template ${…} is guarded; the template text is not', () => {
    const code = 'const s = `while (x) ${(() => { while (true) {} })()}`;';
    const out = guardLoops(code);
    expect(out).toContain('`while (x) ${');
    expect(() => run(code)).toThrow(/ran for more than/);
  });
  it('for…of over an endless generator stops', () => {
    expect(() => run('function* g() { let i = 0; for (;;) yield i++; } let n = 0; for (const x of g()) n += x;')).toThrow(/ran for more than/);
    expect(run('let s = 0; for (const x of [1, 2, 3]) s += x; for (const k in { a: 1 }) s += 10; return s;')).toBe(16);
  });
  it('ordinary loops still give the same answers', () => {
    expect(run('let s = 0; for (let i = 0; i < 5; i++) s += i; do { s++; } while (s < 20); return s;')).toBe(20);
  });
});

describe('D35: guarding loops never changes valid code', () => {
  it('a regular expression containing while (true) is left alone', () => {
    const code = 'const re = /while (true)/; return re.test("while true") && "x".replace(/for\\(;;\\)/g, "") === "x";';
    expect(guardLoops(code)).toBe(code);
    expect(run(code)).toBe(true);
  });
  it('division is not taken for a regular expression', () => {
    expect(run('const a = 10, b = 2; let n = a / b / 1; while (n > 0) n--; return a / b;')).toBe(5);
  });
});

describe('D36: importing into a trusted workbook', () => {
  it('new active content from the file is noticed', () => {
    const wb = createWorkbook();
    const fp = contentFingerprint(wb);
    const plain = { ...wb, sheets: [...wb.sheets, createSheet('Data', [[1, 2]])] };
    expect(importedActiveContent(fp, plain)).toBe(false);
    const withPy = { ...wb, sheets: [...wb.sheets, createSheet('Code', [['=PY("import os")']])] };
    expect(importedActiveContent(fp, withPy)).toBe(true);
    const withScript = { ...wb, codeScripts: [{ id: 'c', name: 'x', lang: 'python' as const, code: 'print(1)' }] };
    expect(importedActiveContent(fp, withScript as typeof wb)).toBe(true);
  });
});

describe('D37: big-table CSV export protects formula-like text', () => {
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
  it('gives the same result as the ordinary export, cell by cell', () => {
    const cases = ['=HYPERLINK("x")', '+SUM(A1)', '-12', '+91 98765 43210', '@cmd', 'plain', '-1,234.50', '-5%', '\tx', '-', '-1e3', 'a=b'];
    const sql = `SELECT ${guardCsvSql('v')} AS g FROM (VALUES ${cases.map(c => `('${c.replace(/'/g, "''").replace(/\t/g, "' || chr(9) || '")}')`).join(', ')}) t(v)`;
    const got = conn.query(sql).toArray().map((r: { g: string }) => r.g);
    expect(got).toEqual(cases.map(c => guardCsvText(c)));
    expect(guardCsvSql('v', 'raw')).toBe('v');
  });
  it('the rename used for a file column called __rid works in DuckDB (A8)', () => {
    conn.query('CREATE TABLE r AS SELECT 1 AS "__rid", 2 AS x');
    conn.query('ALTER TABLE r RENAME COLUMN "__rid" TO "__rid (file)"');
    conn.query('CREATE OR REPLACE VIEW rv AS SELECT * RENAME ("__rid (file)" AS "y") FROM r');
    expect(conn.query('DESCRIBE rv').toArray().map((r: { column_name: string }) => r.column_name)).toEqual(['y', 'x']);
  });
});

describe('D38: English helper limits', () => {
  it('uses the shared store when one is set up, and its counts decide', async () => {
    const calls: unknown[] = [];
    const fake = (async (_u: string, init: RequestInit) => { calls.push(JSON.parse(String(init.body))); return new Response(JSON.stringify([{ result: 3 }, { result: 1 }, { result: 3 }, { result: 1 }, { result: 3 }, { result: 1 }])); }) as unknown as typeof fetch;
    expect(await sharedAllow('1.2.3.4', { UPSTASH_REDIS_REST_URL: 'https://kv.example', UPSTASH_REDIS_REST_TOKEN: 't' }, 0, fake)).toBe(true);
    const over = (async () => new Response(JSON.stringify([{ result: 13 }, {}, { result: 13 }, {}, { result: 13 }, {}]))) as unknown as typeof fetch;
    expect(await sharedAllow('1.2.3.4', { KV_REST_API_URL: 'https://kv.example', KV_REST_API_TOKEN: 't' }, 0, over)).toBe(false);
    expect(await sharedAllow('1.2.3.4', {}, 0, fake)).toBeNull();
    expect(calls).toHaveLength(1);
  });
  it('a total daily cap holds per instance without a store', () => {
    const day = 86_400_000 * 1000;
    let ok = 0;
    for (let i = 0; i < 10; i++) if (allowGlobal(day, 5)) ok++;
    expect(ok).toBe(5);
  });
});

describe('D39: Lock / Unlock of a large selection', () => {
  it('20,001 rows are all changed', () => {
    const p = unlockPlan({ r1: 0, c1: 0, r2: 20_000, c2: 0 }, 50);
    expect('range' in p && p.range.r2).toBe(20_000);
  });
  it('a selection over the cap is refused, not half done', () => {
    const p = unlockPlan({ r1: 0, c1: 0, r2: 99_999, c2: 40 }, 100_000);
    expect('error' in p && p.error).toMatch(/nothing was changed/);
    expect(UNLOCK_CELL_LIMIT).toBe(2_000_000);
  });
  it('whole columns cover the data and 10,000 rows below, and say so', () => {
    const p = unlockPlan({ r1: 0, c1: 1, r2: 1_048_575, c2: 1 }, 500);
    expect('range' in p && p.range.r2).toBe(10_499);
    expect('range' in p && p.note).toMatch(/10,000 rows below/);
  });
});
