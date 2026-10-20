import { describe, it, expect, beforeAll, vi, afterEach } from 'vitest';
import { createRequire } from 'module';
import { applyStep, runSteps, foldSteps, describeQueryStep, compileExpression, type Frame, type QueryStep } from '../pipeline';
import { arrowToFrame, type ArrowTable } from '../../io/arrowFrame';
import { dbResultToFrame, tableSql } from '../../io/databases';
import { fetchRestRecords, recordsToFrame, getPath, headersForSaving } from '../../io/rest';
import { combineFiles, filterFolderFiles, runSavedQuery } from '../../io/sources';
import type { SavedQuery } from '../queries';

if (typeof File === 'undefined') {
  try {
    const { File: NodeFile } = createRequire(import.meta.url)('node:buffer');
    (globalThis as unknown as Record<string, unknown>).File = NodeFile;
  } catch { /* ignore */ }
}

const sales: Frame = {
  headers: ['Region', 'Product', 'Jan', 'Feb', 'Code'],
  rows: [
    ['North', 'Tea', 10, 20, 'A-1'],
    [null, 'Coffee', 5, null, 'B-22'],
    ['South', 'Tea', 7, 3, 'A-3'],
    [null, 'Juice', 1, 2, 'C-4'],
  ],
};

const run = (f: Frame, ...steps: QueryStep[]) => { const r = runSteps(f, steps); if (r.error) throw new Error(r.error.message); return r.frame; };

describe('applied steps', () => {
  it('fills down, unpivots and groups', () => {
    const f = run(sales,
      { kind: 'fillDown', columns: ['Region'] },
      { kind: 'unpivotOthers', keep: ['Region', 'Product', 'Code'], attribute: 'Month', value: 'Units' },
      { kind: 'groupBy', keys: ['Region'], aggs: [{ column: 'Units', agg: 'sum' }] },
    );
    expect(f.headers).toEqual(['Region', 'Sum of Units']);
    expect(f.rows).toEqual([['North', 35], ['South', 13]]);
  });

  it('splits by delimiter, keeps codes and makes numbers', () => {
    const f = run(sales, { kind: 'splitColumn', column: 'Code', by: 'delimiter', delimiter: '-', at: 'each' });
    expect(f.headers).toEqual(['Region', 'Product', 'Jan', 'Feb', 'Code.1', 'Code.2']);
    expect(f.rows[1].slice(4)).toEqual(['B', 22]);
  });

  it('merges (joins) with another table, all join kinds', () => {
    const prices: Frame = { headers: ['Item', 'Price'], rows: [['tea', 2], ['Coffee', 3], ['Water', 1]] };
    const ctx = { table: (n: string) => (n === 'Prices' ? prices : null) };
    const step = (join: 'left' | 'inner' | 'full' | 'anti' | 'right'): QueryStep => ({ kind: 'merge', table: 'Prices', leftKey: 'Product', rightKey: 'Item', join, columns: ['Price'] });
    expect(applyStep(sales, step('left'), ctx).rows.map(r => r[5])).toEqual([2, 3, 2, null]);
    expect(applyStep(sales, step('inner'), ctx).rows).toHaveLength(3);
    expect(applyStep(sales, step('anti'), ctx).rows.map(r => r[1])).toEqual(['Juice']);
    const full = applyStep(sales, step('full'), ctx);
    expect(full.rows).toHaveLength(5);
    expect(full.rows[4][1]).toBe('Water');
    expect(applyStep(sales, step('right'), ctx).rows).toHaveLength(4);
  });

  it('appends tables matching columns by name', () => {
    const more: Frame = { headers: ['product', 'Jan', 'Extra'], rows: [['Milk', 9, 'x']] };
    const f = applyStep(sales, { kind: 'append', tables: ['More'] }, { table: () => more });
    expect(f.headers).toEqual(['Region', 'Product', 'Jan', 'Feb', 'Code', 'Extra']);
    expect(f.rows[4]).toEqual([null, 'Milk', 9, null, null, 'x']);
  });

  it('pivots a column back out', () => {
    const long = run(sales, { kind: 'fillDown', columns: ['Region'] }, { kind: 'removeColumns', columns: ['Code'] }, { kind: 'unpivot', columns: ['Jan', 'Feb'] });
    const wide = run(long, { kind: 'pivot', column: 'Attribute', values: 'Value', agg: 'sum' });
    expect(wide.headers).toEqual(['Region', 'Product', 'Jan', 'Feb']);
    expect(wide.rows[0]).toEqual(['North', 'Tea', 10, 20]);
  });

  it('filters, sorts with blanks last, renames, types and promotes headers', () => {
    expect(run(sales, { kind: 'filterRows', column: 'Jan', op: 'ge', value: '7' }).rows.map(r => r[1])).toEqual(['Tea', 'Tea']);
    expect(run(sales, { kind: 'filterRows', column: 'Product', op: 'contains', value: 'OFF' }).rows).toHaveLength(1);
    expect(run(sales, { kind: 'sort', column: 'Feb', dir: 'desc' }).rows.map(r => r[3])).toEqual([20, 3, 2, null]);
    expect(run(sales, { kind: 'renameColumn', from: 'jan', to: 'January' }).headers[2]).toBe('January');
    const typed = run({ headers: ['d', 'n'], rows: [['05-03-2024', '1,200'], ['x', 'abc']] }, { kind: 'changeType', column: 'd', to: 'date' }, { kind: 'changeType', column: 'n', to: 'number' });
    expect(typed.rows[0][0]).toBe(45356);
    expect(typed.formats?.[0]).toBe('dd-mm-yyyy');
    expect(typed.rows[0][1]).toBe(1200);
    expect(typed.rows[1]).toEqual([null, null]);
    const raw: Frame = { headers: ['Column1', 'Column2'], rows: [['Name', 'Name'], ['a', 'b']] };
    expect(run(raw, { kind: 'promoteHeaders' }).headers).toEqual(['Name', 'Name.1']);
  });

  it('adds index, conditional and custom columns', () => {
    const f = run(sales,
      { kind: 'addIndex', name: 'Row', start: 1 },
      { kind: 'addConditional', name: 'Size', column: 'Jan', op: 'gt', value: '6', then: 'Big', else: 'Small' },
      { kind: 'addCustom', name: 'Total', expression: '[Jan] + [Feb] * 2' },
      { kind: 'addCustom', name: 'Label', expression: '[Product] & " (" & [Code] & ")"' },
    );
    expect(f.rows.map(r => r.slice(5))).toEqual([
      [1, 'Big', 50, 'Tea (A-1)'], [2, 'Small', 5, 'Coffee (B-22)'], [3, 'Big', 13, 'Tea (A-3)'], [4, 'Small', 5, 'Juice (C-4)'],
    ]);
    expect(compileExpression('([a] - 1) / 0', ['a'])([5])).toBeNull();
    expect(() => compileExpression('[nope] + 1', ['a'])).toThrow(/nope/);
  });

  it('merges columns, replaces values, trims, removes duplicates and blank rows', () => {
    const messy: Frame = { headers: ['First', 'Last'], rows: [['  ann ', 'lee'], ['  ann ', 'lee'], [null, ''], ['bo', null]] };
    const f = run(messy,
      { kind: 'removeBlankRows' }, { kind: 'removeDuplicates' },
      { kind: 'textOp', column: 'First', op: 'trim' }, { kind: 'textOp', column: 'First', op: 'proper' },
      { kind: 'replaceValues', column: 'Last', find: 'lee', replace: 'Lee', wholeCell: true },
      { kind: 'mergeColumns', columns: ['First', 'Last'], separator: ' ', name: 'Full name' },
    );
    expect(f).toEqual({ headers: ['Full name'], rows: [['Ann Lee'], ['Bo']] });
  });

  it('reports the failing step in plain words', () => {
    const r = runSteps(sales, [{ kind: 'removeColumns', columns: ['Jan'] }, { kind: 'sort', column: 'Jan', dir: 'asc' }]);
    expect(r.error?.step).toBe(1);
    expect(r.error?.message).toMatch(/Column "Jan" is not in the data/);
    for (const s of [{ kind: 'keepTop', n: 5 }, { kind: 'groupBy', keys: ['a'], aggs: [] }] as QueryStep[]) expect(describeQueryStep(s)).not.toMatch(/[–—]/);
  });
});

describe('query folding into SQL', () => {
  const require = createRequire(import.meta.url);
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  let conn: any;
  beforeAll(async () => {
    const duckdb = require('@duckdb/duckdb-wasm/dist/duckdb-node-blocking.cjs');
    const dir = require.resolve('@duckdb/duckdb-wasm/dist/duckdb-eh.wasm').replace(/duckdb-eh\.wasm$/, '');
    const db = await duckdb.createDuckDB({
      mvp: { mainModule: dir + 'duckdb-mvp.wasm', mainWorker: dir + 'duckdb-node-mvp.worker.cjs' },
      eh: { mainModule: dir + 'duckdb-eh.wasm', mainWorker: dir + 'duckdb-node-eh.worker.cjs' },
    }, new duckdb.VoidLogger(), duckdb.NODE_RUNTIME);
    await db.instantiate();
    db.open({ query: { castBigIntToDouble: true, castDecimalToDouble: true } });
    conn = db.connect();
    conn.query(`CREATE TABLE sales AS SELECT i AS id, CASE i % 3 WHEN 0 THEN 'North' WHEN 1 THEN 'South' ELSE NULL END AS region,
      (i % 7) * 1.5 AS amount, DATE '2024-01-01' + CAST(i % 30 AS INTEGER) AS day FROM range(1, 200001) t(i)`);
  }, 60_000);

  const cols = ['id', 'region', 'amount', 'day'];
  const sqlRows = (sql: string) => arrowToFrame(conn.query(sql) as ArrowTable);

  it('folds filter, group and sort into one query that DuckDB runs over 200,000 rows', () => {
    const steps: QueryStep[] = [
      { kind: 'filterRows', column: 'region', op: 'notBlank' },
      { kind: 'renameColumn', from: 'amount', to: 'Sales' },
      { kind: 'groupBy', keys: ['region'], aggs: [{ column: 'Sales', agg: 'sum' }, { column: 'id', agg: 'count' }] },
      { kind: 'sort', column: 'Sum of Sales', dir: 'desc' },
      { kind: 'keepTop', n: 1 },
      { kind: 'addIndex', name: 'Rank', start: 1 },
    ];
    const fold = foldSteps('SELECT * FROM sales', cols, steps, 'duckdb');
    expect(fold.folded).toBe(5);
    const viaSql = sqlRows(fold.sql);
    const all = sqlRows('SELECT * FROM sales');
    const inApp = run(all, ...steps.slice(0, 5));
    expect(viaSql.headers).toEqual(inApp.headers);
    expect(viaSql.rows).toEqual(inApp.rows);
  });

  it('matches the in-app result for text filters and distinct rows', () => {
    const steps: QueryStep[] = [
      { kind: 'keepColumns', columns: ['region', 'day'] },
      { kind: 'filterRows', column: 'region', op: 'eq', value: 'north' },
      { kind: 'removeDuplicates' },
    ];
    const fold = foldSteps('SELECT * FROM sales', cols, steps, 'duckdb');
    expect(fold.folded).toBe(3);
    const viaSql = sqlRows(fold.sql + ' ORDER BY day');
    expect(viaSql.rows).toHaveLength(10);
    expect(run(sqlRows('SELECT * FROM sales'), ...steps).rows).toHaveLength(10);
    expect(viaSql.formats?.[1]).toBe('dd-mm-yyyy');
    expect(viaSql.rows[0]).toEqual(['North', 45292]);   // 01-01-2024
  });

  it('stops folding at a step SQL cannot do and quotes per database', () => {
    const steps: QueryStep[] = [{ kind: 'fillDown', columns: ['region'] }, { kind: 'keepTop', n: 5 }];
    expect(foldSteps('SELECT 1', cols, steps, 'duckdb').folded).toBe(0);
    expect(foldSteps('SELECT * FROM t', cols, [{ kind: 'keepTop', n: 5 }], 'sqlserver').sql).toBe('SELECT TOP 5 * FROM (SELECT * FROM t) AS t0');
    expect(foldSteps('SELECT * FROM t', cols, [{ kind: 'keepColumns', columns: ['region'] }], 'mysql').sql).toBe('SELECT `region` FROM (SELECT * FROM t) AS t0');
    expect(tableSql('sqlserver', { schema: 'dbo', name: 'Orders', kind: 'table' })).toBe('SELECT * FROM [dbo].[Orders]');
    expect(tableSql('postgres', { schema: 'public', name: 'order"s', kind: 'table' })).toBe('SELECT * FROM "public"."order""s"');
  });
});

describe('database results', () => {
  it('types numbers and dates from the column types', () => {
    const f = dbResultToFrame({
      columns: [{ name: 'id', type: 'bigint' }, { name: 'amount', type: 'numeric(10,2)' }, { name: 'day', type: 'date' }, { name: 'at', type: 'timestamp' }, { name: 'note', type: 'jsonb' }],
      rows: [['7', '12.50', '2024-01-01', '2024-01-01T12:00:00Z', { a: 1 }]],
    });
    expect(f.rows[0]).toEqual([7, 12.5, 45292, 45292.5, '{"a":1}']);
    expect(f.formats).toEqual([undefined, undefined, 'dd-mm-yyyy', 'dd-mm-yyyy hh:mm', undefined]);
  });
});

describe('REST connector', () => {
  afterEach(() => { vi.unstubAllGlobals(); });
  const respond = (body: unknown, headers: Record<string, string> = {}) => new Response(JSON.stringify(body), { status: 200, headers: { 'content-type': 'application/json', ...headers } });

  it('follows page numbers until a short page', async () => {
    const calls: string[] = [];
    vi.stubGlobal('fetch', vi.fn(async (url: string) => {
      calls.push(url);
      const page = Number(new URL(url).searchParams.get('page'));
      return respond({ data: { items: page < 3 ? [{ id: page * 2 - 1 }, { id: page * 2 }] : [{ id: 5 }] } });
    }));
    const recs = await fetchRestRecords({ kind: 'rest', url: 'https://api.example.com/items', method: 'GET', headers: [], recordsPath: 'data.items', paging: { kind: 'page', param: 'page', start: 1, sizeParam: 'per_page', size: 2, maxPages: 10 } });
    expect(recs).toHaveLength(5);
    expect(calls[0]).toBe('https://api.example.com/items?page=1&per_page=2');
  });

  it('follows cursors and next links, and keeps API keys out of the saved file', async () => {
    vi.stubGlobal('fetch', vi.fn(async (url: string, init: RequestInit) => {
      expect((init.headers as Record<string, string>)['X-Api-Key']).toBe('s3cret');
      const c = new URL(url).searchParams.get('cursor');
      return respond(c ? { rows: [{ n: 2 }], next: null } : { rows: [{ n: 1 }], next: 'abc' });
    }));
    const saved = headersForSaving('https://api.example.com/x', [{ name: 'X-Api-Key', value: 's3cret', secret: true }]);
    expect(saved).toEqual([{ name: 'X-Api-Key', value: '', secret: true }]);
    const recs = await fetchRestRecords({ kind: 'rest', url: 'https://api.example.com/x', method: 'GET', headers: saved, recordsPath: 'rows', paging: { kind: 'cursor', param: 'cursor', cursorPath: 'next', maxPages: 5 } });
    expect(recs).toEqual([{ n: 1 }, { n: 2 }]);

    vi.stubGlobal('fetch', vi.fn(async (url: string) => (url.endsWith('/p2') ? respond([{ n: 2 }]) : respond([{ n: 1 }], { link: '<https://api.example.com/p2>; rel="next"' }))));
    expect(await fetchRestRecords({ kind: 'rest', url: 'https://api.example.com/p1', method: 'GET', headers: [], paging: { kind: 'link', maxPages: 5 } })).toHaveLength(2);
  });

  it('flattens nested records into typed columns', () => {
    const f = recordsToFrame([{ id: 1, user: { name: 'Ann', city: 'Pune' }, joined: '05-03-2024' }, { id: 2, user: { name: 'Bo' } }]);
    expect(f.headers).toEqual(['id', 'user.name', 'user.city', 'joined']);
    expect(f.rows[0]).toEqual([1, 'Ann', 'Pune', 45356]);
    expect(getPath({ a: { b: [{ c: 5 }] } }, 'a.b[0].c')).toBe(5);
  });
});

describe('folder ingestion', () => {
  it('combines every matching file with a Source.Name column', async () => {
    const files = [
      new File(['Region,Sales\nNorth,10\nSouth,20\n'], 'jan.csv'),
      new File(['region,Sales,Returns\nEast,5,1\n'], 'feb.csv'),
      new File(['ignore me'], 'readme.md'),
      new File(['just a note'], 'notes.txt'),
      new File([''], '~$lock.csv'),
    ];
    const keep = filterFolderFiles(files);
    expect(keep.map(f => f.name)).toEqual(['feb.csv', 'jan.csv', 'notes.txt']);
    const f = await combineFiles(keep.map(file => ({ name: file.name, file })), 'dmy');
    expect(f.headers).toEqual(['Source.Name', 'region', 'Sales', 'Returns']);
    expect(f.rows).toEqual([['feb.csv', 'East', 5, 1], ['jan.csv', 'North', 10, null], ['jan.csv', 'South', 20, null]]);
    expect(filterFolderFiles(files, 'j*.csv').map(f => f.name)).toEqual(['jan.csv']);
  });

  it('reads every file in a folder with one date order', async () => {
    const files = [new File(['Date,Units\n05-01-2024,3\n'], 'jan.csv'), new File(['Date,Units\n21-03-2024,4\n'], 'mar.csv')];
    const f = await combineFiles(files.map(file => ({ name: file.name, file })), 'mdy');
    expect(f.rows.map(r => r[1])).toEqual([45296, 45372]);   // 5 Jan and 21 Mar 2024, not 1 May
  });

  it('runs a saved query over a workbook table', async () => {
    const q: SavedQuery = { id: 'q1', name: 'Tea', source: { kind: 'table', table: 'Sales' }, steps: [{ kind: 'filterRows', column: 'Product', op: 'eq', value: 'tea' }, { kind: 'removeColumns', columns: ['Code'] }] };
    const out = await runSavedQuery(q, { dateOrder: 'dmy', table: n => (n === 'Sales' ? sales : null) });
    expect(out.frame.rows).toHaveLength(2);
    expect(out.frame.headers).not.toContain('Code');
    const half = await runSavedQuery(q, { dateOrder: 'dmy', table: () => sales }, { upTo: 1 });
    expect(half.frame.headers).toContain('Code');
  });
});
