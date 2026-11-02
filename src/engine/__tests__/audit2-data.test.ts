// Second audit, part B and D32/D33: imports, APIs and refresh that could lose or misplace data.
import { describe, it, expect, afterEach, vi } from 'vitest';
import { flattenRecords, recordsToGrid, MAX_EXPANDED_ROWS } from '../../io/connectors';
import { fetchRestRecords, fetchGraphqlRecords, recordsToFrame, firstRowIsHeadings, headersForSaving, resolveHeaders, headersForPage, appendAll } from '../../io/rest';
import { appendRows, rowsAfter, incrementalSql } from '../incremental';
import { runSteps, MERGE_ROW_LIMIT, type Frame } from '../pipeline';
import { rememberFile, fileAvailable } from '../../io/connectorSources';
import { dbResultToFrame } from '../../io/databases';
import { runSavedQuery } from '../../io/sources';
import type { SavedQuery } from '../queries';

const respond = (body: unknown, headers: Record<string, string> = {}) => new Response(JSON.stringify(body), { status: 200, headers: { 'content-type': 'application/json', ...headers } });
afterEach(() => { vi.unstubAllGlobals(); });

describe('B14/B15: flattening nested JSON', () => {
  it('a field called "a.b" and a nested a → b both keep their value (B14)', () => {
    const rows = flattenRecords([{ 'a.b': 1, a: { b: 2 } }]);
    const vals = Object.values(rows[0]);
    expect(vals.sort()).toEqual([1, 2]);
    expect(Object.keys(rows[0])).toEqual(['a.b', 'a.b (2)']);
  });
  it('rows cut at the cap say so (B15)', () => {
    const items = Array.from({ length: 2100 }, (_, i) => ({ k: i }));
    const recs = Array.from({ length: 1000 }, (_, i) => ({ id: i, lines: items }));
    const out = flattenRecords(recs);
    expect(out.length).toBe(MAX_EXPANDED_ROWS);
    expect(out.partial).toMatch(/only the first 2,000,000 were kept/);
  }, 60000);
  it('a list under the cap has no note', () => {
    expect(flattenRecords([{ id: 1, lines: [{ k: 1 }, { k: 2 }] }]).partial).toBeUndefined();
    expect(recordsToGrid(flattenRecords([{ id: 1, lines: [{ k: 1 }, { k: 2 }] }]))).toHaveLength(3);
  });
});

describe('B16: an API list of plain arrays', () => {
  it('keeps the first record when there is no heading row', () => {
    const f = recordsToFrame([[1, 100], [2, 200]]);
    expect(f.headers).toEqual(['Column1', 'Column2']);
    expect(f.rows).toEqual([[1, 100], [2, 200]]);
  });
  it('uses a text first row as headings', () => {
    const f = recordsToFrame([['id', 'amount'], [1, 100]]);
    expect(f.headers).toEqual(['id', 'amount']);
    expect(f.rows).toEqual([[1, 100]]);
    expect(firstRowIsHeadings([['x', 'y'], ['x', 'z']])).toBe(false);
  });
});

describe('B17/B18/D32/D33/V69: REST paging', () => {
  it('says when paging stopped at Max pages (B17)', async () => {
    vi.stubGlobal('fetch', vi.fn(async (url: string) => respond({ items: [{ p: new URL(url).searchParams.get('page') }, { p: 'x' }] })));
    const recs = await fetchRestRecords({ kind: 'rest', url: 'https://api.example.com/i', method: 'GET', headers: [], recordsPath: 'items', paging: { kind: 'page', param: 'page', start: 1, sizeParam: 'n', size: 2, maxPages: 3 } });
    expect(recs).toHaveLength(6);
    expect(recs.partial).toMatch(/Stopped after 3 pages/);
    const f = recordsToFrame(recs);
    expect(f.partial).toMatch(/Raise Max pages/);
  });
  it('a complete list has no note', async () => {
    vi.stubGlobal('fetch', vi.fn(async () => respond({ items: [{ p: 1 }] })));
    const recs = await fetchRestRecords({ kind: 'rest', url: 'https://api.example.com/i', method: 'GET', headers: [], recordsPath: 'items', paging: { kind: 'page', param: 'page', start: 1, sizeParam: 'n', size: 2, maxPages: 3 } });
    expect(recs.partial).toBeUndefined();
  });
  it('one page of 200,000 records loads (B18)', async () => {
    const big = Array.from({ length: 200_000 }, (_, i) => ({ i }));
    vi.stubGlobal('fetch', vi.fn(async (url: string) => (url.endsWith('p2') ? respond([]) : respond(big, { link: '<https://api.example.com/p2>; rel="next"' }))));
    const recs = await fetchRestRecords({ kind: 'rest', url: 'https://api.example.com/p1', method: 'GET', headers: [], paging: { kind: 'link', maxPages: 5 } });
    expect(recs).toHaveLength(200_000);
    const out: number[] = [];
    appendAll(out, Array.from({ length: 500_000 }, (_, i) => i));
    expect(out).toHaveLength(500_000);
  });
  it('API keys are not sent to a next page on another site (D32)', async () => {
    const seen: { url: string; key?: string }[] = [];
    vi.stubGlobal('fetch', vi.fn(async (url: string, init: RequestInit) => {
      seen.push({ url, key: (init.headers as Record<string, string>)['X-Api-Key'] });
      return url.includes('evil') ? respond([{ n: 2 }]) : respond([{ n: 1 }], { link: '<https://evil.example.net/p2>; rel="next"' });
    }));
    await fetchRestRecords({ kind: 'rest', url: 'https://api.example.com/p1', method: 'GET', headers: [{ name: 'X-Api-Key', value: 'dummy' }], paging: { kind: 'link', maxPages: 5 } });
    expect(seen[0].key).toBe('dummy');
    expect(seen[1].url).toContain('evil');
    expect(seen[1].key).toBeUndefined();
    expect(headersForPage('https://a.com/x', 'https://a.com/y', { Authorization: 't' })).toEqual({ Authorization: 't' });
  });
  it('two connections on one host keep their own keys (D33)', () => {
    headersForSaving('https://api.example.com/sales', [{ name: 'Authorization', value: 'key-A', secret: true }]);
    headersForSaving('https://api.example.com/hr', [{ name: 'Authorization', value: 'key-B', secret: true }]);
    const blank = [{ name: 'Authorization', value: '', secret: true }];
    expect(resolveHeaders('https://api.example.com/sales', blank).Authorization).toBe('key-A');
    expect(resolveHeaders('https://api.example.com/hr', blank).Authorization).toBe('key-B');
  });
  it('a cursor that repeats stops paging and says so (V69)', async () => {
    let n = 0;
    vi.stubGlobal('fetch', vi.fn(async () => respond({ rows: [{ n: n++ }], next: 'same' })));
    const recs = await fetchRestRecords({ kind: 'rest', url: 'https://api.example.com/x', method: 'GET', headers: [], recordsPath: 'rows', paging: { kind: 'cursor', param: 'cursor', cursorPath: 'next', maxPages: 50 } });
    expect(recs).toHaveLength(2);
    expect(recs.partial).toMatch(/same next page twice/);
  });
});

describe('B19: GraphQL data with errors', () => {
  it('keeps the data but marks it partial', async () => {
    vi.stubGlobal('fetch', vi.fn(async () => respond({ data: { items: [{ id: 1, price: null }] }, errors: [{ message: 'price failed', path: ['items', 0, 'price'] }] })));
    const recs = await fetchGraphqlRecords({ kind: 'graphql', url: 'https://g.example.com', headers: [], query: '{ items { id price } }', recordsPath: 'items' });
    expect(recs).toHaveLength(1);
    expect(recs.partial).toMatch(/1 error.*price failed \(at items\.0\.price\)/);
  });
});

describe('B20/B21: incremental refresh', () => {
  const old: Frame = { headers: ['ID', 'At'], rows: [[1, 10], [2, 20]] };
  it('a column only the new rows have is kept (B20)', () => {
    const all = appendRows(old, { headers: ['ID', 'At', 'NewAmount'], rows: [[3, 30, 99]] });
    expect(all.headers).toEqual(['ID', 'At', 'NewAmount']);
    expect(all.rows).toEqual([[1, 10, null], [2, 20, null], [3, 30, 99]]);
  });
  it('a late row with the latest timestamp comes in, without doubling the old one (B21)', () => {
    const source: Frame = { headers: ['ID', 'At'], rows: [[1, 10], [2, 20], [4, 20], [3, 30]] };
    const fresh = rowsAfter(source, 'At', 20, true);
    expect(fresh.rows).toEqual([[2, 20], [4, 20], [3, 30]]);
    const all = appendRows(old, fresh, { column: 'At', value: 20 });
    expect(all.rows.map(r => r[0]).sort()).toEqual([1, 2, 3, 4]);
    expect(incrementalSql('SELECT * FROM t', 'At', 20, false, 'duckdb', true)).toMatch(/>= 20$/);
  });
});

describe('B22: two different files with the same name', () => {
  it('each keeps its own key, so a refresh reads the right one', () => {
    const a = new File(['x,y\n1,2'], 'sales.csv', { lastModified: 1 });
    const b = new File(['x,y\n9,9,9'], 'sales.csv', { lastModified: 2 });
    const ka = rememberFile(a), kb = rememberFile(b);
    expect(ka).toBe('sales.csv');
    expect(kb).toBe('sales.csv#2');
    expect(fileAvailable(ka) && fileAvailable(kb)).toBe(true);
    expect(rememberFile(a)).toBe('sales.csv');
  });
});

describe('B23: a merge that would make too many rows', () => {
  it('stops before building the rows', () => {
    const left: Frame = { headers: ['K', 'A'], rows: Array.from({ length: 3000 }, (_, i) => ['k', i]) };
    const right: Frame = { headers: ['K', 'B'], rows: Array.from({ length: 3000 }, (_, i) => ['k', i]) };
    const res = runSteps(left, [{ kind: 'merge', table: 'R', leftKey: 'K', rightKey: 'K', join: 'inner', columns: ['B'] }], { table: () => right });
    expect(res.error?.message).toMatch(/would make 9,000,000 rows/);
    expect(MERGE_ROW_LIMIT).toBeLessThan(9_000_000);
  });
  it('an ordinary merge runs', () => {
    const res = runSteps({ headers: ['K'], rows: [['a'], ['b']] }, [{ kind: 'merge', table: 'R', leftKey: 'K', rightKey: 'K', join: 'left', columns: ['V'] }], { table: () => ({ headers: ['K', 'V'], rows: [['a', 1]] }) });
    expect(res.frame.rows).toEqual([['a', 1], ['b', null]]);
  });
});

describe('B24: SQLite/Parquet row caps are said', () => {
  it('a truncated database read carries a note, and big IDs keep their digits', () => {
    const f = dbResultToFrame({ columns: [{ name: 'ID', type: 'INTEGER' }], rows: [[9007199254740993n]], truncated: true });
    expect(f.rows[0][0]).toBe('9007199254740993');
    expect(f.partial).toMatch(/Only the first 1 rows were read/);
  });
  it('a partial source makes the query result say so', async () => {
    const src: Frame = { headers: ['A'], rows: [[1]], partial: 'Only some rows.' };
    const q: SavedQuery = { id: 'q', name: 'Q', source: { kind: 'table', table: 'S' }, steps: [] };
    const out = await runSavedQuery(q, { dateOrder: 'dmy', table: () => src });
    expect(out.truncated).toBe(true);
    expect(out.note).toBe('Only some rows.');
  });
});
