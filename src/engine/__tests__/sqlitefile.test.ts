import { describe, it, expect } from 'vitest';
import { readFileSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createRequire } from 'node:module';
import { SqliteFile, parseCreateTable } from '../../io/sqliteFile';
import { bytesToFrame } from '../../io/connectorSources';

// real database files are made with Node's built-in SQLite (Node 22.5 and later)
type Db = { exec(sql: string): void; prepare(sql: string): { run(...a: unknown[]): void }; close(): void };
let DatabaseSync: (new (file: string) => Db) | null = null;
try { DatabaseSync = (createRequire(import.meta.url)('node:sqlite') as { DatabaseSync: new (file: string) => Db }).DatabaseSync; } catch { DatabaseSync = null; }

function makeDb(build: (db: Db) => void, pageSize = 512): Uint8Array {
  const dir = mkdtempSync(join(tmpdir(), 'meebi-sqlite-'));
  const file = join(dir, 'test.db');
  try {
    const db = new DatabaseSync!(file);
    db.exec(`PRAGMA page_size = ${pageSize}; PRAGMA journal_mode = DELETE;`);
    build(db);
    db.close();
    return new Uint8Array(readFileSync(file));
  } finally { rmSync(dir, { recursive: true, force: true }); }
}

describe('CREATE TABLE columns', () => {
  it('reads names, types and the rowid column', () => {
    const t = parseCreateTable('CREATE TABLE "Order Lines" (id INTEGER PRIMARY KEY, [unit price] NUMERIC(10, 2) NOT NULL, "a""b" TEXT DEFAULT \'x,y\', `c` , d DATE, CONSTRAINT fk FOREIGN KEY (d) REFERENCES x(y))');
    expect(t.columns).toEqual([
      { name: 'id', type: 'INTEGER', rowid: true },
      { name: 'unit price', type: 'NUMERIC(10, 2)', rowid: false },
      { name: 'a"b', type: 'TEXT', rowid: false },
      { name: 'c', type: '', rowid: false },
      { name: 'd', type: 'DATE', rowid: false },
    ]);
    expect(t.withoutRowid).toBe(false);
    expect(parseCreateTable('CREATE TABLE k (a TEXT PRIMARY KEY, b) WITHOUT ROWID').withoutRowid).toBe(true);
    expect(parseCreateTable('CREATE TABLE b (id INT PRIMARY KEY)').columns[0].rowid).toBe(false);
    expect(parseCreateTable('CREATE TABLE b (id INTEGER, n TEXT, PRIMARY KEY ("id"))').columns[0].rowid).toBe(true);
    expect(parseCreateTable('CREATE TABLE b (id INTEGER, n TEXT, PRIMARY KEY (id, n))').columns[0].rowid).toBe(false);
  });

  it('refuses files that are not SQLite', () => {
    expect(() => new SqliteFile(new TextEncoder().encode('a,b\n1,2'))).toThrow(/not a SQLite/);
  });
});

describe.skipIf(!DatabaseSync)('SQLite files in the browser', () => {
  const bytes = () => makeDb(db => {
    db.exec(`CREATE TABLE sales (id INTEGER PRIMARY KEY, region TEXT, amount REAL, day DATE, big INTEGER, note TEXT, pic BLOB);
             CREATE TABLE keyed (k TEXT PRIMARY KEY, v INTEGER) WITHOUT ROWID;
             CREATE VIEW north AS SELECT * FROM sales WHERE region = 'North';
             CREATE INDEX ix ON sales(region);`);
    const ins = db.prepare('INSERT INTO sales (region, amount, day, big, note, pic) VALUES (?, ?, ?, ?, ?, ?)');
    db.exec('BEGIN');
    for (let i = 1; i <= 3000; i++) ins.run(i % 2 ? 'North' : 'Süd', i * 1.5, `2024-01-${String((i % 28) + 1).padStart(2, '0')}`, i === 7 ? -123456789012 : i, i === 5 ? 'x'.repeat(5000) : null, i === 3 ? new Uint8Array([1, 2, 255]) : null);
    db.exec('COMMIT');
    db.exec('ALTER TABLE sales ADD COLUMN later TEXT');
    db.exec("UPDATE sales SET later = 'yes' WHERE id = 3000; INSERT INTO sales (id, big) VALUES (5000, 9007199254740993)");
  });

  it('lists tables (not views or indexes) with their columns', () => {
    const f = new SqliteFile(bytes());
    expect(f.tables().map(t => t.name)).toEqual(['sales', 'keyed']);
    expect(f.tables()[0].columns.map(c => c.name)).toEqual(['id', 'region', 'amount', 'day', 'big', 'note', 'pic', 'later']);
  });

  it('reads every row across pages, overflow pages and later columns', () => {
    const r = new SqliteFile(bytes()).read('sales');
    expect(r.rows).toHaveLength(3001);
    expect(r.rows[0]).toEqual([1, 'North', 1.5, '2024-01-02', 1, null, null, null]);
    expect(r.rows[1][1]).toBe('Süd');
    expect(r.rows[2][6]).toBe('0x0102FF');
    expect((r.rows[4][5] as string).length).toBe(5000);
    expect(r.rows[6][4]).toBe(-123456789012);
    expect(r.rows[2999][7]).toBe('yes');
    expect(r.rows[3000]).toEqual([5000, null, null, null, '9007199254740993', null, null, null]);
    expect(r.columns[3]).toEqual({ name: 'day', type: 'DATE' });
  });

  it('stops at a row limit and explains tables it cannot read', () => {
    const f = new SqliteFile(bytes());
    const r = f.read('SALES', 10);
    expect(r.rows).toHaveLength(10);
    expect(r.truncated).toBe(true);
    expect(() => f.read('keyed')).toThrow(/WITHOUT ROWID/);
    expect(() => f.read('missing')).toThrow(/not in this database/);
  });

  it('becomes a frame with typed dates', async () => {
    const fr = await bytesToFrame(bytes(), 'sqlite', { table: 'sales' }, 'dmy');
    expect(fr.headers[3]).toBe('day');
    expect(typeof fr.rows[0][3]).toBe('number');
    expect(fr.formats?.[3]).toBe('dd-mm-yyyy');
  });

  it('reads files with large pages too', () => {
    const b = makeDb(db => { db.exec("CREATE TABLE t (a, b); INSERT INTO t VALUES (1, 'one'), (2.5, x'00');"); }, 65536);
    expect(new SqliteFile(b).read('t')).toEqual({ columns: [{ name: 'a', type: '' }, { name: 'b', type: '' }], rows: [[1, 'one'], [2.5, '0x00']] });
  });
});
