import { describe, it, expect } from 'vitest';
import { unpackFiles, dataBridges } from '../../io/desktopData';

function pack(files: [string, string][]): Uint8Array {
  const enc = new TextEncoder();
  const parts: number[] = [];
  const u32 = (n: number) => parts.push(n & 255, (n >> 8) & 255, (n >> 16) & 255, (n >>> 24) & 255);
  u32(files.length);
  for (const [n, d] of files) { const nb = enc.encode(n); const db = enc.encode(d); u32(nb.length); parts.push(...nb); u32(db.length); parts.push(...db); }
  return new Uint8Array(parts);
}

describe('desktop data bridge', () => {
  it('unpacks the files a folder read sends', () => {
    const files = unpackFiles(pack([['a.csv', 'x,y\n1,2'], ['Ventes é.txt', '']]).buffer as ArrayBuffer);
    expect(files.map(f => f.name)).toEqual(['a.csv', 'Ventes é.txt']);
    expect(new TextDecoder().decode(files[0].data)).toBe('x,y\n1,2');
    expect(files[1].data.length).toBe(0);
    expect(unpackFiles(new Uint8Array(0))).toEqual([]);
  });

  it('refuses a message that was cut short', () => {
    const b = pack([['a.csv', 'hello']]);
    expect(() => unpackFiles(b.subarray(0, b.length - 2))).toThrow(/cut short/);
  });

  it('calls the native commands with the arguments they expect', async () => {
    const calls: [string, unknown][] = [];
    const invoke = async <T,>(cmd: string, args?: Record<string, unknown>): Promise<T> => {
      calls.push([cmd, args]);
      if (cmd === 'db_kinds') return ['postgres', 'sqlite'] as T;
      if (cmd === 'db_test') return { version: null } as T;
      if (cmd === 'db_query') throw 'password authentication failed';
      return null as T;
    };
    const { db } = await dataBridges(invoke);
    expect(db.kinds).toEqual(['postgres', 'sqlite']);
    const conn = { kind: 'postgres' as const, host: 'h', database: 'd' };
    expect(await db.test(conn, 'pw', true)).toEqual({ version: undefined });
    expect(calls[1]).toEqual(['db_test', { conn, password: 'pw', remember: true }]);
    await expect(db.query(conn, 'SELECT 1', 10)).rejects.toThrow('password authentication failed');
    expect(calls[2]).toEqual(['db_query', { conn, sql: 'SELECT 1', limit: 10, password: null }]);
  });
});
