// Second audit, part C: saving, recovery and automation (items 25–31).
import { describe, it, expect, vi, beforeEach } from 'vitest';

const failSave = { on: false };
vi.mock('../../io/persist', async orig => {
  const real = await orig<typeof import('../../io/persist')>();
  return { ...real, saveLocal: vi.fn(async () => { if (failSave.on) throw new Error('disk full'); }), saveVersion: vi.fn(async () => undefined), keepStorage: vi.fn(async () => true) };
});

import { useStore } from '../../store/store';
import { assemble, DamagedWorkbookError, ROW_CHUNK } from '../../io/persist';
import { packBackup, externalData } from '../../io/backup';
import { scriptOutdated } from '../../python/run';
import { placeColumns } from '../../macros/automate';
import { createWorkbook, createTable } from '../workbook';
import { strFromU8, unzipSync } from 'fflate';
import type { Workbook } from '../types';

/** A stand-in for IndexedDB holding some stored keys. */
function fakeDb(store: Map<string, unknown>): IDBDatabase {
  const get = (k: string) => { const r: { result?: unknown; onsuccess?: () => void; onerror?: () => void } = {}; setTimeout(() => { r.result = store.get(k); r.onsuccess?.(); }, 0); return r; };
  return { transaction: () => ({ objectStore: () => ({ get }) }) } as unknown as IDBDatabase;
}

describe('C26: a missing piece of saved rows', () => {
  const stored = { ...createWorkbook('Ledger'), sheets: [{ ...createWorkbook().sheets[0], name: 'Data', rows: [], rowChunks: ['k0', 'k1', 'k2'] }] } as unknown as Workbook;
  it('is an error naming the sheet and rows, not an empty stretch', async () => {
    const db = fakeDb(new Map<string, unknown>([['k0', [[1]]], ['k2', [[3]]]]));
    const err = await assemble(db, stored).catch(e => e);
    expect(err).toBeInstanceOf(DamagedWorkbookError);
    expect(err.message).toMatch(new RegExp(`rows ${(ROW_CHUNK + 1).toLocaleString()} to ${(2 * ROW_CHUNK).toLocaleString()} of the sheet Data`));
  });
  it('every piece there opens as before', async () => {
    const db = fakeDb(new Map<string, unknown>([['k0', [[1]]], ['k1', [[2]]], ['k2', [[3]]]]));
    const { wb } = await assemble(db, stored);
    expect(wb.sheets[0].rows[ROW_CHUNK]).toEqual([2]);
  });
});

describe('C27: a failed save stops the caller', () => {
  beforeEach(() => { failSave.on = false; });
  it('flushSave rejects when the save fails, and succeeds once it can save', async () => {
    const s = useStore.getState();
    s.openWorkbook(createWorkbook('W'));
    s.commit('edit', wb => ({ ...wb, name: 'W2' }));
    failSave.on = true;
    await expect(useStore.getState().flushSave()).rejects.toThrow(/couldn't be saved/);
    failSave.on = false;
    await expect(useStore.getState().flushSave()).resolves.toBeUndefined();
    expect(useStore.getState().saveError).toBeUndefined();
  });
});

describe('C25: backups say which data they do not carry', () => {
  it('lists big tables in the README and for the toast', () => {
    let wb: Workbook = createWorkbook('Big');
    wb.sheets[0] = { ...wb.sheets[0], rows: [['A'], [1]] };
    wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: 1, c2: 0 }, 'Orders').wb;
    wb = { ...wb, tables: wb.tables.map(t => ({ ...t, big: { view: 'o', fileName: 'orders.csv', kind: 'csv' as const, rows: 5_000_000, columns: [{ name: 'A', type: 'BIGINT' }] } })) };
    expect(externalData(wb)).toEqual(['Orders: orders.csv (5,000,000 rows)']);
    const readme = strFromU8(unzipSync(packBackup([{ wb }], []))['README.txt']);
    expect(readme).toMatch(/NOT INCLUDED/);
    expect(readme).toMatch(/Big > Orders: orders\.csv/);
    expect(externalData(createWorkbook())).toEqual([]);
  });
});

describe('C28: Python changes are tied to the workbook they were made on', () => {
  it('another workbook or newer edits stop them', () => {
    const a = createWorkbook('A');
    expect(scriptOutdated(a, a)).toBeNull();
    expect(scriptOutdated(a, createWorkbook('B'))).toMatch(/Another workbook was opened/);
    expect(scriptOutdated(a, { ...a, name: 'edited' } as typeof a)).toMatch(/changed while the script ran/);
  });
});

describe('C31: copying rows to another sheet', () => {
  it('a column with no matching heading gets its own new column, not another column\'s place', () => {
    expect(placeColumns(['Name', 'Amount', 'Notes'], ['Name', 'Amount'])).toEqual([0, 1, 2]);
    expect(placeColumns(['Region', 'Name'], ['Name', 'Amount'])).toEqual([2, 0]);
    // every source column has a place, and no two share one
    const p = placeColumns(['X', 'Y', 'Name'], ['Name']);
    expect(new Set(p).size).toBe(3);
  });
});
