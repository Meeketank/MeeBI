import { describe, it, expect } from 'vitest';
import { nextRecent, filterRecent, type RecentEntry } from '../../io/persist';
import { packBackup, readBackup, planRestore, describeRestore } from '../../io/backup';
import { crashedSessions, STALE_MS, type OpenSession } from '../../io/recovery';
import { autoBackupDue, autoBackupName, backupsToPrune, DAY_MS, AUTO_BACKUP_DEFAULTS } from '../../io/autoBackup';
import { createWorkbook, createSheet } from '../workbook';
import { strFromU8, unzipSync } from 'fflate';

const entry = (id: string, savedAt: number, pinned?: boolean): RecentEntry => ({ id, name: `Book ${id}`, savedAt, sheets: 1, tables: 0, reports: 0, pinned });

describe('recent workbooks', () => {
  it('puts the saved workbook first and keeps its pin', () => {
    const list = [entry('a', 3), entry('b', 2, true)];
    const next = nextRecent(list, entry('b', 9));
    expect(next.map(e => e.id)).toEqual(['b', 'a']);
    expect(next[0].pinned).toBe(true);
  });

  it('never pushes a pinned workbook off the end', () => {
    const list = [entry('p', 0, true), ...Array.from({ length: 5 }, (_, i) => entry(`n${i}`, 10 - i))];
    const next = nextRecent(list, entry('new', 99), 3);
    expect(next.map(e => e.id)).toEqual(['new', 'p', 'n0', 'n1']);
  });

  it('searches by every word and lists pinned first', () => {
    const list = [entry('x', 5), { ...entry('y', 1, true), name: 'Sales 2026' }, { ...entry('z', 9), name: 'Sales draft' }];
    expect(filterRecent(list, '').map(e => e.id)).toEqual(['y', 'z', 'x']);
    expect(filterRecent(list, 'sales 2026').map(e => e.id)).toEqual(['y']);
    expect(filterRecent(list, 'nothing')).toEqual([]);
  });
});

describe('backups', () => {
  const wb = (name: string) => { const w = createWorkbook(name); w.sheets = [createSheet('Sheet1', [['Region', 'Sales'], ['North', 10]])]; return w; };

  it('packs every workbook as an openable .meebi file and reads it back', () => {
    const a = wb('Budget'), b = wb('Sales / Q3');
    const bytes = packBackup([{ wb: a, entry: entry(a.id, 100, true) }, { wb: b }], [{ name: 'MARGIN', params: ['x'], expr: 'x*2', lambdaRef: '=LAMBDA(x,x*2)', createdAt: 1 }], 500);
    const { manifest, files } = readBackup(bytes);
    expect(manifest.items.map(i => i.name)).toEqual(['Budget', 'Sales / Q3']);
    expect(manifest.items[0]).toMatchObject({ id: a.id, savedAt: 100, pinned: true });
    expect(manifest.items[1].savedAt).toBe(500);
    expect(manifest.items[1].file).not.toContain('Sales /');
    expect(manifest.trainedFormulas[0].name).toBe('MARGIN');
    const inside = JSON.parse(strFromU8(files[manifest.items[0].file]));
    expect(inside.__format).toBeTruthy();
    expect(inside.sheets[0].rows[1]).toEqual(['North', 10]);
    expect(Object.keys(unzipSync(bytes))).toContain('README.txt');
  });

  it('rejects files that are not backups', () => {
    expect(() => readBackup(new Uint8Array([1, 2, 3]))).toThrow(/not a MeeBI backup/);
  });

  it('never overwrites newer work and restores the open workbook as a copy', () => {
    const items = [
      { id: 'new', name: 'New', savedAt: 5, file: 'f1', sheets: 1 },
      { id: 'older-here', name: 'A', savedAt: 50, file: 'f2', sheets: 1 },
      { id: 'newer-here', name: 'B', savedAt: 5, file: 'f3', sheets: 1 },
      { id: 'open', name: 'C', savedAt: 50, file: 'f4', sheets: 1 },
    ];
    const plan = planRestore(items, [entry('older-here', 10), entry('newer-here', 10), entry('open', 10)], 'open');
    expect(plan.map(p => p.action)).toEqual(['add', 'replace', 'skip-newer', 'copy']);
  });

  it('says what a restore did in plain words', () => {
    expect(describeRestore({ added: 2, replaced: 0, copied: 0, skipped: 1, formulas: 0, failed: [] })).toBe('Restored the backup: 2 added, 1 kept as they are (newer here).');
    expect(describeRestore({ added: 0, replaced: 0, copied: 0, skipped: 0, formulas: 0, failed: ['X'] })).toMatch(/nothing new.*Couldn't read X/);
  });
});

describe('crash recovery', () => {
  const s = (tab: string, wbId: string, beat: number): OpenSession => ({ tab, wbId, name: wbId, beat, opened: 0 });
  it('offers workbooks whose tab stopped beating, newest once per workbook', () => {
    const now = 1_000_000;
    const list = [s('t1', 'a', now - STALE_MS - 1), s('t2', 'a', now - STALE_MS - 50), s('t3', 'b', now - 1000), s('me', 'c', now - STALE_MS - 1)];
    const out = crashedSessions(list, now, 'me');
    expect(out.map(x => x.tab)).toEqual(['t1']);
  });
});

describe('automatic backups', () => {
  it('is due once a day when turned on', () => {
    const now = 10 * DAY_MS;
    expect(autoBackupDue({ ...AUTO_BACKUP_DEFAULTS }, now)).toBe(false);
    expect(autoBackupDue({ ...AUTO_BACKUP_DEFAULTS, enabled: true }, now)).toBe(true);
    expect(autoBackupDue({ ...AUTO_BACKUP_DEFAULTS, enabled: true, lastAt: now - DAY_MS / 2 }, now)).toBe(false);
    expect(autoBackupDue({ ...AUTO_BACKUP_DEFAULTS, enabled: true, lastAt: now - DAY_MS }, now)).toBe(true);
  });

  it('names daily and weekday backups', () => {
    const d = new Date(2026, 9, 26);   // a Monday
    expect(autoBackupName('folder', d)).toBe('MeeBI backup 2026-10-26.meebibackup');
    expect(autoBackupName('desktop', d)).toBe('MeeBI backup (Monday).meebibackup');
  });

  it('prunes only old MeeBI daily backups', () => {
    const names = ['MeeBI backup 2026-10-20.meebibackup', 'MeeBI backup 2026-10-22.meebibackup', 'MeeBI backup 2026-10-21.meebibackup', 'notes.txt', 'MeeBI backup (Monday).meebibackup'];
    expect(backupsToPrune(names, 2)).toEqual(['MeeBI backup 2026-10-20.meebibackup']);
    expect(backupsToPrune(names, 0)).toHaveLength(2);
  });
});
