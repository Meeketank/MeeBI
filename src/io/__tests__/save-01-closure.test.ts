// SAVE-01 (launch QA handoff, 18 Nov 2026): the closure test for browser autosave across two tabs.
//
// Each "tab" here is its own copy of the store, the persistence module and the tab messages (fresh
// modules, as a real tab has), over one shared simulated IndexedDB, as two real tabs share one
// origin's database. The tabs talk over an in-memory bus standing in for BroadcastChannel; a tab
// can be cut off from it to check the revision check on disk alone stops a stale write.
//
// The workbook is the one from the live run: 4,500 data rows under a header, column B all 2,
// A4501 = Run-4500. Values are verified by a fresh read from storage in a separate, read-only
// "inspector" (loadLocal only reads: it publishes no revision and tells no tab anything).

import 'fake-indexeddb/auto';
import { describe, it, expect, vi } from 'vitest';
import type { Workbook, Raw } from '../../engine/types';
import { createWorkbook, createSheet, setCells } from '../../engine/workbook';

const wait = (ms: number) => new Promise(r => setTimeout(r, ms));
const SETTLE = 1000;   // autosave waits 700 ms after an edit

interface Port { postMessage(m: unknown): void; onmessage: ((e: { data: unknown }) => void) | null; close(): void; cut?: boolean }
function makeBus() {
  const ports = new Set<Port>();
  return {
    port(): Port {
      const p: Port = {
        onmessage: null,
        postMessage(m) { if (p.cut) return; for (const o of ports) if (o !== p && !o.cut) queueMicrotask(() => o.onmessage?.({ data: m })); },
        close() { ports.delete(p); },
      };
      ports.add(p);
      return p;
    },
  };
}
type Bus = ReturnType<typeof makeBus>;

async function openTab(bus: Bus) {
  vi.resetModules();
  const store = await import('../../store/store');
  const persist = await import('../persist');
  const tabs = await import('../../store/tabs');
  let port: Port | null = null;
  tabs.startTabSync(
    () => (store.useStore.getState().started ? store.useStore.getState().wb.id : null),
    id => store.useStore.getState().saveConflictFound(id),
    () => (port = bus.port()),
  );
  const st = () => store.useStore.getState();
  return {
    st, persist,
    status: () => store.saveStatus(st()),
    unsaved: () => store.hasUnsavedWork(),
    /** Open the workbook from this browser's storage, as the recent list does. */
    async open(id: string) { const w = await persist.loadLocal(id); expect(w).not.toBeNull(); st().openWorkbook(w!); },
    /** Type a value into column B of a 1-based row (B10 → row 10). */
    setB(row: number, v: Raw) { st().commit(`B${row}`, w => ({ ...w, sheets: [setCells(w.sheets[0], [{ r: row - 1, c: 1, v }])] })); },
    b: (row: number) => st().wb.sheets[0].rows[row - 1]?.[1],
    /** Stop hearing (and telling) the other tabs: only the revision on disk is left to catch a conflict. */
    cut() { port!.cut = true; },
  };
}

/** A read-only look at what is stored (a fresh read, never a save). */
async function inspect(id: string) {
  vi.resetModules();
  const persist = await import('../persist');
  const w = (await persist.loadLocal(id))!;
  const rev = (await persist.revisionInfo(id)).onDisk;
  return { b: (row: number) => w.sheets[0].rows[row - 1]?.[1], a: (row: number) => w.sheets[0].rows[row - 1]?.[0], rows: w.sheets[0].rows.length, rev };
}

function runWorkbook(): Workbook {
  const wb = createWorkbook('Runs');
  const data: Raw[][] = [['Run', 'Value']];
  for (let i = 1; i <= 4500; i++) data.push([`Run-${i}`, 2]);
  return { ...wb, sheets: [createSheet('Sheet1', data)] };
}

/** Store the workbook as an import would, then return its id. */
async function seed(): Promise<string> {
  vi.resetModules();
  const persist = await import('../persist');
  const wb = runWorkbook();
  await persist.saveLocal(wb);
  return wb.id;
}

describe('SAVE-01 closure test: one 4,500-row workbook in two tabs', () => {
  it('steps 1 to 3: opening publishes nothing, A\'s edit is verified on disk, stale B is refused and says unsaved', async () => {
    const bus = makeBus();
    const id = await seed();
    const before = await inspect(id);
    expect(before.rows).toBe(4501);
    expect(before.a(4501)).toBe('Run-4500');

    // 1. both tabs open the workbook before any edit; startup saves (if any) settle
    const A = await openTab(bus), B = await openTab(bus);
    await A.open(id);
    await B.open(id);
    await wait(SETTLE);
    // opening an unchanged workbook writes no new revision, so neither tab is put into conflict
    expect((await inspect(id)).rev).toBe(before.rev);
    expect(A.status()).toBe('saved');
    expect(B.status()).toBe('saved');
    expect(A.st().saveConflict || B.st().saveConflict).toBe(false);
    expect(await A.persist.lastOpenedId()).toBe(id);   // "pick up where you left off" is still kept

    // 2. A edits B10; while the write is owed the badge says so, never "saved"
    A.setB(10, 1017);
    expect(A.status()).toBe('unsaved');
    await wait(SETTLE);
    expect(A.status()).toBe('saved');
    const afterA = await inspect(id);
    expect(afterA.b(10)).toBe(1017);
    expect(afterA.rev).not.toBe(before.rev);
    // the verifying read itself published nothing
    expect((await inspect(id)).rev).toBe(afterA.rev);
    // B heard A's save: the conflict shows at once, ahead of B's earlier successful open
    expect(B.status()).toBe('conflict');

    // 3. stale B edits B2500: it is not written, and B keeps saying it is unsaved
    B.setB(2500, 2028);
    expect(B.b(2500)).toBe(2028);
    await wait(SETTLE);
    expect(B.status()).toBe('conflict');
    expect(B.unsaved()).toBe(true);
    await expect(B.st().flushSave()).rejects.toThrow(/another tab/);   // the page closing: still nothing written
    const reopened = await inspect(id);
    expect(reopened.b(10)).toBe(1017);
    expect(reopened.b(2500)).toBe(2);
    expect(reopened.a(4501)).toBe('Run-4500');
    expect(reopened.rows).toBe(4501);
    expect(reopened.rev).toBe(afterA.rev);
  });

  it('step 3 without the message between tabs: the revision on disk alone refuses the stale write', async () => {
    const bus = makeBus();
    const id = await seed();
    const A = await openTab(bus), B = await openTab(bus);
    await A.open(id); await B.open(id);
    B.cut();
    A.setB(10, 3141);
    await wait(SETTLE);
    expect(B.status()).toBe('saved');   // B has not heard yet: its own copy is still the one it saved
    B.setB(2500, 2718);
    expect(B.status()).toBe('unsaved');   // the visible edit is never shown as saved
    await wait(SETTLE);
    expect(B.status()).toBe('conflict');
    expect(B.unsaved()).toBe(true);
    const r = await inspect(id);
    expect([r.b(10), r.b(2500), r.a(4501)]).toEqual([3141, 2, 'Run-4500']);
  });

  it('step 4: near-simultaneous edits; "Load the newer copy" restores what is stored', async () => {
    const bus = makeBus();
    const id = await seed();
    const A = await openTab(bus), B = await openTab(bus);
    await A.open(id); await B.open(id);
    A.setB(10, 111);
    B.setB(2500, 222);
    await wait(SETTLE + 500);
    const r = await inspect(id);
    // exactly one tab's edit was written, the other tab shows the conflict, the workbook reads whole
    const aWon = r.b(10) === 111;
    expect(aWon ? r.b(2500) : r.b(10)).toBe(2);
    expect(r.a(4501)).toBe('Run-4500');
    const [winner, loser, mine] = aWon ? [A, B, 2500] as const : [B, A, 10] as const;
    expect(loser.status()).toBe('conflict');
    expect(winner.status()).not.toBe('conflict');

    // the loser loads the newer copy: its own edit is dropped, nothing is written, saving resumes
    expect(await loser.st().loadNewerCopy()).toBe(true);
    expect(loser.b(mine)).toBe(2);
    expect(loser.b(aWon ? 10 : 2500)).toBe(aWon ? 111 : 222);
    expect(loser.status()).toBe('saved');
    expect((await inspect(id)).rev).toBe(r.rev);
    await wait(SETTLE);
    expect(winner.status()).toBe('saved');   // loading publishes nothing, so the winner is not disturbed
    loser.setB(mine, 333);
    await wait(SETTLE);
    expect(loser.status()).toBe('saved');
    const both = await inspect(id);
    expect([both.b(10), both.b(2500)]).toEqual(aWon ? [111, 333] : [333, 222]);
  });

  it('step 4: "Keep this tab\'s copy" overwrites only when chosen, and the other tab detects it', async () => {
    const bus = makeBus();
    const id = await seed();
    const A = await openTab(bus), B = await openTab(bus);
    await A.open(id); await B.open(id);
    A.setB(10, 1017);
    await wait(SETTLE);
    B.setB(2500, 2028);
    await wait(SETTLE);
    expect(B.status()).toBe('conflict');
    // without the choice, no path of B writes: autosave, a flush, a further edit
    B.setB(2600, 7);
    await wait(SETTLE);
    await B.st().flushSave().catch(() => undefined);
    expect((await inspect(id)).b(2500)).toBe(2);

    const stopped = () => B.st().toasts.filter(t => /stopped saving|Or keep this tab/.test(t.msg));
    expect(stopped()).toHaveLength(2);

    // the explicit choice: B's copy is saved over A's
    expect(await B.st().keepThisCopy()).toBe(true);
    expect(B.status()).toBe('saved');
    // the "stopped saving" messages go once the copy is kept, so they no longer contradict "Saved"
    expect(stopped()).toHaveLength(0);
    const kept = await inspect(id);
    expect([kept.b(10), kept.b(2500), kept.b(2600), kept.a(4501)]).toEqual([2, 2028, 7, 'Run-4500']);
    await wait(50);
    // A is told, shows the conflict, and its next edit is not written over B's copy
    expect(A.status()).toBe('conflict');
    A.setB(11, 5);
    await wait(SETTLE);
    expect((await inspect(id)).b(11)).toBe(2);
  });

  it('"Keep this tab\'s copy" works with no edit waiting (it used to do nothing then)', async () => {
    const bus = makeBus();
    const id = await seed();
    const A = await openTab(bus), B = await openTab(bus);
    await A.open(id); await B.open(id);
    B.setB(2500, 2028);
    await wait(SETTLE);
    expect(A.status()).toBe('conflict');
    expect(A.unsaved()).toBe(false);
    expect(await A.st().keepThisCopy()).toBe(true);
    expect((await inspect(id)).b(2500)).toBe(2);
    await wait(50);
    expect(B.status()).toBe('conflict');
  });

  it('a stale tab writes nothing when it closes or switches workbook, and reopening gives the fresh copy', async () => {
    const bus = makeBus();
    const id = await seed();
    const A = await openTab(bus), B = await openTab(bus);
    await A.open(id); await B.open(id);
    A.setB(10, 1017);
    await wait(SETTLE);
    const rev = (await inspect(id)).rev;

    // close: the stale edit is not written, and the person is told
    B.setB(2500, 1);
    B.st().closeWorkbook();
    await wait(SETTLE);
    expect((await inspect(id)).rev).toBe(rev);
    expect(B.st().toasts.some(t => /were not saved: another tab saved a newer copy/.test(t.msg))).toBe(true);

    // reopen from the start screen: the fresh copy, saving normally again
    await B.open(id);
    expect(B.b(10)).toBe(1017);
    expect(B.status()).toBe('saved');
    await wait(SETTLE);
    expect(A.status()).toBe('saved');   // B reopening did not put A into conflict

    // switch workbook while stale: the stale edit of the one being left is not written
    A.setB(11, 11);
    await wait(SETTLE);
    const rev2 = (await inspect(id)).rev;
    B.setB(2500, 3);
    B.st().openWorkbook(createWorkbook('Other'));
    await wait(SETTLE);
    expect((await inspect(id)).rev).toBe(rev2);
    expect((await inspect(id)).b(2500)).toBe(2);
  });

  it('a save that failed is retried, and the retry is refused once another tab has saved', async () => {
    const bus = makeBus();
    const id = await seed();
    const A = await openTab(bus), B = await openTab(bus);
    await A.open(id); await B.open(id);
    B.cut();
    const proto = IDBObjectStore.prototype as unknown as { put: (...a: unknown[]) => unknown };
    const realPut = proto.put;
    proto.put = function () { throw new DOMException('The quota has been exceeded.', 'QuotaExceededError'); };
    try {
      B.setB(2500, 2028);
      await wait(SETTLE);
      expect(B.status()).toBe('error');
    } finally { proto.put = realPut; }
    A.setB(10, 1017);
    await wait(SETTLE);
    const rev = (await inspect(id)).rev;
    // the automatic retry (15 s later) checks the revision on disk again and stops
    await wait(15_500);
    expect(B.status()).toBe('conflict');
    expect(B.unsaved()).toBe(true);
    const r = await inspect(id);
    expect([r.rev, r.b(10), r.b(2500), r.a(4501)]).toEqual([rev, 1017, 2, 'Run-4500']);
  }, 40_000);

  it('step 5: one tab, an edit, then leaving at once (close or page hide) keeps the edit', async () => {
    const bus = makeBus();
    const id = await seed();
    const T = await openTab(bus);
    await T.open(id);
    // closing the workbook straight after an edit: its save starts now, not on a timer
    T.setB(10, 42);
    expect(T.status()).toBe('unsaved');
    expect(T.unsaved()).toBe(true);
    T.st().closeWorkbook();
    await T.open(id);   // reopening waits for that save
    expect(T.b(10)).toBe(42);
    // a reload: the page-hide handler flushes the owed save before the tab goes
    T.setB(2500, 43);
    await T.st().flushSave();
    expect(T.unsaved()).toBe(false);
    const r = await inspect(id);
    expect([r.b(10), r.b(2500), r.a(4501)]).toEqual([42, 43, 'Run-4500']);
  });

  it('switching to another workbook right after an edit writes the edit of the one left', async () => {
    const bus = makeBus();
    const id = await seed();
    const T = await openTab(bus);
    await T.open(id);
    T.setB(10, 55);
    T.st().openWorkbook(createWorkbook('Other'));
    expect(T.unsaved()).toBe(true);
    await wait(SETTLE);
    expect((await inspect(id)).b(10)).toBe(55);
  });
});
