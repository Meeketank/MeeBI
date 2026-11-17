// QA release blocker (local workbook corruption): two browser tabs edit different rows of the same
// workbook of more than 2,000 rows and both autosave. Before the fix both saves "succeeded" and the
// workbook no longer opened, because the second save's manifest pointed at a row chunk the first
// save had deleted. Now the second save is rejected (nothing of it is written, nothing deleted) and
// the workbook opens with the first tab's edit; the person can then keep either copy.
//
// Each "tab" is its own copy of the persistence module (its own memory of what is on disk), over
// one shared simulated IndexedDB, as two real tabs share one origin's database.

import 'fake-indexeddb/auto';
import { describe, it, expect, vi } from 'vitest';
import type { Workbook, Raw } from '../../engine/types';
import { createWorkbook, createSheet, setCells } from '../../engine/workbook';

type Persist = typeof import('../persist');
async function openTab(): Promise<Persist> {
  vi.resetModules();
  return await import('../persist');
}

function bigWorkbook(rows = 4500): Workbook {
  const wb = createWorkbook('Orders');
  const data: Raw[][] = [['Order', 'Amount']];
  for (let i = 1; i < rows; i++) data.push([`ORD-${i}`, i]);
  return { ...wb, sheets: [createSheet('Sheet1', data)] };
}
const edit = (wb: Workbook, r: number, v: Raw): Workbook => ({ ...wb, sheets: [setCells(wb.sheets[0], [{ r, c: 1, v }])] });

describe('two tabs saving the same large workbook', () => {
  it('never leaves a workbook that cannot be reopened; the later save is rejected explicitly', async () => {
    const setup = await openTab();
    const wb = bigWorkbook();
    await setup.saveLocal(wb);

    // both tabs open the saved workbook
    const tabA = await openTab();
    const tabB = await openTab();
    const a = (await tabA.loadLocal(wb.id))!;
    const b = (await tabB.loadLocal(wb.id))!;
    expect(a.sheets[0].rows.length).toBe(4500);

    // tab A edits a row in the first chunk, tab B a row in the second chunk
    await tabA.saveLocal(edit(a, 10, 'A edit'));
    await expect(tabB.saveLocal(edit(b, 2500, 'B edit'))).rejects.toMatchObject({ name: 'WorkbookConflictError' });

    // reopen (a fresh tab): it opens, whole, with tab A's edit and B's rejected edit absent
    const reopen = await openTab();
    const back = (await reopen.loadLocal(wb.id))!;
    expect(back).not.toBeNull();
    expect(back.sheets[0].rows.length).toBe(4500);
    expect(back.sheets[0].rows[10][1]).toBe('A edit');
    expect(back.sheets[0].rows[2500][1]).toBe(2500);
    expect(back.sheets[0].rows[4499][0]).toBe('ORD-4499');

    // the rejected tab keeps being rejected (it never writes over the newer copy) ...
    await expect(tabB.saveLocal(edit(b, 2600, 'B again'))).rejects.toMatchObject({ name: 'WorkbookConflictError' });
    // ... until the person chooses to keep that tab's copy: then it is saved whole, and A is the one told
    await tabB.saveLocal(edit(edit(b, 2500, 'B edit'), 2600, 'B again'), { overwrite: true });
    const mine = (await (await openTab()).loadLocal(wb.id))!;
    expect(mine.sheets[0].rows[2500][1]).toBe('B edit');
    expect(mine.sheets[0].rows[10][1]).toBe(10);
    await expect(tabA.saveLocal(edit(a, 11, 'A late'))).rejects.toMatchObject({ name: 'WorkbookConflictError' });
    expect((await (await openTab()).loadLocal(wb.id))!.sheets[0].rows.length).toBe(4500);

    // the loser reloads the newer copy and saves normally again; both edits survive
    const a2 = (await tabA.loadLocal(wb.id))!;
    await tabA.saveLocal(edit(a2, 10, 'A edit'));
    const both = (await (await openTab()).loadLocal(wb.id))!;
    expect(both.sheets[0].rows[10][1]).toBe('A edit');
    expect(both.sheets[0].rows[2500][1]).toBe('B edit');
    expect(both.sheets[0].rows[2600][1]).toBe('B again');
  });

  it('removes the chunks of rejected and replaced saves, so storage does not grow', async () => {
    const setup = await openTab();
    const wb = bigWorkbook(6100);
    await setup.saveLocal(wb);
    const tabA = await openTab(), tabB = await openTab();
    const a = (await tabA.loadLocal(wb.id))!, b = (await tabB.loadLocal(wb.id))!;
    await tabA.saveLocal(edit(a, 1, 'x'));
    await tabB.saveLocal(edit(b, 5000, 'y')).catch(() => undefined);
    const keys = await new Promise<string[]>((res, rej) => {
      const r = indexedDB.open('meebi', 1);
      r.onsuccess = () => { const g = r.result.transaction('workbooks').objectStore('workbooks').getAllKeys(); g.onsuccess = () => { res(g.result.map(String)); r.result.close(); }; g.onerror = () => rej(g.error); };
    });
    // 6,100 rows → 4 chunks, and only the 4 the manifest refers to are left
    expect(keys.filter(k => k.startsWith(`rows:${wb.id}:`)).length).toBe(4);
  });

  it('two tabs saving at the same moment: one wins, the other is rejected, the workbook opens', async () => {
    const setup = await openTab();
    const wb = bigWorkbook(4100);
    await setup.saveLocal(wb);
    const tabA = await openTab(), tabB = await openTab();
    const a = (await tabA.loadLocal(wb.id))!, b = (await tabB.loadLocal(wb.id))!;
    const results = await Promise.allSettled([tabA.saveLocal(edit(a, 5, 'A')), tabB.saveLocal(edit(b, 4000, 'B'))]);
    expect(results.filter(r => r.status === 'fulfilled').length).toBe(1);
    expect(results.filter(r => r.status === 'rejected' && (r.reason as Error).name === 'WorkbookConflictError').length).toBe(1);
    const back = (await (await openTab()).loadLocal(wb.id))!;
    expect(back.sheets[0].rows.length).toBe(4100);
    const aWon = results[0].status === 'fulfilled';
    expect(back.sheets[0].rows[5][1]).toBe(aWon ? 'A' : 5);
    expect(back.sheets[0].rows[4000][1]).toBe(aWon ? 4000 : 'B');
  });
});
