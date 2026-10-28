import { describe, it, expect, beforeEach, afterAll } from 'vitest';
import { useStore } from '../../store/store';
import { createWorkbook, createSheet } from '../workbook';
import { translateEnglish } from '../../macros/english';
import { translateMore } from '../../macros/more-english';
import { runMacro } from '../../macros/runtime';
import { firedRows, describeAutomation, refreshesData, timerMs } from '../automation';
import { startAutomationWatch, checkChanges, opened } from '../../macros/automationWatch';
import { useAutomationLog } from '../../macros/automate';
import type { Automation, Raw } from '../types';

/** The automation spec a sentence makes (the JSON inside wb.automate.add). */
function spec(sentence: string) {
  const p = translateMore(sentence);
  expect(p, sentence).not.toBeNull();
  const line = p!.code.split('\n').find(l => l.startsWith('wb.automate.add('));
  expect(line, sentence).toBeTruthy();
  return JSON.parse(line!.slice('wb.automate.add('.length, -2)) as Pick<Automation, 'trigger' | 'actions'>;
}

describe('automations in plain English', () => {
  it('reads a column condition and the steps after it', () => {
    const a = spec('when Status changes to Done, copy the row to Archive');
    expect(a.trigger).toEqual({ kind: 'change', sheet: '', column: 'Status', op: 'eq', value: 'Done' });
    expect(a.actions).toEqual([{ kind: 'copyRow', to: 'Archive' }]);
    const b = spec('whenever Amount goes above 10,000 then notify me "Big order" and set Flag to Yes');
    expect(b.trigger).toMatchObject({ kind: 'change', column: 'Amount', op: 'gt', value: '10000' });
    expect(b.actions).toEqual([{ kind: 'notify', message: 'Big order' }, { kind: 'setValue', column: 'Flag', value: 'Yes' }]);
    expect(spec('when Status on Tasks becomes "In review", move the row to Review').trigger).toMatchObject({ sheet: 'Tasks', value: 'In review' });
    expect(spec('when Status on Tasks becomes "In review", move the row to Review').actions).toEqual([{ kind: 'copyRow', to: 'Review', move: true }]);
  });

  it('reads every kind of trigger', () => {
    expect(spec('when the workbook opens, refresh the Sales query').trigger).toEqual({ kind: 'open' });
    expect(spec('when the workbook opens, refresh the Sales query').actions).toEqual([{ kind: 'refresh', queries: ['Sales'] }]);
    expect(spec('every 15 minutes, export a csv').trigger).toEqual({ kind: 'timer', minutes: 15 });
    expect(spec('every hour send me a reminder to check stock').trigger).toEqual({ kind: 'timer', minutes: 60 });
    expect(spec('after I refresh the Orders query, export it as pdf to the folder C:\\Reports').trigger).toEqual({ kind: 'refresh', queries: ['Orders'] });
    expect(spec('after I refresh the Orders query, export it as pdf to the folder C:\\Reports').actions).toEqual([{ kind: 'export', format: 'pdf', folder: 'C:\\Reports' }]);
    expect(spec('when any query is refreshed, notify me').trigger).toEqual({ kind: 'refresh', queries: [] });
    expect(spec('add a button called Archive done that copies rows where Status is Done to Archive').trigger).toEqual({ kind: 'button', sheet: '', label: 'Archive done' });
    expect(spec('add a button called Archive done that copies rows where Status is Done to Archive').actions).toEqual([{ kind: 'copyRows', to: 'Archive', where: { column: 'Status', op: 'eq', value: 'Done' } }]);
    expect(spec('when B2 changes, run the macro Tidy').trigger).toEqual({ kind: 'change', sheet: '', range: 'B2' });
    expect(spec('when B2 changes, run the macro Tidy').actions).toEqual([{ kind: 'macro', macro: 'Tidy' }]);
    expect(spec('when Notes is filled in, put today in Updated').trigger).toMatchObject({ column: 'Notes', op: 'notBlank' });
    expect(spec('when Notes is filled in, put today in Updated').actions).toEqual([{ kind: 'setValue', column: 'Updated', value: 'today' }]);
  });

  it('goes through the English macro path with no problems', () => {
    const p = translateEnglish('when Status changes to Done, copy the row to Archive');
    expect(p.problems).toEqual([]);
    expect(p.code).toContain('wb.automate.add(');
  });

  it('says what an automation does, and only refresh steps refresh data', () => {
    const a = spec('when Status changes to Done, copy the row to Archive and send me a notification');
    expect(describeAutomation(a)).toMatch(/Status/);
    expect(refreshesData(a)).toBe(false);
    expect(refreshesData(spec('every 5 minutes refresh all'))).toBe(true);
    expect(timerMs({ kind: 'timer', minutes: 5 })).toBe(300_000);
  });
});

describe('when a condition fires', () => {
  it('fires only where the condition newly holds', () => {
    expect(firedRows(['To do', 'Done', 'To do'], ['Done', 'Done', 'To do'], 'eq', 'Done')).toEqual([0]);
    expect(firedRows(['Done'], ['done'], 'eq', 'Done')).toEqual([]);
    expect(firedRows([5, 50], [20, 60], 'gt', '10')).toEqual([0]);
    expect(firedRows(['a', 'b'], ['a', 'c'])).toEqual([1]);
  });
});

function open(rows: Raw[][]) {
  const wb = createWorkbook('Tasks book');
  useStore.getState().openWorkbook({ ...wb, sheets: [createSheet('Tasks', rows)] });
}

describe('running automations', () => {
  let stop: (() => void) | null = null;
  beforeEach(() => {
    stop?.();
    useAutomationLog.getState().clear();
    open([['Task', 'Owner', 'Status'], ['Write plan', 'Asha', 'To do'], ['Book venue', 'Ben', 'Doing'], ['Send invites', 'Chen', 'To do']]);
    stop = startAutomationWatch();
  });
  afterAll(() => stop?.());

  const say = async (sentence: string) => {
    const s = useStore.getState();
    const p = translateEnglish(sentence, s.wb.sheets.map(x => x.name));
    expect(p.problems).toEqual([]);
    const r = await runMacro({ name: 't', code: p.code });
    expect(r.error ?? '').toBe('');
  };
  const sheet = (name: string) => useStore.getState().wb.sheets.find(x => x.name === name);
  const status = useStore.getState;

  it('copies the row to Archive when Status becomes Done', async () => {
    await say('when Status changes to Done, copy the row to Archive');
    const tasks = sheet('Tasks')!;
    expect(useStore.getState().wb.automations?.length).toBe(1);
    // the original sheet is not touched by making it
    expect(tasks.rows.length).toBe(4);
    status().setCellInput(tasks.id, 2, 2, 'Done');
    await checkChanges();
    const archive = sheet('Archive');
    expect(archive).toBeTruthy();
    expect(archive!.rows[0]).toEqual(['Task', 'Owner', 'Status']);
    expect(archive!.rows[1]).toEqual(['Book venue', 'Ben', 'Done']);
    // a change that does not meet the condition does nothing
    status().setCellInput(tasks.id, 1, 1, 'Divya');
    await checkChanges();
    expect(sheet('Archive')!.rows.filter(r => r?.some(v => v !== null)).length).toBe(2);
    // the log and the last run are kept
    expect(useAutomationLog.getState().entries[0].ok).toBe(true);
    expect(useStore.getState().wb.automations![0].lastRun).toBeGreaterThan(0);
  });

  it('stamps a column in the same row and does not set itself off again', async () => {
    await say('when Status becomes Done, set Owner to Finished');
    const tasks = sheet('Tasks')!;
    status().setCellInput(tasks.id, 3, 2, 'Done');
    await checkChanges();
    expect(sheet('Tasks')!.rows[3]).toEqual(['Send invites', 'Finished', 'Done']);
    expect(useAutomationLog.getState().entries.length).toBe(1);
  });

  it('runs open automations and can be turned off by name', async () => {
    await say('when the workbook opens, set E1 to Opened');
    await say('turn off the automation ' + useStore.getState().wb.automations![0].name);
    expect(useStore.getState().wb.automations![0].enabled).toBe(false);
    await say('turn on the automation ' + useStore.getState().wb.automations![0].name);
    await opened();
    const tasks = sheet('Tasks')!;
    expect(tasks.rows[0][4]).toBe('Opened');
  });

  it('a button runs its automation and deleting the automation removes the button', async () => {
    await say('add a button called Archive done that copies rows where Status is Done to Archive');
    const tasks = sheet('Tasks')!;
    const btn = tasks.objects?.find(o => o.kind === 'button');
    expect(btn?.text).toBe('Archive done');
    status().setCellInput(tasks.id, 1, 2, 'Done');
    const { pressed } = await import('../../macros/automationWatch');
    pressed(btn!.automation!);
    await checkChanges();
    expect(sheet('Archive')!.rows[1]).toEqual(['Write plan', 'Asha', 'Done']);
    await say(`delete the automation ${useStore.getState().wb.automations![0].name}`);
    expect(sheet('Tasks')!.objects?.some(o => o.kind === 'button') ?? false).toBe(false);
  });

  it('automations that came with a workbook wait until the person allows them', async () => {
    const wb = createWorkbook('From someone');
    const sh = createSheet('Tasks', [['Task', 'Status'], ['A', 'Open']]);
    const auto: Automation = { id: 'au_x', name: 'Stamp', enabled: true, trigger: { kind: 'open' }, actions: [{ kind: 'setValue', cell: 'D1', sheet: 'Tasks', value: 'ran' }] };
    useStore.getState().openWorkbook({ ...wb, sheets: [sh], automations: [auto] });
    await opened();
    const { automationsWaiting, allowAutomations } = await import('../../macros/automationWatch');
    expect(automationsWaiting()).toBe(true);
    expect(sheet('Tasks')!.rows[0][3] ?? null).toBeNull();
    allowAutomations();
    expect(automationsWaiting()).toBe(false);
    await opened();
    expect(sheet('Tasks')!.rows[0][3]).toBe('ran');
  });

  it('a double click runs the automation once, and the log says the second was skipped', async () => {
    await say('add a button called Stamp it that sets E1 to Stamped');
    const tasks = sheet('Tasks')!;
    const btn = tasks.objects!.find(o => o.kind === 'button')!;
    const { pressed } = await import('../../macros/automationWatch');
    useAutomationLog.getState().clear();
    pressed(btn.automation!);
    pressed(btn.automation!);
    await checkChanges();
    const entries = useAutomationLog.getState().entries;
    expect(entries.filter(e => /skipped, the same automation was already waiting/.test(e.message)).length).toBe(1);
    expect(entries.filter(e => e.ok && !/skipped/.test(e.message)).length).toBe(1);
  });

  it('a failed step says what already happened and what did not run', async () => {
    const { runAutomation } = await import('../../macros/automate');
    const a: Automation = { id: 'au_steps', name: 'Three steps', enabled: true, trigger: { kind: 'open' }, actions: [
      { kind: 'setValue', cell: 'E1', sheet: 'Tasks', value: 'first' },
      { kind: 'macro', macro: 'No such macro' },
      { kind: 'notify', message: 'never sent' },
    ] };
    const r = await runAutomation(a, { reason: 'Run by hand' });
    expect(r.ok).toBe(false);
    expect(r.message).toMatch(/No macro called "No such macro"\. Step 2 of 3 \(run the macro No such macro\) failed\. Already done: .+\. Not run: send a notification: never sent\./);
    expect(sheet('Tasks')!.rows[0][4]).toBe('first');
  });

  it('checks names when the automation is made', async () => {
    const p = translateEnglish('every 5 minutes refresh the Nope query');
    const r = await runMacro({ name: 't', code: p.code });
    expect(r.error).toMatch(/No query called Nope/);
  });
});
