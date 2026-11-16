import { describe, it, expect, vi, afterEach } from 'vitest';
import { openMessage, shortName } from '../../ui/shell/openSummary';
import { useStore, toastDuration } from '../../store/store';
import type { CompatReport } from '../../io/compat';

const report = (items: CompatReport['items']): CompatReport => ({ id: 'r1', file: 'x.xlsx', format: 'xlsx', at: '', sheets: 17, items });
const noop = () => undefined;
const all = { dashboards: noop, report: noop, undoLinks: noop, tidy: noop, goBack: noop };

describe('one message after opening a file', () => {
  it('says what opened in plain words, with every button together', () => {
    const m = openMessage({
      file: 'Indian_Ecommerce_Delivery_Customer_Satisfaction.xlsx', sheets: 17, tables: 16, links: 15,
      report: report([{ area: 'formulas', status: 'changed', label: 'a' }, { area: 'formulas', status: 'changed', label: 'b' }]), dataIssues: 1,
    }, all);
    expect(m.msg).toBe('Indian_Ecommerce_Delivery_Cu….xlsx is open: 17 sheets and 16 tables. Tables that share values are linked (15 links). 2 things look a little different from Excel. 1 thing in the data could be tidied.');
    expect(m.actions.map(a => a.label)).toEqual(['Build dashboards', 'See what changed', 'Tidy data', 'Undo links']);
    expect(m.kind).toBe('success');
    // no jargon from the old messages
    expect(m.msg).not.toMatch(/Autopilot|Data > Relationships|detected|guessed/);
  });

  it('keeps "See what was kept" when nothing changed, and warns when something was lost', () => {
    const kept = openMessage({ file: 'a.xlsx', sheets: 1, report: report([{ area: 'formulas', status: 'preserved', label: 'a' }]) }, all);
    expect(kept.msg).toBe('a.xlsx is open: 1 sheet.');
    expect(kept.actions.map(a => a.label)).toEqual(['See what was kept']);
    const lost = openMessage({ file: 'a.xlsx', sheets: 1, report: report([{ area: 'objects', status: 'unsupported', label: '3D' }]) }, all);
    expect(lost.msg).toMatch(/1 thing couldn't be kept\./);
    expect(lost.kind).toBe('info');
  });

  it('folds the saved workbook and the trust note into the same message', () => {
    const m = openMessage({ file: 'b.csv', how: 'import', sheets: 1, previous: 'Budget 2026', needsTrust: true, notes: ['One.', 'Two.', 'Three.'] }, all);
    expect(m.msg).toBe('Added 1 sheet from b.csv. One. Two. (1 more note.) Macros and web content stay off until you trust it. Budget 2026 is saved in Recents.');
    expect(m.actions.map(a => a.label)).toEqual(['Go back']);
  });

  it('shortens long names in the middle and keeps the extension', () => {
    expect(shortName('short.xlsx')).toBe('short.xlsx');
    expect(shortName('a'.repeat(60) + '.xlsx')).toHaveLength(34);
    expect(shortName('a'.repeat(60) + '.xlsx').endsWith('….xlsx')).toBe(true);
  });
});

describe('toasts', () => {
  afterEach(() => { useStore.setState({ toasts: [] }); vi.useRealTimers(); });

  it('updates a message in place instead of stacking another', () => {
    const id = useStore.getState().toast('Opened', 'success', [{ label: 'One', run: noop }]);
    expect(useStore.getState().updateToast(id, { msg: 'Opened. More.', actions: [{ label: 'One', run: noop }, { label: 'Two', run: noop }] })).toBe(true);
    const ts = useStore.getState().toasts;
    expect(ts).toHaveLength(1);
    expect(ts[0].msg).toBe('Opened. More.');
    expect(ts[0].action?.label).toBe('One');
    expect(ts[0].actions?.map(a => a.label)).toEqual(['One', 'Two']);
  });

  it('shows at most three at once and the same message once', () => {
    for (const m of ['a', 'b', 'c', 'd', 'd']) useStore.getState().toast(m);
    expect(useStore.getState().toasts.map(t => t.msg)).toEqual(['b', 'c', 'd']);
  });

  it('stays while held and goes a little after it is let go', () => {
    vi.useFakeTimers();
    const id = useStore.getState().toast('Hello', 'info', undefined, 4000);
    useStore.getState().holdToast(id, true);
    vi.advanceTimersByTime(20_000);
    expect(useStore.getState().toasts.some(t => t.id === id)).toBe(true);
    useStore.getState().holdToast(id, false);
    vi.advanceTimersByTime(4100);
    expect(useStore.getState().toasts.some(t => t.id === id)).toBe(false);
  });

  it('gives longer messages and ones with buttons more time to read', () => {
    expect(toastDuration('Saved.', 'success', 0)).toBe(4000);
    expect(toastDuration('x'.repeat(200), 'success', 4)).toBeGreaterThan(toastDuration('x'.repeat(50), 'success', 1));
    expect(toastDuration('x'.repeat(2000), 'info', 5)).toBe(16_000);
  });
});
