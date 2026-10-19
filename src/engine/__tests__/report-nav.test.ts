import { describe, it, expect, beforeEach } from 'vitest';
import { sampleWorkbook } from '../../io/sample';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import type { FieldRef, Report, Visual, Workbook } from '../types';
import { captureBookmark, applyBookmark, clearSlicers, resolveButton, safeUrl, backTarget, moveVisual, navigatorPages } from '../reportOps';
import { effectiveFilters, highlights } from '../../ui/report/visualData';
import { useStore } from '../../store/store';
import { buildPowerBiProject } from '../../io/powerbi';
import { validatePbip } from '../../io/pbiValidate';

const wb0 = sampleWorkbook();
const [S, C] = wb0.tables;
const col = (table: string, column: string, extra: Partial<FieldRef> = {}): FieldRef => ({ table, column, ...extra });
const region = col(C.id, 'Region');
const revenue = col(S.id, 'Revenue', { agg: 'sum' });
const vis = (v: Partial<Visual> & Pick<Visual, 'type'>): Visual => ({ id: Math.random().toString(36).slice(2), category: [], values: [], filters: [], format: {}, layout: { x: 0, y: 0, w: 4, h: 4 }, ...v });
const east = [{ field: region, values: ['East'] }];
const north = [{ field: region, values: ['North'] }];

/** Two pages: a slicer, a chart with its own filter and a card on the first; a synced and a report-wide slicer on the second. */
function mk(): Report {
  return {
    id: 'r', name: 'R',
    pages: [
      { id: 'p1', name: 'Overview', filters: [], visuals: [
        vis({ id: 'sl', type: 'slicer', category: [region], format: { syncGroup: 'g' } }),
        vis({ id: 'ch', type: 'column', category: [region], values: [revenue] }),
        vis({ id: 'cd', type: 'card', values: [revenue] }),
      ] },
      { id: 'p2', name: 'Detail', filters: [], visuals: [
        vis({ id: 'sl2', type: 'slicer', category: [region], format: { syncGroup: 'g' } }),
        vis({ id: 'all', type: 'slicer', category: [col(S.id, 'Units')], format: { allPages: true } }),
      ] },
      { id: 'p3', name: 'Tip', filters: [], visuals: [], tooltip: true },
      { id: 'p4', name: 'Secret', filters: [], visuals: [], hidden: true },
    ],
  };
}
const visual = (r: Report, id: string) => r.pages.flatMap(p => p.visuals).find(v => v.id === id)!;
const setVisual = (r: Report, id: string, fn: (v: Visual) => Visual): Report => ({ ...r, pages: r.pages.map(p => ({ ...p, visuals: p.visuals.map(v => (v.id === id ? fn(v) : v)) })) });

describe('bookmarks', () => {
  it('capture the slicers, visual filters, page filters, hidden visuals and report-wide slicers of a page', () => {
    let r = mk();
    r = setVisual(r, 'sl', v => ({ ...v, filters: east }));
    r = setVisual(r, 'ch', v => ({ ...v, filters: [{ field: revenue, op: 'gt', value: '100' }] }));
    r = setVisual(r, 'cd', v => ({ ...v, hidden: true }));
    r = setVisual(r, 'all', v => ({ ...v, filters: [{ field: col(S.id, 'Units'), values: ['3'] }] }));
    r = { ...r, pages: r.pages.map(p => (p.id === 'p1' ? { ...p, filters: north } : p)) };
    const b = captureBookmark(r, 'p1', 'East view', 'b1', { visualId: 'ch', filters: east })!;
    expect(b.pageId).toBe('p1');
    expect(b.filters.sl).toEqual(east);
    expect(b.filters.ch[0].op).toBe('gt');
    expect(b.filters.all[0].values).toEqual(['3']);
    expect(b.filters.sl2).toBeUndefined();   // a synced slicer elsewhere follows its page's own slicer
    expect(b.hidden).toEqual(['cd']);
    expect(b.pageFilters).toEqual(north);
    expect(b.selection?.visualId).toBe('ch');
    expect(captureBookmark(r, 'gone', 'x', 'b2')).toBeNull();
    // a selection in a visual on another page is not kept
    expect(captureBookmark(r, 'p1', 'x', 'b3', { visualId: 'nope', filters: east })!.selection).toBeUndefined();
  });

  it('apply the captured view back, and synced slicers follow', () => {
    let r = setVisual(mk(), 'sl', v => ({ ...v, filters: east }));
    r = setVisual(r, 'cd', v => ({ ...v, hidden: true }));
    const b = captureBookmark(r, 'p1', 'East', 'b1')!;
    // change everything after the bookmark was made
    let changed = setVisual(r, 'sl', v => ({ ...v, filters: north }));
    changed = setVisual(changed, 'sl2', v => ({ ...v, filters: north }));
    changed = setVisual(changed, 'cd', v => ({ ...v, hidden: undefined }));
    changed = setVisual(changed, 'ch', v => ({ ...v, hidden: true, filters: north }));
    changed = { ...changed, pages: changed.pages.map(p => (p.id === 'p1' ? { ...p, filters: north } : p)) };
    const back = applyBookmark(changed, b);
    expect(visual(back, 'sl').filters).toEqual(east);
    expect(visual(back, 'sl2').filters).toEqual(east);
    expect(visual(back, 'ch').filters).toEqual([]);
    expect(visual(back, 'ch').hidden).toBeFalsy();
    expect(visual(back, 'cd').hidden).toBe(true);
    expect(back.pages[0].filters).toEqual([]);
  });

  it('leave visuals added later alone, and do nothing when the page is gone', () => {
    const b = captureBookmark(mk(), 'p1', 'B', 'b1')!;
    const later = { ...mk(), pages: mk().pages.map(p => (p.id === 'p1' ? { ...p, visuals: [...p.visuals, vis({ id: 'new', type: 'column', filters: north })] } : p)) };
    expect(visual(applyBookmark(later, b), 'new').filters).toEqual(north);
    const noPage = { ...mk(), pages: mk().pages.filter(p => p.id !== 'p1') };
    expect(applyBookmark(noPage, b)).toBe(noPage);
  });
});

describe('buttons', () => {
  it('clear every slicer that filters the page', () => {
    let r = setVisual(mk(), 'sl', v => ({ ...v, filters: east }));
    r = setVisual(r, 'sl2', v => ({ ...v, filters: east }));
    r = setVisual(r, 'all', v => ({ ...v, filters: north }));
    r = setVisual(r, 'ch', v => ({ ...v, filters: north }));
    const out = clearSlicers(r, 'p1');
    expect(visual(out, 'sl').filters).toEqual([]);
    expect(visual(out, 'sl2').filters).toEqual([]);
    expect(visual(out, 'all').filters).toEqual([]);
    expect(visual(out, 'ch').filters).toEqual(north);   // a visual's own filter is not a slicer
  });

  it('resolve each kind of action', () => {
    const r: Report = { ...mk(), bookmarks: [captureBookmark(mk(), 'p1', 'B', 'b1')!] };
    expect(resolveButton(r, { kind: 'page', target: 'p2' })).toEqual({ kind: 'page', pageId: 'p2' });
    expect(resolveButton(r, { kind: 'page', target: 'gone' }).kind).toBe('none');
    expect(resolveButton(r, { kind: 'page' }).kind).toBe('none');
    expect(resolveButton(r, { kind: 'bookmark', target: 'b1' })).toMatchObject({ kind: 'bookmark', bookmark: { id: 'b1' } });
    expect(resolveButton(r, { kind: 'bookmark', target: 'b9' }).kind).toBe('none');
    expect(resolveButton(r, { kind: 'clearSlicers' }).kind).toBe('clearSlicers');
    expect(resolveButton(r, { kind: 'back' }).kind).toBe('back');
    expect(resolveButton(r, { kind: 'url', target: 'www.example.com' })).toEqual({ kind: 'url', url: 'https://www.example.com/' });
    expect(resolveButton(r, undefined).kind).toBe('none');
  });

  it('open only web and mail addresses', () => {
    expect(safeUrl('https://example.com/a?b=1')).toBe('https://example.com/a?b=1');
    expect(safeUrl('mailto:team@example.com')).toBe('mailto:team@example.com');
    expect(safeUrl('javascript:alert(1)')).toBeNull();
    expect(safeUrl('data:text/html,hi')).toBeNull();
    expect(safeUrl('not a link')).toBeNull();
    expect(safeUrl('')).toBeNull();
  });

  it('go back to the last page still in the report', () => {
    const r = mk();
    expect(backTarget(r, ['p1', 'p2'], 'p2')).toEqual({ pageId: 'p1', history: [] });
    expect(backTarget(r, ['p2', 'gone'], 'p1')).toEqual({ pageId: 'p2', history: [] });
    expect(backTarget(r, [], 'p1')).toEqual({ history: [] });
  });

  it('page navigator shows the pages shown when presenting', () => {
    expect(navigatorPages(mk()).map(p => p.id)).toEqual(['p1', 'p2']);
  });
});

describe('selection pane layers', () => {
  it('move a visual forward, backward, to the front and to the back', () => {
    const p = mk().pages[0];
    const ids = (x: typeof p) => x.visuals.map(v => v.id);
    expect(ids(moveVisual(p, 'sl', 'forward'))).toEqual(['ch', 'sl', 'cd']);
    expect(ids(moveVisual(p, 'cd', 'backward'))).toEqual(['sl', 'cd', 'ch']);
    expect(ids(moveVisual(p, 'sl', 'front'))).toEqual(['ch', 'cd', 'sl']);
    expect(ids(moveVisual(p, 'cd', 'back'))).toEqual(['cd', 'sl', 'ch']);
    expect(moveVisual(p, 'cd', 'forward')).toBe(p);
    expect(moveVisual(p, 'nope', 'back')).toBe(p);
  });
});

describe('cross-highlighting', () => {
  const page = { id: 'p', name: 'P', filters: [], visuals: [] };
  const cross = { visualId: 'other', filters: east };
  it('a column chart set to highlight is not filtered by a click elsewhere', () => {
    const v = vis({ type: 'column', category: [region], values: [revenue], format: { interactions: 'highlight' } });
    expect(highlights(v)).toBe(true);
    expect(effectiveFilters(page, v, cross)).toHaveLength(0);
  });
  it('charts that cannot highlight fall back to filtering', () => {
    for (const v of [
      vis({ type: 'pie', category: [region], values: [revenue], format: { interactions: 'highlight' } }),
      vis({ type: 'column', category: [region], series: col(S.id, 'Units'), values: [revenue], format: { interactions: 'highlight' } }),
      vis({ type: 'column', category: [region], values: [revenue, revenue], format: { interactions: 'highlight' } }),
    ]) {
      expect(highlights(v)).toBe(false);
      expect(effectiveFilters(page, v, cross)).toHaveLength(1);
    }
  });
});

describe('store: bookmarks, buttons and the selection pane', () => {
  const st = useStore.getState;
  const rep = () => st().wb.reports.find(r => r.id === 'r')!;
  beforeEach(() => {
    const wb: Workbook = { ...sampleWorkbook(), reports: [mk()] };
    st().openWorkbook(wb);
    st().setActiveReport('r', 'p1');
  });

  it('adds, applies, updates, renames and deletes a bookmark', () => {
    st().setVisualFiltersSilently('sl', east);
    st().setCrossFilter({ visualId: 'ch', filters: east });
    const b = st().addBookmark('East')!;
    expect(rep().bookmarks).toHaveLength(1);
    expect(b.filters.sl).toEqual(east);
    // move on: another page, another selection, a hidden chart
    st().setVisualFiltersSilently('sl', north);
    st().setVisualHidden('ch', true);
    st().setActiveReport('r', 'p2');
    st().applyBookmark(b.id);
    expect(st().activePageId).toBe('p1');
    expect(visual(rep(), 'sl').filters).toEqual(east);
    expect(visual(rep(), 'sl2').filters).toEqual(east);
    expect(visual(rep(), 'ch').hidden).toBeFalsy();
    expect(st().crossFilter).toEqual({ visualId: 'ch', filters: east });
    // re-capture keeps the name and id
    st().setVisualFiltersSilently('sl', north);
    st().updateBookmark(b.id);
    expect(rep().bookmarks![0]).toMatchObject({ id: b.id, name: 'East', filters: { sl: north } });
    st().renameBookmark(b.id, '  North  ');
    expect(rep().bookmarks![0].name).toBe('North');
    st().deleteBookmark(b.id);
    expect(rep().bookmarks).toEqual([]);
    expect(st().addBookmark()!.name).toBe('Bookmark 1');
  });

  it('runs button actions: page, back, bookmark, clear slicers and web address', () => {
    expect(st().runButtonAction({ kind: 'page', target: 'p2' }).kind).toBe('page');
    expect(st().activePageId).toBe('p2');
    st().runButtonAction({ kind: 'back' });
    expect(st().activePageId).toBe('p1');
    expect(st().pageBack()).toBe(false);   // nothing earlier

    st().setVisualFiltersSilently('sl', east);
    const b = st().addBookmark('East')!;
    st().setVisualFiltersSilently('sl', north);
    st().runButtonAction({ kind: 'bookmark', target: b.id });
    expect(visual(rep(), 'sl').filters).toEqual(east);

    st().setCrossFilter({ visualId: 'ch', filters: east });
    st().runButtonAction({ kind: 'clearSlicers' });
    expect(visual(rep(), 'sl').filters).toEqual([]);
    expect(visual(rep(), 'sl2').filters).toEqual([]);
    expect(st().crossFilter).toBeUndefined();

    expect(st().runButtonAction({ kind: 'url', target: 'https://example.com' })).toEqual({ kind: 'url', url: 'https://example.com/' });
    expect(st().runButtonAction({ kind: 'url', target: 'javascript:alert(1)' }).kind).toBe('none');
    expect(st().activePageId).toBe('p1');
  });

  it('back leaves a drill-through first', () => {
    st().drillThrough({ pageId: 'p2', fromPageId: 'p1', filters: east, label: 'East' });
    expect(st().pageBack()).toBe(true);
    expect(st().activePageId).toBe('p1');
    expect(st().drill).toBeUndefined();
  });

  it('hides a visual (with undo) and moves it through the layers', () => {
    st().setVisualHidden('cd', true);
    expect(visual(rep(), 'cd').hidden).toBe(true);
    st().undo();
    expect(visual(rep(), 'cd').hidden).toBeFalsy();
    st().moveVisualLayer('sl', 'front');
    expect(rep().pages[0].visuals.map(v => v.id)).toEqual(['ch', 'cd', 'sl']);
  });
});

describe('store: moving and copying a visual to another page', () => {
  const st = useStore.getState;
  const rep = () => st().wb.reports.find(r => r.id === 'r')!;
  const pg = (id: string) => rep().pages.find(p => p.id === id)!;
  beforeEach(() => {
    st().openWorkbook({ ...sampleWorkbook(), reports: [mk()] });
    st().setActiveReport('r', 'p1');
  });

  it('moves a visual to another page, under what is there, in one undo step', () => {
    st().selectVisual('ch');
    expect(st().moveVisualToPage('ch', 'p2')).toBe('p2');
    expect(pg('p1').visuals.map(v => v.id)).toEqual(['sl', 'cd']);
    const moved = pg('p2').visuals.find(v => v.id === 'ch')!;
    expect(moved.values).toEqual([revenue]);
    expect(moved.layout.y).toBe(4);
    expect(st().selectedVisualId).toBeUndefined();
    expect(st().activePageId).toBe('p1');
    expect(st().undoStack[st().undoStack.length - 1].label).toBe('Move visual to Detail');
    st().undo();
    expect(pg('p1').visuals.map(v => v.id)).toEqual(['sl', 'ch', 'cd']);
    expect(pg('p2').visuals.some(v => v.id === 'ch')).toBe(false);
  });

  it('copies a visual to another page with a new id and leaves the original', () => {
    expect(st().copyVisualToPage('cd', 'p2')).toBe('p2');
    expect(pg('p1').visuals.map(v => v.id)).toEqual(['sl', 'ch', 'cd']);
    const copy = pg('p2').visuals[pg('p2').visuals.length - 1];
    expect(copy.id).not.toBe('cd');
    expect(copy.type).toBe('card');
    expect(copy.values).toEqual([revenue]);
    expect(st().undoStack[st().undoStack.length - 1].label).toBe('Copy visual to Detail');
  });

  it('moves or copies to a new page', () => {
    const n = rep().pages.length;
    const to = st().moveVisualToPage('ch', 'new')!;
    expect(rep().pages).toHaveLength(n + 1);
    expect(pg(to).name).toBe(`Page ${n + 1}`);
    expect(pg(to).visuals.map(v => v.id)).toEqual(['ch']);
    expect(pg('p1').visuals.some(v => v.id === 'ch')).toBe(false);
    const to2 = st().copyVisualToPage('cd', 'new')!;
    expect(rep().pages).toHaveLength(n + 2);
    expect(pg(to2).visuals).toHaveLength(1);
    expect(pg('p1').visuals.some(v => v.id === 'cd')).toBe(true);
    expect(st().undoStack[st().undoStack.length - 1].label).toBe(`Copy visual to Page ${n + 2}`);
  });

  it('does nothing for a visual or page that is not there', () => {
    expect(st().moveVisualToPage('nope', 'p2')).toBeUndefined();
    expect(st().moveVisualToPage('ch', 'nope')).toBeUndefined();
    expect(st().moveVisualToPage('ch', 'p1')).toBe('p1');
    expect(pg('p1').visuals.map(v => v.id)).toEqual(['sl', 'ch', 'cd']);
  });
});

describe('Power BI export', () => {
  it('keeps hidden visuals hidden and leaves out buttons and bookmarks with a note', () => {
    const wb = sampleWorkbook();
    const model = new Model(wb, new CalcEngine(wb));
    const base = wb.reports[0];
    const page = base.pages[0];
    const report: Report = {
      ...base,
      pages: [{ ...page, visuals: [...page.visuals.map((v, i) => (i === 0 ? { ...v, hidden: true } : v)), vis({ type: 'button', format: { text: 'Go', action: { kind: 'back' } } })] }, ...base.pages.slice(1)],
      bookmarks: [captureBookmark(base, page.id, 'B', 'b1')!],
    };
    const out = buildPowerBiProject(wb, model, report, ['#2a78d6']);
    expect(validatePbip(out.entries).problems).toEqual([]);
    const visuals = out.entries.filter(e => e.path.endsWith('/visual.json')).map(e => JSON.parse(typeof e.data === 'string' ? e.data : new TextDecoder().decode(e.data)));
    expect(visuals.filter(v => v.isHidden)).toHaveLength(1);
    expect(out.skipped.some(s => /button "Go"/.test(s))).toBe(true);
    expect(out.skipped.some(s => /bookmark/.test(s))).toBe(true);
  });
});
