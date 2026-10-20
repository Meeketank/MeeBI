import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { CalcEngine } from '../calc';
import { createWorkbook, createSheet } from '../workbook';
import { commentPeople, mentionQuery, matchPeople, insertMention, findMentions, mentionSpans, needsMe } from '../comments';
import { compareWorkbooks, diffCell } from '../compare';
import { exportXlsx } from '../../io/exporter';
import { importSpreadsheet } from '../../io/importer';
import { readThreadedComments, readPersons, guidOf } from '../../io/xlsxThreaded';
import { useStore } from '../../store/store';
import type { Workbook } from '../types';

const people = ['Asha Rao', 'Ravi', 'Ravindra Kumar'];

describe('@mentions', () => {
  it('finds the @ being typed and offers matching people', () => {
    expect(mentionQuery('Hi @Ra', 6)).toEqual({ start: 3, query: 'Ra' });
    expect(mentionQuery('mail a@b.com', 12)).toBeNull();
    expect(mentionQuery('no mention', 10)).toBeNull();
    expect(mentionQuery('@a\nb', 4)).toBeNull();
    expect(matchPeople(people, 'ra')).toEqual(['Ravi', 'Ravindra Kumar', 'Asha Rao']);
    expect(matchPeople(people, 'kum')).toEqual(['Ravindra Kumar']);
    expect(insertMention('Hi @Ra please', 3, 6, 'Ravindra Kumar')).toEqual({ text: 'Hi @Ravindra Kumar please', caret: 19 });
  });
  it('reads mentions of known and typed names, the longest name first', () => {
    expect(findMentions('@Ravindra Kumar and @ravi, also @Meena, not x@y.com', people)).toEqual(['Ravindra Kumar', 'Ravi', 'Meena']);
    expect(findMentions('@John Smith can you check', [])).toEqual(['John Smith']);
    expect(mentionSpans('Ask @Ravi and @Asha Rao', ['Ravi', 'Asha Rao'])).toEqual([{ name: 'Ravi', start: 4, length: 5 }, { name: 'Asha Rao', start: 14, length: 9 }]);
  });
});

describe('comments with mentions and assigning (store)', () => {
  it('keeps mentions, assigns, unassigns and undoes', () => {
    const st = useStore.getState;
    st().newWorkbook();
    const sid = st().activeSheetId;
    st().addComment(sid, 1, 1, 'Can @Meena Iyer check this?', { assign: 'Meena Iyer' });
    let th = st().wb.sheets[0].comments!['1:1'];
    expect(th.replies[0].mentions).toEqual(['Meena Iyer']);
    expect(th.assignee).toBe('Meena Iyer');
    expect(commentPeople(st().wb)).toContain('Meena Iyer');
    expect(needsMe(th, 'meena iyer')).toBe(true);
    st().replyComment(sid, 1, 1, 'Done, over to @meena iyer');
    th = st().wb.sheets[0].comments!['1:1'];
    expect(th.replies[1].mentions).toEqual(['Meena Iyer']);
    st().assignComment(sid, 1, 1, 'Ravi');
    expect(st().wb.sheets[0].comments!['1:1'].assignee).toBe('Ravi');
    st().assignComment(sid, 1, 1, null);
    expect(st().wb.sheets[0].comments!['1:1'].assignee).toBeUndefined();
    st().undo();
    expect(st().wb.sheets[0].comments!['1:1'].assignee).toBe('Ravi');
    st().resolveComment(sid, 1, 1, true);
    expect(needsMe(st().wb.sheets[0].comments!['1:1'], 'Ravi')).toBe(false);
    st().resolveComment(sid, 1, 1, false);
    expect(st().wb.sheets[0].comments!['1:1'].resolved).toBe(false);
  });
});

describe('threaded comments in .xlsx', () => {
  it('writes Excel threaded comments with people, mentions, resolved and assignee, and reads them back', async () => {
    let wb = createWorkbook('c');
    const sh = createSheet('Data', [['a', 1], ['b', 2]]);
    sh.comments = {
      '0:1': { id: 'cm1', resolved: true, assignee: 'Ravi', replies: [
        { id: 're1', author: 'Asha Rao', text: 'Is 1 right? @Ravi', at: Date.UTC(2026, 0, 2, 10, 30), mentions: ['Ravi'] },
        { id: 're2', author: 'Ravi', text: 'Yes & checked <ok>', at: Date.UTC(2026, 0, 2, 11, 0) },
      ] },
    };
    sh.notes = { '1:0': 'plain note' };
    wb = { ...wb, sheets: [sh] };
    const blob = await exportXlsx(wb, new CalcEngine(wb));
    const buf = new Uint8Array(await blob.arrayBuffer());
    const zip = await JSZip.loadAsync(buf);
    const tc = await zip.file('xl/threadedComments/threadedComment1.xml')!.async('string');
    expect(tc).toContain('ref="B1"');
    expect(tc).toContain('done="1"');
    expect(tc).toContain(`parentId="${guidOf('comment:cm1:re1')}"`);
    expect(tc).toContain('startIndex="12" length="5"');
    expect(tc).toContain('Yes &amp; checked &lt;ok&gt;');
    const persons = await zip.file('xl/persons/person.xml')!.async('string');
    expect(persons).toContain('displayName="Asha Rao"');
    expect(await zip.file('xl/worksheets/_rels/sheet1.xml.rels')!.async('string')).toContain('threadedComments/threadedComment1.xml');
    expect(await zip.file('[Content_Types].xml')!.async('string')).toContain('application/vnd.ms-excel.threadedcomments+xml');
    const legacy = await zip.file('xl/comments1.xml')!.async('string');
    expect(legacy).toContain(`tc=${guidOf('comment:cm1:re1')}`);

    const res = importSpreadsheet(buf);
    const back = res.sheets[0];
    const th = back.comments!['0:1'];
    expect(th.replies.map(r => [r.author, r.text])).toEqual([['Asha Rao', 'Is 1 right? @Ravi'], ['Ravi', 'Yes & checked <ok>']]);
    expect(th.replies[0].mentions).toEqual(['Ravi']);
    expect(th.replies[0].at).toBe(Date.UTC(2026, 0, 2, 10, 30));
    expect(th.resolved).toBe(true);
    expect(th.assignee).toBe('Ravi');
    // the fallback note is not kept twice; a real note stays a note
    expect(back.notes?.['0:1']).toBeUndefined();
    expect(back.notes?.['1:0']).toBe('plain note');
  });
  it('reads a threaded comments part as Excel writes it', () => {
    const persons = readPersons('<personList><person displayName="Ann Lee" id="{P1}" userId="ann" providerId="AD"/><person displayName="Bo" id="{P2}"/></personList>');
    const th = readThreadedComments('<ThreadedComments><threadedComment ref="C4" dT="2025-05-01T09:00:00.00" personId="{P1}" id="{T1}"><text>Hey @Bo</text><mentions><mention mentionpersonId="{P2}" mentionId="{M}" startIndex="4" length="3"/></mentions></threadedComment><threadedComment ref="C4" dT="2025-05-01T10:00:00.00" personId="{P2}" id="{T2}" parentId="{T1}"><text>On it</text></threadedComment></ThreadedComments>', persons);
    expect(Object.keys(th)).toEqual(['3:2']);
    expect(th['3:2'].replies.map(r => r.author)).toEqual(['Ann Lee', 'Bo']);
    expect(th['3:2'].replies[0].mentions).toEqual(['Bo']);
    expect(th['3:2'].resolved).toBeUndefined();
  });
});

describe('workbook compare', () => {
  const make = (sheets: [string, (string | number | null)[][]][]): Workbook => ({ ...createWorkbook('w'), sheets: sheets.map(([n, rows]) => createSheet(n, rows)) });
  const cmp = (a: Workbook, b: Workbook) => {
    const ea = new CalcEngine(a), eb = new CalcEngine(b);
    return compareWorkbooks(a, (s, r, c) => ea.getValue(s.id, r, c), b, (s, r, c) => eb.getValue(s.id, r, c));
  };
  it('lists value, formula and format differences per sheet, and added and removed sheets', () => {
    const before = make([['Data', [['x', 1], ['y', 2], [null, '=B1+B2']]], ['Old', [['gone']]]]);
    const after = make([['data', [['x', 1], ['y', 5], [null, '=SUM(B1:B2)']]], ['New', [['hi']]]]);
    after.sheets[0].styles['0:0'] = { b: true };
    const d = cmp(after, before);
    const data = d.sheets.find(s => s.name === 'data')!;
    expect(data.status).toBe('changed');
    expect(data.sheetId).toBe(after.sheets[0].id);
    expect(data.cells.map(x => [x.r, x.c, x.kinds])).toEqual([[0, 0, ['format']], [1, 1, ['value']], [2, 1, ['formula', 'value']]]);
    expect(data.counts).toEqual({ value: 2, formula: 1, format: 1 });
    expect(d.sheets.find(s => s.name === 'New')!.status).toBe('added');
    expect(d.sheets.find(s => s.name === 'Old')!.status).toBe('removed');
    expect(d.total).toBe(5);
  });
  it('treats formula spacing and case, and number noise, as the same', () => {
    expect(diffCell({ raw: '=sum( A1 , A2 )', value: 3 }, { raw: '=SUM(A1,A2)', value: 3 + 1e-14 })).toEqual([]);
    expect(diffCell({ raw: '="a b"', value: 'a b' }, { raw: '="A B"', value: 'A B' })).toEqual(['formula', 'value']);
    expect(diffCell({ raw: 1, value: 1, style: { nf: 'General' } }, { raw: 1, value: 1 })).toEqual([]);
    const same = make([['S', [['a']]]]);
    expect(cmp(same, make([['S', [['a']]]])).sheets[0].status).toBe('same');
  });
  it('lists only so many cells but counts them all', () => {
    const rows = Array.from({ length: 30 }, (_, i) => [i]);
    const a = make([['S', rows]]), b = make([['S', rows.map(r => [r[0] + 1])]]);
    const ea = new CalcEngine(a), eb = new CalcEngine(b);
    const d = compareWorkbooks(a, (s, r, c) => ea.getValue(s.id, r, c), b, (s, r, c) => eb.getValue(s.id, r, c), 10);
    expect(d.sheets[0].cells).toHaveLength(10);
    expect(d.sheets[0].differing).toBe(30);
    expect(d.sheets[0].truncated).toBe(true);
  });
  it('finds only the cells changed since an .xlsx was saved', async () => {
    const { mergeImport } = await import('../../io/importer');
    const wb: Workbook = { ...createWorkbook('w'), sheets: [createSheet('Sales', [['Item', 'Qty', 'Price'], ['Pen', 2, 1.5], ['Ink', 3, 4], ['Total', '=SUM(B2:B3)', null]])] };
    const blob = await exportXlsx(wb, new CalcEngine(wb));
    const saved = mergeImport(createWorkbook('saved'), importSpreadsheet(new Uint8Array(await blob.arrayBuffer())), true);
    const now: Workbook = { ...wb, sheets: [{ ...wb.sheets[0], rows: wb.sheets[0].rows.map((r, i) => (i === 2 ? ['Ink', 7, 4] : r)) }] };
    const ea = new CalcEngine(now), eb = new CalcEngine(saved);
    const d = compareWorkbooks(now, (s, r, c) => ea.getValue(s.id, r, c), saved, (s, r, c) => eb.getValue(s.id, r, c));
    const sales = d.sheets.find(s => s.name === 'Sales')!;
    expect(sales.cells.filter(x => x.kinds.includes('value')).map(x => [x.r, x.c])).toEqual([[2, 1], [3, 1]]);
    expect(sales.counts.formula).toBe(0);
  });
});
