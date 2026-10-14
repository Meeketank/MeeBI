// Accessibility checker (Review > Check accessibility), after Excel's: charts and pictures with
// no alternative text, merged cells, sheets still called Sheet1, text that is hard to read on its
// fill, and tables whose header row is missing or blank. Each issue says where it is, why it
// matters, and — where the fix is simple — how to fix it in one step.

import type { Workbook, Sheet, Range, CellStyle } from './types';
import { contrastRatio } from './color';
import { rangeToA1, addrToA1, parseKey } from './address';

export type A11yKind = 'altText' | 'mergedCells' | 'sheetName' | 'contrast' | 'tableHeader';
export type A11ySeverity = 'error' | 'warning' | 'tip';

export interface A11yIssue {
  id: string;
  kind: A11yKind;
  severity: A11ySeverity;
  sheetId: string;
  sheetName: string;
  /** what the issue is on: "Chart 1", "B2:D2", "Sheet1" */
  where: string;
  message: string;
  /** the cell or range to go to */
  range?: Range;
  chartId?: string;
  objectId?: string;
  tableId?: string;
  /** cells with the same contrast problem, for the fix */
  cells?: string[];
  /** a suggestion for the fix: alt text, a sheet name, a font colour */
  suggestion?: string;
  /** the issue can be fixed without asking anything */
  autoFix: boolean;
}

export const A11Y_LABEL: Record<A11yKind, string> = {
  altText: 'Missing alternative text',
  mergedCells: 'Merged cells',
  sheetName: 'Default sheet name',
  contrast: 'Hard-to-read text contrast',
  tableHeader: 'Table without a header row',
};

export const A11Y_WHY: Record<A11yKind, string> = {
  altText: 'Screen readers read alternative text aloud so people who cannot see the chart or picture know what it shows.',
  mergedCells: 'Screen readers and keyboard navigation lose their place in merged cells, and sorting and filtering break around them.',
  sheetName: 'A name like Sheet1 says nothing about what is on the sheet when someone moves between sheets with a screen reader.',
  contrast: 'Text needs enough contrast with its fill (4.5 to 1, or 3 to 1 for large text) to be read by people with low vision.',
  tableHeader: 'Header names tell screen reader users what each column holds as they move through the table.',
};

const DEFAULT_SHEET = /^(sheet|tab|page)\s*\d+$/i;
const DEFAULT_FC = '#000000';
const DEFAULT_BG = '#ffffff';

/** Text of 18pt (24px), or 14pt (18.66px) bold, counts as large: it needs less contrast. */
const isLarge = (st: CellStyle | undefined) => (st?.fs ?? 11) >= 24 || ((st?.fs ?? 11) >= 18.66 && !!st?.b);

const blank = (v: unknown) => v === null || v === undefined || v === '';

function styleAt(sheet: Sheet, r: number, c: number): CellStyle | undefined {
  const own = sheet.styles[`${r}:${c}`];
  const col = sheet.colStyles[c];
  return own && col ? { ...col, ...own } : own ?? col;
}

/** The contrast of a cell's text with its fill, and the least it needs. */
export function cellContrast(st: CellStyle | undefined): { ratio: number; needs: number } {
  return { ratio: contrastRatio(st?.fc ?? DEFAULT_FC, st?.bg ?? DEFAULT_BG), needs: isLarge(st) ? 3 : 4.5 };
}

/** A font colour that reads well on the fill: near-black or white, whichever has more contrast. */
export function readableFontFor(bg: string | undefined): string {
  const back = bg ?? DEFAULT_BG;
  return contrastRatio('#000000', back) >= contrastRatio('#ffffff', back) ? '#000000' : '#ffffff';
}

/** Every accessibility issue in the workbook, errors first. */
export function checkAccessibility(wb: Workbook, opts: { maxContrast?: number } = {}): A11yIssue[] {
  const out: A11yIssue[] = [];
  const maxContrast = opts.maxContrast ?? 200;
  for (const sheet of wb.sheets) {
    if (sheet.hidden) continue;
    const base = { sheetId: sheet.id, sheetName: sheet.name };
    // charts and pictures with no alternative text
    (sheet.charts ?? []).forEach((ch, i) => {
      if (ch.alt?.trim()) return;
      const name = ch.title?.trim() || `Chart ${i + 1}`;
      out.push({ ...base, id: `alt:${ch.id}`, kind: 'altText', severity: 'error', where: name, chartId: ch.id,
        message: `The chart "${name}" has no alternative text.`, suggestion: ch.title?.trim() ? `${ch.type} chart: ${ch.title.trim()}` : '', autoFix: false });
    });
    (sheet.objects ?? []).forEach((o, i) => {
      if (o.alt?.trim() || !(o.kind === 'picture' || o.kind === 'shape')) return;
      if (o.kind === 'shape' && o.text?.trim()) return;   // a shape with words in it reads them out
      const name = o.title?.trim() || `${o.kind === 'picture' ? 'Picture' : 'Shape'} ${i + 1}`;
      out.push({ ...base, id: `alt:${o.id}`, kind: 'altText', severity: 'error', where: name, objectId: o.id,
        message: `The ${o.kind} "${name}" has no alternative text.`, suggestion: o.title?.trim() ?? '', autoFix: false });
    });
    // tables whose header row is missing or blank
    for (const t of wb.tables.filter(x => x.sheetId === sheet.id && !x.big)) {
      const empty: number[] = [];
      let numeric = 0;
      for (let c = t.c1; c <= t.c2; c++) {
        const h = sheet.rows[t.headerRow]?.[c];
        if (blank(h)) empty.push(c);
        else if (typeof h === 'number') numeric++;
      }
      const cols = t.c2 - t.c1 + 1;
      if (!empty.length && numeric < cols) continue;
      const range = { r1: t.headerRow, c1: t.c1, r2: t.headerRow, c2: t.c2 };
      out.push({ ...base, id: `hdr:${t.id}`, kind: 'tableHeader', severity: 'error', where: `${t.name} (${rangeToA1(range)})`, range, tableId: t.id,
        message: empty.length ? `The table ${t.name} has ${empty.length} blank header cell${empty.length === 1 ? '' : 's'}.` : `The table ${t.name} has numbers where its header names should be.`,
        autoFix: empty.length > 0 });
    }
    // merged cells
    for (const m of sheet.merges) {
      out.push({ ...base, id: `merge:${sheet.id}:${rangeToA1(m)}`, kind: 'mergedCells', severity: 'warning', where: rangeToA1(m), range: m,
        message: `Cells ${rangeToA1(m)} are merged.`, autoFix: true });
    }
    // hard-to-read text: cells with text whose colours have too little contrast, grouped by colours
    const groups = new Map<string, { cells: string[]; st: CellStyle; ratio: number; needs: number }>();
    let seen = 0;
    const consider = (key: string) => {
      const { r, c } = parseKey(key);
      if (blank(sheet.rows[r]?.[c])) return;
      const st = styleAt(sheet, r, c);
      if (!st?.fc && !st?.bg) return;
      const { ratio, needs } = cellContrast(st);
      if (ratio >= needs) return;
      const g = `${st.fc ?? DEFAULT_FC}|${st.bg ?? DEFAULT_BG}|${needs}`;
      const hit = groups.get(g);
      if (hit) hit.cells.push(key); else groups.set(g, { cells: [key], st, ratio, needs });
    };
    const styled = new Set(Object.keys(sheet.styles));
    for (const key of styled) { if (++seen > 200_000) break; consider(key); }
    // column-wide colours reach cells that have no style of their own
    const colored = Object.keys(sheet.colStyles).map(Number).filter(c => sheet.colStyles[c]?.fc || sheet.colStyles[c]?.bg);
    if (colored.length) sheet.rows.forEach((row, r) => { if (row) for (const c of colored) if (!styled.has(`${r}:${c}`)) consider(`${r}:${c}`); });
    for (const [g, x] of [...groups.entries()].slice(0, maxContrast)) {
      const first = parseKey(x.cells[0]);
      const where = x.cells.length > 1 ? `${addrToA1(first.r, first.c)} and ${x.cells.length - 1} more` : addrToA1(first.r, first.c);
      out.push({ ...base, id: `contrast:${sheet.id}:${g}`, kind: 'contrast', severity: 'warning', where, range: { r1: first.r, c1: first.c, r2: first.r, c2: first.c }, cells: x.cells,
        message: `Text in ${where} has a contrast of ${x.ratio.toFixed(1)} to 1 with its fill (it needs ${x.needs} to 1).`,
        suggestion: readableFontFor(x.st.bg), autoFix: true });
    }
    // sheet names like Sheet1
    if (DEFAULT_SHEET.test(sheet.name.trim())) {
      out.push({ ...base, id: `name:${sheet.id}`, kind: 'sheetName', severity: 'tip', where: sheet.name, message: `The sheet "${sheet.name}" still has its default name.`,
        suggestion: suggestSheetName(wb, sheet), autoFix: false });
    }
  }
  const rank: Record<A11ySeverity, number> = { error: 0, warning: 1, tip: 2 };
  return out.sort((a, b) => rank[a.severity] - rank[b.severity]);
}

/** A sheet name from what is on it: the name of its first table, or its first heading. */
export function suggestSheetName(wb: Workbook, sheet: Sheet): string {
  const t = wb.tables.find(x => x.sheetId === sheet.id);
  if (t) return t.name.replace(/_/g, ' ');
  for (const row of sheet.rows.slice(0, 5)) {
    const text = row?.find(v => typeof v === 'string' && v.trim() && !v.startsWith('='));
    if (typeof text === 'string') return text.trim().slice(0, 31).replace(/[\\/?*[\]:]/g, ' ');
  }
  return '';
}

/** The fixes that need nothing but the issue. Returns the fixed workbook, or null when it cannot. */
export function autoFix(wb: Workbook, issue: A11yIssue): Workbook | null {
  const mapSheet = (fn: (s: Sheet) => Sheet): Workbook => ({ ...wb, sheets: wb.sheets.map(s => (s.id === issue.sheetId ? fn(s) : s)) });
  switch (issue.kind) {
    case 'mergedCells':
      return issue.range ? mapSheet(s => ({ ...s, merges: s.merges.filter(m => !(m.r1 === issue.range!.r1 && m.c1 === issue.range!.c1 && m.r2 === issue.range!.r2 && m.c2 === issue.range!.c2)) })) : null;
    case 'contrast': {
      if (!issue.cells?.length || !issue.suggestion) return null;
      return mapSheet(s => {
        const styles = { ...s.styles };
        for (const k of issue.cells!) { const { r, c } = parseKey(k); styles[k] = { ...styleAt(s, r, c), fc: issue.suggestion }; }
        return { ...s, styles };
      });
    }
    case 'tableHeader': {
      const t = wb.tables.find(x => x.id === issue.tableId);
      if (!t) return null;
      return mapSheet(s => {
        const rows = s.rows.slice();
        const row = (rows[t.headerRow] ?? []).slice();
        const taken = new Set(row.filter(v => !blank(v)).map(v => String(v).toLowerCase()));
        for (let c = t.c1; c <= t.c2; c++) {
          if (!blank(row[c])) continue;
          let n = c - t.c1 + 1, name = `Column${n}`;
          while (taken.has(name.toLowerCase())) name = `Column${++n}`;
          taken.add(name.toLowerCase());
          row[c] = name;
        }
        rows[t.headerRow] = row;
        return { ...s, rows };
      });
    }
    default:
      return null;
  }
}

/** Set the alternative text of a chart or picture. */
export function setAltText(wb: Workbook, sheetId: string, target: { chartId?: string; objectId?: string }, alt: string): Workbook {
  return {
    ...wb,
    sheets: wb.sheets.map(s => s.id !== sheetId ? s : {
      ...s,
      charts: target.chartId ? (s.charts ?? []).map(c => (c.id === target.chartId ? { ...c, alt: alt.trim() || undefined } : c)) : s.charts,
      objects: target.objectId ? (s.objects ?? []).map(o => (o.id === target.objectId ? { ...o, alt: alt.trim() || undefined } : o)) : s.objects,
    }),
  };
}
