// Excel round-trip extras: sheet tab colours, print setup (orientation, paper,
// margins, fit to width, print area, repeated heading rows, headers and
// footers), sheet protection, conditional formatting, and the VBA project of
// .xlsm files (kept so it can be written back), read from and written to the
// workbook XML. Also a plain .xls (Excel 97-2003) writer.

import type { CellStyle, CondFormat, CondOp, IconSet, PageSetup, Range, Sheet, Workbook } from '../engine/types';
import { parseRange, rangeToA1, newId, cellKey } from '../engine/address';
import { shiftFormula } from '../engine/formula/parser';
import { toFileFormula, fromFileFormula } from './xlsxFormulas';

const attr = (tag: string, name: string): string | undefined => new RegExp(`\\b${name}="([^"]*)"`).exec(tag)?.[1];
const unxml = (t: string) => t.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
const rgb = (tag: string | undefined): string | undefined => { const v = tag ? attr(tag, 'rgb') : undefined; return v && /^[0-9A-F]{6,8}$/i.test(v) ? '#' + v.slice(-6).toLowerCase() : undefined; };

// ── reading ─────────────────────────────────────────────────────────────────

/** The differential styles (dxf) conditional formats point at. */
export function parseDxfs(stylesXml: string | null): CellStyle[] {
  const sec = stylesXml ? /<dxfs\b[^>]*>([\s\S]*?)<\/dxfs>/.exec(stylesXml)?.[1] : undefined;
  if (!sec) return [];
  return [...sec.matchAll(/<dxf>([\s\S]*?)<\/dxf>|<dxf\/>/g)].map(m => {
    const d = m[1] ?? '';
    const s: CellStyle = {};
    const font = /<font>([\s\S]*?)<\/font>/.exec(d)?.[1];
    if (font) {
      if (/<b\/>|<b val="1"\/>/.test(font)) s.b = true;
      if (/<i\/>|<i val="1"\/>/.test(font)) s.i = true;
      if (/<u\/>|<u val="single"\/>/.test(font)) s.u = true;
      if (/<strike\/>/.test(font)) s.s = true;
      const c = rgb(/<color\b[^>]*\/>/.exec(font)?.[0]);
      if (c) s.fc = c;
    }
    const fill = /<fill>([\s\S]*?)<\/fill>/.exec(d)?.[1];
    if (fill) { const c = rgb(/<bgColor\b[^>]*\/>/.exec(fill)?.[0]) ?? rgb(/<fgColor\b[^>]*\/>/.exec(fill)?.[0]); if (c) s.bg = c; }
    return s;
  });
}

const CELL_OPS: Record<string, CondOp> = { equal: 'eq', notEqual: 'neq', greaterThan: 'gt', greaterThanOrEqual: 'gte', lessThan: 'lt', lessThanOrEqual: 'lte', between: 'between' };
const ICONS_IN: Record<string, IconSet> = {
  '3Arrows': 'arrows3', '3ArrowsGray': 'arrows3', '4Arrows': 'arrows4', '4ArrowsGray': 'arrows4', '5Arrows': 'arrows5', '5ArrowsGray': 'arrows5', '3Triangles': 'triangles3',
  '3TrafficLights1': 'traffic3', '3TrafficLights2': 'traffic3', '3Signs': 'signs3', '3Symbols': 'symbols3', '3Symbols2': 'symbols3', '3Flags': 'flags3', '3Stars': 'stars3',
  '4Rating': 'ratings4', '5Rating': 'ratings5', '5Quarters': 'quarters5',
};
const ICONS_OUT = Object.fromEntries(Object.entries(ICONS_IN).filter(([k]) => !/Gray|2$|Lights2/.test(k)).map(([k, v]) => [v, k])) as Record<IconSet, string>;

const literal = (f: string | undefined) => { if (f === undefined) return ''; const t = unxml(f).trim(); return /^".*"$/.test(t) ? t.slice(1, -1).replace(/""/g, '"') : t; };

/** <conditionalFormatting> blocks of a worksheet. */
export function parseCondFormats(sheetXml: string, dxfs: CellStyle[]): CondFormat[] {
  const out: CondFormat[] = [];
  for (const block of sheetXml.matchAll(/<conditionalFormatting\b([^>]*)>([\s\S]*?)<\/conditionalFormatting>/g)) {
    const ranges = (attr(block[1], 'sqref') ?? '').split(/\s+/).map(r => parseRange(r)).filter((r): r is Range => !!r);
    for (const rule of block[2].matchAll(/<cfRule\b([^>]*?)(?:\/>|>([\s\S]*?)<\/cfRule>)/g)) {
      const head = rule[1], body = rule[2] ?? '';
      const type = attr(head, 'type');
      const style = dxfs[+(attr(head, 'dxfId') ?? -1)] ?? {};
      const formulas = [...body.matchAll(/<formula>([\s\S]*?)<\/formula>/g)].map(m => m[1]);
      let make: ((range: Range) => CondFormat) | null = null;
      if (type === 'cellIs') {
        const op = CELL_OPS[attr(head, 'operator') ?? ''];
        if (op) make = range => ({ id: newId('cf'), kind: 'rule', range, op, value: literal(formulas[0]), value2: op === 'between' ? literal(formulas[1]) : undefined, style });
      } else if (type === 'containsText' || type === 'notContainsText' || type === 'beginsWith' || type === 'endsWith') {
        const op: CondOp = type === 'containsText' ? 'contains' : type === 'notContainsText' ? 'notContains' : type === 'beginsWith' ? 'begins' : 'ends';
        make = range => ({ id: newId('cf'), kind: 'rule', range, op, value: unxml(attr(head, 'text') ?? ''), style });
      } else if (type === 'containsBlanks' || type === 'notContainsBlanks') {
        make = range => ({ id: newId('cf'), kind: 'rule', range, op: type === 'containsBlanks' ? 'blank' : 'notBlank', value: '', style });
      } else if (type === 'top10') {
        const bottom = attr(head, 'bottom') === '1', pct = attr(head, 'percent') === '1';
        const op: CondOp = pct ? (bottom ? 'bottom10pct' : 'top10pct') : bottom ? 'bottom10' : 'top10';
        make = range => ({ id: newId('cf'), kind: 'rule', range, op, value: attr(head, 'rank') ?? '10', style });
      } else if (type === 'aboveAverage') {
        make = range => ({ id: newId('cf'), kind: 'rule', range, op: attr(head, 'aboveAverage') === '0' ? 'belowAvg' : 'aboveAvg', value: '', style });
      } else if (type === 'duplicateValues' || type === 'uniqueValues') {
        make = range => ({ id: newId('cf'), kind: 'rule', range, op: type === 'duplicateValues' ? 'duplicate' : 'unique', value: '', style });
      } else if (type === 'colorScale') {
        const colors = [...body.matchAll(/<color\b[^>]*\/>/g)].map(m => rgb(m[0]) ?? '#ffffff');
        if (colors.length >= 2) make = range => ({ id: newId('cf'), kind: 'scale', range, min: colors[0], mid: colors.length > 2 ? colors[1] : undefined, max: colors[colors.length - 1] });
      } else if (type === 'dataBar') {
        const color = rgb(/<color\b[^>]*\/>/.exec(body)?.[0]) ?? '#638ec6';
        make = range => ({ id: newId('cf'), kind: 'bar', range, color });
      } else if (type === 'iconSet') {
        const tag = /<iconSet\b[^>]*>/.exec(body)?.[0] ?? '';
        const set = ICONS_IN[attr(tag, 'iconSet') ?? '3TrafficLights1'] ?? 'traffic3';
        make = range => ({ id: newId('cf'), kind: 'icons', range, set, reverse: attr(tag, 'reverse') === '1' || undefined });
      } else if (type === 'expression' && formulas[0]) {
        // "Use a formula": written for the first range's top-left cell; each further range gets it shifted to its own corner
        const f = '=' + fromFileFormula(unxml(formulas[0]).trim());
        const first = ranges[0];
        make = range => {
          const own = first ? shiftFormula(f, range.r1 - first.r1, range.c1 - first.c1) : f;
          // the blank / not blank rules MeeBI writes come back as themselves
          const tl = rangeToA1({ ...range, r2: range.r1, c2: range.c1 });
          const blank = own.replace(/\$/g, '').toUpperCase();
          if (blank === `=LEN(TRIM(${tl}))=0`) return { id: newId('cf'), kind: 'rule', range, op: 'blank', value: '', style };
          if (blank === `=LEN(TRIM(${tl}))>0`) return { id: newId('cf'), kind: 'rule', range, op: 'notBlank', value: '', style };
          return { id: newId('cf'), kind: 'formula', range, formula: own, style };
        };
      }
      if (make) for (const r of ranges) out.push(make(r));
    }
  }
  return out;
}

const PAPER_IN: Record<string, PageSetup['paper']> = { '1': 'letter', '5': 'legal', '8': 'a3', '9': 'a4' };
const PAPER_OUT: Record<string, number> = { letter: 1, legal: 5, a3: 8, a4: 9 };
const MARGINS: Record<string, { left: number; right: number; top: number; bottom: number; header: number; footer: number }> = {
  normal: { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 },
  narrow: { left: 0.25, right: 0.25, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 },
  wide: { left: 1, right: 1, top: 1, bottom: 1, header: 0.5, footer: 0.5 },
};

// Excel header/footer codes ⇄ MeeBI's &[Page]-style codes
const HF_IN: [RegExp, string][] = [[/&P/g, '&[Page]'], [/&N/g, '&[Pages]'], [/&D/g, '&[Date]'], [/&T/g, '&[Time]'], [/&A/g, '&[Sheet]'], [/&F/g, '&[File]']];
function hfIn(text: string | undefined): { l?: string; c?: string; r?: string } | undefined {
  if (!text) return undefined;
  const t = unxml(text).replace(/&"[^"]*"|&\d+|&[BIUSEXYK]/g, '');
  const out: { l?: string; c?: string; r?: string } = {};
  for (const m of t.matchAll(/&([LCR])((?:[^&]|&(?![LCR]))*)/g)) {
    let v = m[2];
    for (const [re, code] of HF_IN) v = v.replace(re, code);
    if (v.trim()) out[m[1].toLowerCase() as 'l' | 'c' | 'r'] = v;
  }
  if (!/&[LCR]/.test(t) && t.trim()) { let v = t; for (const [re, code] of HF_IN) v = v.replace(re, code); out.c = v; }
  return Object.keys(out).length ? out : undefined;
}
export function hfOut(p?: { l?: string; c?: string; r?: string }): string | undefined {
  if (!p) return undefined;
  const conv = (v: string) => v.replace(/&\[Page\]/g, '&P').replace(/&\[Pages\]/g, '&N').replace(/&\[Date\]/g, '&D').replace(/&\[Time\]/g, '&T').replace(/&\[Sheet\]/g, '&A').replace(/&\[File\]/g, '&F');
  const s = (p.l ? '&L' + conv(p.l) : '') + (p.c ? '&C' + conv(p.c) : '') + (p.r ? '&R' + conv(p.r) : '');
  return s || undefined;
}

export interface SheetExtras { tabColor?: string; pageSetup?: PageSetup; protected?: boolean; condFormats: CondFormat[] }

export function parseSheetExtras(sheetXml: string, dxfs: CellStyle[]): SheetExtras {
  const out: SheetExtras = { condFormats: parseCondFormats(sheetXml, dxfs) };
  const sheetPr = /<sheetPr\b[^>]*>([\s\S]*?)<\/sheetPr>|<sheetPr\b[^>]*\/>/.exec(sheetXml)?.[0] ?? '';
  out.tabColor = rgb(/<tabColor\b[^>]*\/>/.exec(sheetPr)?.[0]);
  const ps: PageSetup = {};
  const setup = /<pageSetup\b[^>]*\/?>/.exec(sheetXml)?.[0];
  if (setup) {
    const o = attr(setup, 'orientation'); if (o === 'landscape' || o === 'portrait') ps.orientation = o;
    const paper = PAPER_IN[attr(setup, 'paperSize') ?? '']; if (paper) ps.paper = paper;
    if (/fitToPage="(1|true)"/.test(sheetPr) && attr(setup, 'fitToWidth') !== '0') ps.fit = 'width';
  }
  const opts = /<printOptions\b[^>]*\/?>/.exec(sheetXml)?.[0];
  if (opts) {
    if (/gridLines="(1|true)"/.test(opts)) ps.gridlines = true;
    if (/headings="(1|true)"/.test(opts)) ps.headings = true;
    if (/horizontalCentered="(1|true)"/.test(opts)) ps.center = true;
  }
  const margins = /<pageMargins\b[^>]*\/?>/.exec(sheetXml)?.[0];
  if (margins) { const left = +(attr(margins, 'left') ?? 0.7); ps.margins = left < 0.45 ? 'narrow' : left > 0.9 ? 'wide' : 'normal'; }
  const hf = /<headerFooter\b[^>]*>([\s\S]*?)<\/headerFooter>/.exec(sheetXml)?.[1];
  if (hf) {
    ps.header = hfIn(/<oddHeader>([\s\S]*?)<\/oddHeader>/.exec(hf)?.[1]);
    ps.footer = hfIn(/<oddFooter>([\s\S]*?)<\/oddFooter>/.exec(hf)?.[1]);
  }
  if (Object.values(ps).some(v => v !== undefined)) out.pageSetup = ps;
  const prot = /<sheetProtection\b[^>]*\/?>/.exec(sheetXml)?.[0];
  if (prot && /\bsheet="(1|true)"/.test(prot)) out.protected = true;
  return out;
}

/** Print area and repeated heading rows from Excel's _xlnm defined names. */
export function applyPrintNames(sheet: Sheet, names: { Name: string; Ref: string; Sheet?: number }[], index: number) {
  for (const n of names) {
    if (n.Sheet !== index) continue;
    if (n.Name === '_xlnm.Print_Area') {
      const rg = parseRange(n.Ref.replace(/^=/, '').replace(/^.*!/, '').replace(/\$/g, '').split(',')[0]);
      if (rg) sheet.pageSetup = { ...(sheet.pageSetup ?? {}), area: rg };
    } else if (n.Name === '_xlnm.Print_Titles') {
      const m = /\$?(\d+):\$?(\d+)/.exec(n.Ref.replace(/^.*!/, ''));
      if (m && +m[1] === 1) sheet.pageSetup = { ...(sheet.pageSetup ?? {}), repeatRows: +m[2] };
    }
  }
}

// ── writing (through ExcelJS) ─────────────────────────────────────────────

type ExcelWs = {
  properties: Record<string, unknown>;
  pageSetup: Record<string, unknown>;
  headerFooter: Record<string, unknown>;
  addConditionalFormatting(cf: unknown): void;
  protect(password: string, opts: Record<string, boolean>): Promise<void>;
  getCell(r: number, c: number): { protection?: unknown };
};

const argb = (hex: string) => 'FF' + hex.replace('#', '').slice(0, 6).toUpperCase();
const OPS_OUT: Partial<Record<CondOp, string>> = { eq: 'equal', neq: 'notEqual', gt: 'greaterThan', gte: 'greaterThanOrEqual', lt: 'lessThan', lte: 'lessThanOrEqual', between: 'between' };
const quoteIfText = (v: string) => (v !== '' && isFinite(Number(v)) ? v : `"${v.replace(/"/g, '""')}"`);

function dxfOut(s: CellStyle) {
  const style: Record<string, unknown> = {};
  const font: Record<string, unknown> = {};
  if (s.b) font.bold = true;
  if (s.i) font.italic = true;
  if (s.u) font.underline = true;
  if (s.s) font.strike = true;
  if (s.fc) font.color = { argb: argb(s.fc) };
  if (Object.keys(font).length) style.font = font;
  if (s.bg) style.fill = { type: 'pattern', pattern: 'solid', bgColor: { argb: argb(s.bg) } };
  return style;
}

/** Excel rule for one MeeBI conditional format (null when Excel has no equivalent). */
export function cfRuleOut(cf: CondFormat, priority: number): Record<string, unknown> | null {
  if (cf.kind === 'scale') {
    const cfvo = cf.mid ? [{ type: 'min' }, { type: 'percentile', value: 50 }, { type: 'max' }] : [{ type: 'min' }, { type: 'max' }];
    const color = (cf.mid ? [cf.min, cf.mid, cf.max] : [cf.min, cf.max]).map(c => ({ argb: argb(c) }));
    return { type: 'colorScale', priority, cfvo, color };
  }
  if (cf.kind === 'bar') return { type: 'dataBar', priority, cfvo: [{ type: 'min' }, { type: 'max' }], color: { argb: argb(cf.color) }, gradient: true };
  if (cf.kind === 'formula') return { type: 'expression', priority, style: dxfOut(cf.style), formulae: [toFileFormula(cf.formula.replace(/^=/, ''))] };
  if (cf.kind === 'icons') return { type: 'iconSet', priority, iconSet: ICONS_OUT[cf.set] ?? '3TrafficLights1', reverse: !!cf.reverse, cfvo: [{ type: 'percent', value: 0 }, { type: 'percent', value: 33 }, { type: 'percent', value: 67 }] };
  const style = dxfOut(cf.style);
  const op = cf.op;
  const cellOp = OPS_OUT[op];
  if (cellOp) return { type: 'cellIs', priority, operator: cellOp, formulae: op === 'between' ? [quoteIfText(cf.value), quoteIfText(cf.value2 ?? '')] : [quoteIfText(cf.value)], style };
  const tl = rangeToA1({ ...cf.range, r2: cf.range.r1, c2: cf.range.c1 });
  const t = `"${cf.value.replace(/"/g, '""')}"`;
  switch (op) {
    case 'contains': return { type: 'containsText', operator: 'containsText', text: cf.value, priority, style, formulae: [`NOT(ISERROR(SEARCH(${t},${tl})))`] };
    case 'notContains': return { type: 'containsText', operator: 'notContains', text: cf.value, priority, style, formulae: [`ISERROR(SEARCH(${t},${tl}))`] };
    case 'begins': return { type: 'containsText', operator: 'beginsWith', text: cf.value, priority, style, formulae: [`LEFT(${tl},LEN(${t}))=${t}`] };
    case 'ends': return { type: 'containsText', operator: 'endsWith', text: cf.value, priority, style, formulae: [`RIGHT(${tl},LEN(${t}))=${t}`] };
    case 'blank': return { type: 'expression', priority, style, formulae: [`LEN(TRIM(${tl}))=0`] };
    case 'notBlank': return { type: 'expression', priority, style, formulae: [`LEN(TRIM(${tl}))>0`] };
    case 'top10': case 'bottom10': case 'top10pct': case 'bottom10pct':
      return { type: 'top10', priority, rank: Math.max(1, parseInt(cf.value) || 10), percent: op.endsWith('pct'), bottom: op.startsWith('bottom'), style };
    case 'aboveAvg': case 'belowAvg': return { type: 'aboveAverage', priority, aboveAverage: op === 'aboveAvg', style };
    case 'duplicate': return { type: 'duplicateValues', priority, style };
    case 'unique': return { type: 'uniqueValues', priority, style };
    default: return null;
  }
}

/** Tab colour, print setup, conditional formats and protection on an ExcelJS worksheet. */
export async function writeSheetExtras(ws: ExcelWs, sheet: Sheet) {
  if (sheet.tabColor) ws.properties.tabColor = { argb: argb(sheet.tabColor) };
  const p = sheet.pageSetup;
  if (p) {
    const m = MARGINS[p.margins ?? 'normal'];
    Object.assign(ws.pageSetup, {
      orientation: p.orientation ?? 'portrait',
      paperSize: PAPER_OUT[p.paper ?? 'a4'],
      margins: m,
      ...(p.fit === 'width' ? { fitToPage: true, fitToWidth: 1, fitToHeight: 0 } : {}),
      ...(p.gridlines ? { showGridLines: true } : {}),
      ...(p.headings ? { showRowColHeaders: true } : {}),
      ...(p.center ? { horizontalCentered: true } : {}),
      ...(p.area ? { printArea: rangeToA1(p.area) } : {}),
      ...(p.repeatRows ? { printTitlesRow: `1:${p.repeatRows}` } : {}),
    });
    const head = hfOut(p.header), foot = hfOut(p.footer);
    if (head) ws.headerFooter.oddHeader = head;
    if (foot) ws.headerFooter.oddFooter = foot;
  }
  let priority = 1;
  for (const cf of sheet.condFormats ?? []) {
    const rule = cfRuleOut(cf, priority);
    if (!rule) continue;
    priority++;
    try { ws.addConditionalFormatting({ ref: rangeToA1(cf.range), rules: [rule] }); } catch { /* a rule Excel can't hold */ }
  }
  if (sheet.protected) {
    for (const k of Object.keys(sheet.unlocked ?? {})) {
      const [r, c] = k.split(':').map(Number);
      ws.getCell(r + 1, c + 1).protection = { locked: false };
    }
    await ws.protect('', { selectLockedCells: true, selectUnlockedCells: true });
  }
}

// ── .xlsm: the VBA project goes back in ───────────────────────────────────

export function bytesToBase64(b: Uint8Array): string {
  let s = '';
  for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode(...b.subarray(i, i + 0x8000));
  return btoa(s);
}
export function base64ToBytes(s: string): Uint8Array {
  const bin = atob(s);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

/** Turn an .xlsx file into an .xlsm carrying the VBA project read from the original file. */
export async function addVbaProject(xlsx: ArrayBuffer | Uint8Array, vbaBase64: string): Promise<Uint8Array> {
  const JSZip = ((await import('jszip')) as unknown as { default: typeof import('jszip') }).default;
  const zip = await JSZip.loadAsync(xlsx);
  zip.file('xl/vbaProject.bin', base64ToBytes(vbaBase64));
  const ct = await zip.file('[Content_Types].xml')!.async('string');
  let next = ct.replace('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml', 'application/vnd.ms-excel.sheet.macroEnabled.main+xml');
  if (!/Extension="bin"/.test(next)) next = next.replace('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">', '$&<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>');
  zip.file('[Content_Types].xml', next);
  const relsPath = 'xl/_rels/workbook.xml.rels';
  const rels = await zip.file(relsPath)!.async('string');
  if (!/vbaProject\.bin/.test(rels)) zip.file(relsPath, rels.replace('</Relationships>', '<Relationship Id="rIdVBA1" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>'));
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

// ── .xls (Excel 97-2003) ──────────────────────────────────────────────────

/** Values, formulas, number formats, merges and column widths as an .xls file (formatting beyond that needs .xlsx). */
export async function exportXls(wb: Workbook, valueOf: (sheet: Sheet, r: number, c: number) => unknown, formulaOf: (sheet: Sheet, r: number, c: number, raw: string) => string): Promise<Uint8Array> {
  const XLSX = await import('xlsx');
  const book = XLSX.utils.book_new();
  for (const sheet of wb.sheets) {
    const ws: Record<string, unknown> = {};
    let maxR = 0, maxC = 0;
    sheet.rows.forEach((row, r) => row?.forEach((raw, c) => {
      if (raw === null || raw === undefined) return;
      maxR = Math.max(maxR, r); maxC = Math.max(maxC, c);
      const addr = XLSX.utils.encode_cell({ r, c });
      const nf = sheet.styles[cellKey(r, c)]?.nf ?? sheet.colStyles[c]?.nf;
      if (typeof raw === 'string' && raw.startsWith('=')) {
        const v = valueOf(sheet, r, c);
        ws[addr] = { t: typeof v === 'number' ? 'n' : typeof v === 'boolean' ? 'b' : 's', v: v ?? '', f: formulaOf(sheet, r, c, raw).replace(/^=/, ''), ...(nf ? { z: nf } : {}) };
      } else ws[addr] = { t: typeof raw === 'number' ? 'n' : typeof raw === 'boolean' ? 'b' : 's', v: raw, ...(nf ? { z: nf } : {}) };
    }));
    ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxR, c: maxC } });
    ws['!merges'] = sheet.merges.map(m => ({ s: { r: m.r1, c: m.c1 }, e: { r: m.r2, c: m.c2 } }));
    ws['!cols'] = Array.from({ length: maxC + 1 }, (_, c) => ({ wpx: sheet.colWidths[c] ?? 80, hidden: !!sheet.hiddenCols[c] }));
    XLSX.utils.book_append_sheet(book, ws as never, sheet.name.slice(0, 31));
  }
  return new Uint8Array(XLSX.write(book, { type: 'array', bookType: 'biff8' }) as ArrayBuffer);
}

