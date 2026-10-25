// Group/outline levels in .xlsx files. ExcelJS writes each row's and
// column's outline level; this sets Excel's "collapsed" marker on the
// summary row (or column) of each closed group, the way Excel itself does.

import type { Sheet } from '../engine/types';
import { outlineGroups, outlineDepth } from '../engine/outline';
import { colToLetters } from '../engine/address';

/** Fix the collapsed markers of one worksheet's XML. */
export function outlineXml(xml: string, sheet: Sheet): string {
  if (!sheet.rowLevels && !sheet.colLevels) return xml;
  const rowSummary = new Set(outlineGroups(sheet, 'rows').filter(g => g.collapsed).map(g => g.end + 1));
  const colSummary = new Set(outlineGroups(sheet, 'cols').filter(g => g.collapsed).map(g => g.end + 1));
  xml = xml.replace(/<row\b([^>]*?)(\/?)>/g, (_m, attrs: string, close: string) => {
    let a = attrs.replace(/\s+collapsed="[^"]*"/, '');
    const r = +(/\br="(\d+)"/.exec(a)?.[1] ?? 0) - 1;
    if (rowSummary.has(r)) a += ' collapsed="1"';
    return `<row${a}${close}>`;
  });
  // a summary row with nothing in it is not written by ExcelJS: add an empty one in order
  for (const r of rowSummary) {
    if (new RegExp(`<row\\b[^>]*\\br="${r + 1}"`).test(xml)) continue;
    const el = `<row r="${r + 1}" collapsed="1"/>`;
    const after = [...xml.matchAll(/<row\b[^>]*\br="(\d+)"/g)].find(m => +m[1] > r + 1);
    xml = after ? xml.slice(0, after.index) + el + xml.slice(after.index) : xml.replace(/<sheetData\/>/, `<sheetData>${el}</sheetData>`).replace('</sheetData>', (xml.includes('<sheetData/>') ? '' : el) + '</sheetData>');
  }
  xml = xml.replace(/<col\b([^>]*?)\/>/g, (_m, attrs: string) => {
    let a = attrs.replace(/\s+collapsed="[^"]*"/, '');
    const min = +(/\bmin="(\d+)"/.exec(a)?.[1] ?? 0) - 1, max = +(/\bmax="(\d+)"/.exec(a)?.[1] ?? 0) - 1;
    if (min === max && colSummary.has(min)) a += ' collapsed="1"';
    return `<col${a}/>`;
  });
  void colToLetters;
  // the outline symbols sit below and right of their groups (Excel's default)
  const depthR = outlineDepth(sheet, 'rows'), depthC = outlineDepth(sheet, 'cols');
  xml = xml.replace(/<sheetFormatPr\b([^>]*?)\/>/, (_m, a: string) => `<sheetFormatPr${a.replace(/\s+outlineLevel(Row|Col)="\d+"/g, '')}${depthR ? ` outlineLevelRow="${depthR}"` : ''}${depthC ? ` outlineLevelCol="${depthC}"` : ''}/>`);
  return xml;
}

/** Outline levels read by SheetJS (`level` on its row and column info). */
export function readLevels(info: ({ level?: number } | undefined)[] | undefined): Record<number, number> | undefined {
  const out: Record<number, number> = {};
  (info ?? []).forEach((x, i) => { if (x?.level && x.level > 0) out[i] = Math.min(7, x.level); });
  return Object.keys(out).length ? out : undefined;
}
