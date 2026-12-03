// Column types on import, like Power Query's "detect data types": numbers and
// dates that a system exported as text ("40", "05-07-2026") become real
// numbers and dates, so they can be totalled, averaged and grouped by month.
// Identifiers and codes ("2600001029", "00123") stay text.

import type { Range, Sheet } from '../engine/types';
import { cellKey } from '../engine/address';
import { parseDateString } from '../engine/values';
import { detectDateOrder } from './csv';
import { isIdName } from '../engine/understand';

const NUM_RE = /^[+-]?(?:[$€£¥₹]\s?)?(?:\d{1,3}(?:,\d{2,3})+|\d+)?(?:\.\d+)?%?$/;
const DATE_RE = /^(\d{1,4})[-/.](\d{1,2}|[A-Za-z]{3,9})[-/.](\d{2,4})(?:[ T]\d{1,2}:\d{2}(?::\d{2})?(?:\s*[AP]M)?)?$|^\d{1,2}[-\s][A-Za-z]{3,9}[-\s,]+\d{2,4}$|^[A-Za-z]{3,9}\s+\d{1,2},?\s+\d{4}$/;
const ID_NAME = /(^|[\s_\-./(])(id|ids|code|no|nos|num|number|key|sku|uuid|guid|ref|zip|pin|pincode|postcode|phone|mobile|tel|aadhaar|pan|account|acct|ifsc|gstin)\.?\)?\s*$|\b(id|code|phone|mobile|zip|pin)\b/i;

export interface TypeFix { column: string; to: 'number' | 'date'; cells: number }

/** Convert text numbers/dates in each column of a table range (header row = range.r1). Mutates the sheet. */
export function fixColumnTypes(sheet: Sheet, range: Range, fallbackOrder: 'dmy' | 'mdy' = 'dmy'): TypeFix[] {
  const out: TypeFix[] = [];
  for (let c = range.c1; c <= range.c2; c++) {
    const header = String(sheet.rows[range.r1]?.[c] ?? '').trim();
    const texts: { r: number; s: string }[] = [];
    let others = 0;
    for (let r = range.r1 + 1; r <= range.r2; r++) {
      const v = sheet.rows[r]?.[c];
      if (v === null || v === undefined || v === '') continue;
      if (typeof v === 'string') { if (v.startsWith('=')) { others++; continue; } texts.push({ r, s: v.trim() }); } else others++;
    }
    if (texts.length < 2 || texts.length < others) continue;
    const isId = ID_NAME.test(header) || isIdName(header);

    // dates: the header may say the order, e.g. "(MM-DD-YYYY)"
    const dateLike = texts.filter(t => DATE_RE.test(t.s)).length;
    if (dateLike >= texts.length * 0.9 && !isId) {
      const hint = /\b(mm|m)[-/.](dd|d)[-/.]y/i.test(header) ? 'mdy' : /\b(dd|d)[-/.](mm|m)[-/.]y/i.test(header) ? 'dmy' : /\by{2,4}[-/.]m/i.test(header) ? 'ymd' : null;
      const order = hint ?? detectDateOrder(texts.map(t => t.s), fallbackOrder);
      const parsed = texts.map(t => ({ ...t, d: parseDateString(t.s, order) }));
      if (parsed.filter(p => p.d).length >= texts.length * 0.9) {
        const fmt = parsed.some(p => p.d?.hasTime) ? 'dd-mmm-yyyy hh:mm' : 'dd-mmm-yyyy';
        let n = 0;
        for (const p of parsed) {
          if (!p.d) continue;
          sheet.rows[p.r][c] = p.d.serial;
          const k = cellKey(p.r, c);
          sheet.styles[k] = { ...(sheet.styles[k] ?? {}), nf: fmt };
          n++;
        }
        out.push({ column: header, to: 'date', cells: n });
        continue;
      }
    }

    // numbers: not for identifiers, codes with leading zeros, or long digit strings
    if (isId) continue;
    const nums = texts.filter(t => NUM_RE.test(t.s) && /\d/.test(t.s));
    if (nums.length < texts.length * 0.9) continue;
    if (nums.some(t => /^0\d/.test(t.s) || /^\d{9,}$/.test(t.s))) continue;
    let n = 0;
    const pct = nums.filter(t => t.s.endsWith('%')).length > nums.length / 2;
    const cur = /^[+-]?([$€£¥₹])/.exec(nums.find(t => /^[+-]?[$€£¥₹]/.test(t.s))?.s ?? '')?.[1];
    for (const t of nums) {
      let x = parseFloat(t.s.replace(/[,$€£¥₹%\s]/g, ''));
      if (!isFinite(x)) continue;
      if (t.s.endsWith('%')) x /= 100;
      sheet.rows[t.r][c] = x;
      if (pct || cur) { const k = cellKey(t.r, c); sheet.styles[k] = { ...(sheet.styles[k] ?? {}), nf: pct ? '0%' : `"${cur}"#,##0.00` }; }
      n++;
    }
    out.push({ column: header, to: 'number', cells: n });
  }
  return out;
}

/** A heading that names a date (Maturity Date, Value Dt, Expiry, Due on). */
export const DATE_HEADING = /(^|[^a-z])(date|dates|dt|dated|maturity|matures|expiry|expires|expiration|due|doj|dob|dod|settlement|issued|created|updated|modified|posted|booked|deadline|start\s*on|end\s*on|valid\s*(till|until|to))(?![a-z])|date$/i;

/**
 * Dates stored as bare serial numbers (47971 for 3 May 2031) in a column whose heading names a date: shown and
 * grouped as dates. Only whole numbers between 1950 and 2100 count, nine in ten of the column's figures.
 * `shown` is the sheet as its formulas show (a formula that works out a date counts too). Mutates the sheet's styles.
 */
export function serialDates(sheet: Sheet, shown: Sheet, range: Range): TypeFix[] {
  const out: TypeFix[] = [];
  const LO = 18264, HI = 73051;
  for (let c = range.c1; c <= range.c2; c++) {
    const header = String(shown.rows[range.r1]?.[c] ?? '').trim();
    if (!DATE_HEADING.test(header) || isIdName(header)) continue;
    let nums = 0, ok = 0, styled = 0, other = 0;
    for (let r = range.r1 + 1; r <= range.r2; r++) {
      const v = shown.rows[r]?.[c];
      if (v === null || v === undefined || v === '') continue;
      if (typeof v !== 'number') { other++; continue; }
      nums++;
      if (Number.isInteger(v) && v >= LO && v <= HI) ok++;
      const nf = sheet.styles[cellKey(r, c)]?.nf ?? sheet.colStyles[c]?.nf;
      if (nf && /[dy]/i.test(nf.replace(/"[^"]*"/g, '')) && !/^general$/i.test(nf)) styled++;
    }
    if (nums < 2 || other > nums * 0.1 || ok < nums * 0.9 || styled >= nums * 0.5) continue;
    let n = 0;
    for (let r = range.r1 + 1; r <= range.r2; r++) {
      const v = shown.rows[r]?.[c];
      if (typeof v !== 'number' || !Number.isInteger(v) || v < LO || v > HI) continue;
      const k = cellKey(r, c);
      sheet.styles[k] = { ...(sheet.styles[k] ?? {}), nf: 'dd-mmm-yyyy' };
      n++;
    }
    if (n) out.push({ column: header, to: 'date', cells: n });
  }
  return out;
}
