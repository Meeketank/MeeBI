// Number formats for financial statements:
//
//   negatives    -1,234.00 / (1,234.00) / red (1,234.00) / red -1,234.00, zero as a dash
//   scale        show values in thousands, millions, billions, lakhs or crores without
//                changing the numbers. Thousands, millions and billions use Excel's own
//                trailing-comma scaling; lakhs and crores (which Excel can't express)
//                use a [Lakhs] / [Crores] tag that MeeBI reads and the .xlsx export drops.

export type NegativeStyle = 'minus' | 'parens' | 'redParens' | 'redMinus';
export type ScaleUnit = 'units' | 'K' | 'M' | 'B' | 'L' | 'Cr';

export const SCALE_UNITS: { unit: ScaleUnit; label: string; suffix: string; divide: number }[] = [
  { unit: 'units', label: 'Units', suffix: '', divide: 1 },
  { unit: 'K', label: 'Thousands (K)', suffix: 'K', divide: 1e3 },
  { unit: 'M', label: 'Millions (M)', suffix: 'M', divide: 1e6 },
  { unit: 'B', label: 'Billions (B)', suffix: 'B', divide: 1e9 },
  { unit: 'L', label: 'Lakhs (L)', suffix: ' L', divide: 1e5 },
  { unit: 'Cr', label: 'Crores (Cr)', suffix: ' Cr', divide: 1e7 },
];

export const NEGATIVE_STYLES: { style: NegativeStyle; label: string }[] = [
  { style: 'minus', label: '-1,234.00' },
  { style: 'parens', label: '(1,234.00)' },
  { style: 'redParens', label: '(1,234.00) in red' },
  { style: 'redMinus', label: '-1,234.00 in red' },
];

/** Split a format code on section semicolons (outside quotes and brackets). */
export function sections(fmt: string): string[] {
  const out: string[] = [];
  let cur = '', inQ = false, inB = false;
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i];
    if (ch === '\\' && i + 1 < fmt.length) { cur += ch + fmt[++i]; continue; }
    if (ch === '"') inQ = !inQ;
    else if (!inQ && ch === '[') inB = true;
    else if (!inQ && ch === ']') inB = false;
    if (ch === ';' && !inQ && !inB) { out.push(cur); cur = ''; continue; }
    cur += ch;
  }
  out.push(cur);
  return out;
}

const SCALE_TAG = /^\[(Lakhs|Crores)\]/i;

/** The lakh/crore tag at the start of a format, if any: divide by this before formatting. */
export function scaleTag(fmt: string): { divide: number; rest: string } | null {
  const m = SCALE_TAG.exec(fmt);
  if (!m) return null;
  return { divide: /^l/i.test(m[1]) ? 1e5 : 1e7, rest: fmt.slice(m[0].length) };
}

/** Which scale a format shows values in. */
export function scaleOf(fmt?: string): ScaleUnit {
  if (!fmt) return 'units';
  const tag = SCALE_TAG.exec(fmt);
  if (tag) return /^l/i.test(tag[1]) ? 'L' : 'Cr';
  const first = sections(fmt)[0];
  const m = /[0#?](,+)(?=[^0#?]*$)/.exec(stripQuoted(first));
  const n = m ? m[1].length : 0;
  return n === 1 ? 'K' : n === 2 ? 'M' : n >= 3 ? 'B' : 'units';
}

const stripQuoted = (s: string) => s.replace(/"[^"]*"/g, m => ' '.repeat(m.length));

/** Index just after the last digit placeholder of a section (outside quotes and brackets). */
function lastDigitEnd(sec: string): number {
  let inQ = false, inB = false, end = -1;
  for (let i = 0; i < sec.length; i++) {
    const ch = sec[i];
    if (ch === '\\' || ch === '_' || ch === '*') { i++; continue; }
    if (ch === '"') { inQ = !inQ; continue; }
    if (inQ) continue;
    if (ch === '[') { inB = true; continue; }
    if (ch === ']') { inB = false; continue; }
    if (!inB && /[0#?]/.test(ch)) end = i + 1;
  }
  return end;
}

/** Remove any scaling from one section: trailing commas and the unit suffix that follows them. */
function unscaleSection(sec: string): string {
  const end = lastDigitEnd(sec);
  if (end < 0) return sec;
  let tail = sec.slice(end);
  tail = tail.replace(/^,+/, '').replace(/^"\s?(K|M|B|L|Cr|Mn|Bn)"/, '');
  return sec.slice(0, end) + tail;
}

/** Change a format so values show in another unit; the stored numbers stay the same. */
export function scaleFormat(fmt: string | undefined, unit: ScaleUnit): string {
  let f = !fmt || fmt === 'General' ? '#,##0.00' : fmt;
  f = f.replace(SCALE_TAG, '');
  const info = SCALE_UNITS.find(u => u.unit === unit)!;
  const secs = sections(f).map((sec, i) => {
    let s = unscaleSection(sec);
    if (unit === 'units' || (i === 3)) return s;      // the 4th section is for text
    const end = lastDigitEnd(s);
    if (end < 0) return s;
    const commas = unit === 'K' ? ',' : unit === 'M' ? ',,' : unit === 'B' ? ',,,' : '';
    s = s.slice(0, end) + commas + `"${info.suffix}"` + s.slice(end);
    return s;
  });
  const out = secs.join(';');
  return unit === 'L' ? '[Lakhs]' + out : unit === 'Cr' ? '[Crores]' + out : out;
}

/** The positive section of a format, without colours or conditions. */
function positiveOf(fmt?: string): string {
  const f = !fmt || fmt === 'General' ? '#,##0.00' : fmt;
  const tag = SCALE_TAG.exec(f)?.[0] ?? '';
  const first = sections(f.replace(SCALE_TAG, ''))[0].replace(/\[(red|blue|green|black|white|magenta|cyan|yellow|color\s*\d+)\]/gi, '');
  return tag + first;
}

/** Build a format with the chosen way of showing negatives (and zero as a dash when asked). */
export function negativeFormat(fmt: string | undefined, style: NegativeStyle, zeroDash = false): string {
  const pos0 = positiveOf(fmt);
  const tag = SCALE_TAG.exec(pos0)?.[0] ?? '';
  const pos = pos0.slice(tag.length);
  // keep the column of figures lined up when negatives get brackets
  const paren = style === 'parens' || style === 'redParens';
  const posAligned = paren && !/_\)/.test(pos) ? pos + '_)' : pos;
  const neg = style === 'parens' ? `(${pos})` : style === 'redParens' ? `[Red](${pos})` : style === 'redMinus' ? `[Red]-${pos}` : `-${pos}`;
  const zero = zeroDash ? (paren ? '"-"_)' : '"-"') : posAligned;
  const old = fmt ? sections(fmt.replace(SCALE_TAG, '')) : [];
  const text = old.length === 4 ? ';' + old[3] : '';
  return tag + `${posAligned};${neg};${zero}${text}`;
}

/** Accounting-style format: figures lined up, negatives in brackets, zero as a dash. */
export function accountingFormat(decimals = 2, symbol = ''): string {
  const dec = decimals > 0 ? '.' + '0'.repeat(decimals) : '';
  const sym = symbol ? `"${symbol}"` : '';
  return `_(${sym}* #,##0${dec}_);_(${sym}* (#,##0${dec});_(${sym}* "-"${'?'.repeat(decimals)}_);_(@_)`;
}

/** A format that Excel can open: lakh/crore tags (and their suffix) are dropped. */
export function excelSafeFormat(fmt: string): string {
  if (!SCALE_TAG.test(fmt)) return fmt;
  return sections(fmt.replace(SCALE_TAG, '')).map(s => s.replace(/"\s?(L|Cr)"/, '')).join(';');
}
