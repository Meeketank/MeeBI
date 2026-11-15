// Reading what Excel (and Google Sheets) put on the clipboard as HTML. The plain-text copy loses
// things the HTML keeps: a cell marked as text (x:str) such as 00123 or 1-2, the exact number
// behind a formatted one (x:num="1234.5" shown as "1,234.50"), the number format
// (mso-number-format), and bold, italics, colours and fills.

import type { CellStyle, HAlign, Raw } from './types';

export interface HtmlCell {
  /** a value the HTML pins down (text marked as text, an exact number, TRUE/FALSE) */
  value?: Raw;
  /** otherwise the text as shown, read the way typing it would be */
  text: string;
  style?: CellStyle;
  span?: number;
}

/** True when the HTML came from a spreadsheet (worth reading instead of the plain text). */
export function isSpreadsheetHtml(html: string): boolean {
  return /urn:schemas-microsoft-com:office:excel|\bx:(str|num)\b|google-sheets-html-origin|data-sheets-value/i.test(html) && /<table/i.test(html);
}

const ENT: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ' };
function decode(s: string): string {
  return s.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (m, e: string) => {
    if (e[0] === '#') { const n = e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10); return Number.isFinite(n) ? String.fromCodePoint(n) : m; }
    return ENT[e.toLowerCase()] ?? m;
  });
}

function attrs(tag: string): Map<string, string | true> {
  const out = new Map<string, string | true>();
  const re = /([\w:-]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+)))?/g;
  let m: RegExpExecArray | null;
  re.lastIndex = tag.indexOf(' ') < 0 ? tag.length : tag.indexOf(' ');
  while ((m = re.exec(tag))) out.set(m[1].toLowerCase(), m[2] ?? m[3] ?? m[4] ?? true);
  return out;
}

function cssProps(css: string): Map<string, string> {
  const out = new Map<string, string>();
  for (const part of css.split(';')) {
    const i = part.indexOf(':'); if (i < 0) continue;
    out.set(part.slice(0, i).trim().toLowerCase(), part.slice(i + 1).trim());
  }
  return out;
}

/** "\0022\#\,\#\#0\.00\0022" (CSS escapes) → "#,##0.00" style format code */
function unescapeCss(v: string): string {
  let s = v.trim();
  if ((s.startsWith('"') && s.endsWith('"')) || (s.startsWith("'") && s.endsWith("'"))) s = s.slice(1, -1);
  return s.replace(/\\([0-9a-f]{1,6})\s?|\\(.)/gi, (_m, hex: string | undefined, ch: string | undefined) => (hex ? String.fromCodePoint(parseInt(hex, 16)) : ch!));
}

function colorOf(v: string | undefined): string | undefined {
  if (!v) return undefined;
  const t = v.trim().toLowerCase();
  if (/^#[0-9a-f]{6}$/.test(t)) return t;
  if (/^#[0-9a-f]{3}$/.test(t)) return '#' + t.slice(1).split('').map(c => c + c).join('');
  const m = /^rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/.exec(t);
  if (m) return '#' + [m[1], m[2], m[3]].map(x => Number(x).toString(16).padStart(2, '0')).join('');
  const named: Record<string, string> = { red: '#ff0000', blue: '#0000ff', green: '#008000', yellow: '#ffff00', black: '#000000', white: '#ffffff', gray: '#808080', grey: '#808080', orange: '#ffa500' };
  return named[t];
}

function styleFrom(p: Map<string, string>): CellStyle | undefined {
  const st: CellStyle = {};
  const fw = p.get('font-weight'); if (fw && (fw === 'bold' || Number(fw) >= 600)) st.b = true;
  if (p.get('font-style') === 'italic') st.i = true;
  const td = p.get('text-decoration') ?? p.get('text-underline-style'); if (td && /underline|single/.test(td)) st.u = true;
  if (td && /line-through/.test(td)) st.s = true;
  const fc = colorOf(p.get('color')); if (fc && fc !== '#000000') st.fc = fc;
  const bgRaw = p.get('background') ?? p.get('background-color');
  const bg = colorOf(bgRaw?.split(/\s+/)[0]); if (bg && bg !== '#ffffff') st.bg = bg;
  const nf = p.get('mso-number-format');
  if (nf) { const code = unescapeCss(nf); if (code && code !== 'General') st.nf = code === 'Standard' ? '#,##0.00' : code === 'Percent' ? '0.00%' : code; }
  const ta = p.get('text-align'); if (ta === 'left' || ta === 'center' || ta === 'right') st.ha = ta as HAlign;
  return Object.keys(st).length ? st : undefined;
}

/** The cells of the first table in clipboard HTML, row by row; null when there is no table. */
export function parseClipboardHtml(html: string): HtmlCell[][] | null {
  const table = /<table[\s\S]*?<\/table>/i.exec(html)?.[0];
  if (!table) return null;
  // class styles from the <style> block (Excel writes .xl65 { mso-number-format:"\@"; font-weight:700 })
  const classes = new Map<string, Map<string, string>>();
  for (const block of html.match(/<style[^>]*>[\s\S]*?<\/style>/gi) ?? []) {
    const css = block.replace(/<\/?style[^>]*>|<!--|-->/gi, '');
    for (const m of css.matchAll(/([^{}]+)\{([^}]*)\}/g)) for (const sel of m[1].split(',')) {
      const k = /\.([\w-]+)\s*$/.exec(sel.trim())?.[1] ?? /^(td|th)$/i.exec(sel.trim())?.[1]?.toLowerCase();
      if (k) classes.set(k, new Map([...(classes.get(k) ?? []), ...cssProps(m[2])]));
    }
  }
  const rows: HtmlCell[][] = [];
  const pending: { col: number; left: number; cell: HtmlCell }[] = []; // cells spanning rows
  for (const tr of table.matchAll(/<tr\b[^>]*>([\s\S]*?)(?=<tr\b|<\/table>|<\/tbody>|<\/thead>)/gi)) {
    const row: HtmlCell[] = [];
    const cellRe = /<(td|th)\b([^>]*)>([\s\S]*?)(?:<\/\1>|(?=<t[dh]\b)|$)/gi;
    for (const m of tr[1].matchAll(cellRe)) {
      while (pending.some(p => p.col === row.length && p.left > 0)) { const p = pending.find(q => q.col === row.length && q.left > 0)!; p.left--; row.push({ text: '' }); }
      const a = attrs('<' + m[1] + m[2]);
      const props = new Map<string, string>([...(classes.get(m[1].toLowerCase()) ?? [])]);
      const cls = a.get('class'); if (typeof cls === 'string') for (const c of cls.split(/\s+/)) for (const [k, v] of classes.get(c) ?? []) props.set(k, v);
      const inline = a.get('style'); if (typeof inline === 'string') for (const [k, v] of cssProps(decode(inline))) props.set(k, v);
      // bold/italic tags inside the cell
      const inner = m[3];
      if (/<(b|strong)\b/i.test(inner) && !props.has('font-weight')) props.set('font-weight', 'bold');
      if (/<(i|em)\b/i.test(inner) && !props.has('font-style')) props.set('font-style', 'italic');
      for (const fm of inner.matchAll(/<font\b([^>]*)>/gi)) { const fa = attrs('<font' + fm[1]); const col = fa.get('color'); if (typeof col === 'string' && !props.has('color')) props.set('color', col); }
      // line breaks in the HTML source are only wrapping; a <br> is a line break in the cell
      const text = decode(inner.replace(/\s*\r?\n\s*/g, ' ').replace(/<br\b[^>]*>/gi, '\n').replace(/<[^>]+>/g, '')).replace(/^[ \t]+|[ \t]+$/g, '').replace(/\u00a0/g, ' ');
      const cell: HtmlCell = { text, style: styleFrom(props) };
      const num = a.get('x:num'), gs = a.get('data-sheets-value');
      if (a.has('x:str')) cell.value = text === '' ? null : text;
      else if (typeof num === 'string' && num !== '' && Number.isFinite(Number(num))) cell.value = Number(num);
      else if (a.has('x:bool')) cell.value = /true/i.test(text);
      else if (typeof gs === 'string') {
        // Google Sheets: {"1":2,"2":"00123"} text, {"1":3,"3":1234.5} number, {"1":4,"4":1} true/false
        try { const j = JSON.parse(decode(gs)); if (j['1'] === 2 && typeof j['2'] === 'string') cell.value = j['2']; else if (j['1'] === 3 && typeof j['3'] === 'number') cell.value = j['3']; else if (j['1'] === 4) cell.value = !!j['4']; } catch { /* plain text */ }
      }
      const cs = Number(a.get('colspan')) || 1, rs = Number(a.get('rowspan')) || 1;
      row.push(cell);
      for (let k = 1; k < cs; k++) row.push({ text: '' });
      if (rs > 1) for (let k = 0; k < cs; k++) pending.push({ col: row.length - cs + k, left: rs - 1, cell });
    }
    while (pending.some(p => p.col === row.length && p.left > 0)) { const p = pending.find(q => q.col === row.length && q.left > 0)!; p.left--; row.push({ text: '' }); }
    rows.push(row);
  }
  return rows.length ? rows : null;
}
