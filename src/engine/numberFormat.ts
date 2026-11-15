// A number-format renderer for the parts of Excel's format codes that SheetJS SSF gets wrong:
// zero padding with a symbol in front ("£000.00"), any currency symbol as plain text ("¥#.00"),
// "0,0" grouping, "#,." scaling, several "%" signs, "?" padding with text around it, and
// digits mixed with text ("000-00-0000"). Dates, exponents, fractions and [conditions] are left
// to SSF; formatNumberCode returns undefined for those.

type Tok =
  | { k: 'd'; c: '0' | '#' | '?' } // digit placeholder
  | { k: '.' } | { k: ',' } | { k: '%' }
  | { k: 'lit'; s: string };

interface Parsed { toks: Tok[]; ok: boolean }

const parsedCache = new Map<string, Parsed>();

function parse(sec: string): Parsed {
  let p = parsedCache.get(sec);
  if (p) return p;
  const toks: Tok[] = [];
  let ok = true;
  for (let i = 0; i < sec.length; i++) {
    const ch = sec[i];
    if (ch === '"') { const j = sec.indexOf('"', i + 1); const end = j < 0 ? sec.length : j; toks.push({ k: 'lit', s: sec.slice(i + 1, end) }); i = end; continue; }
    if (ch === '\\') { if (i + 1 < sec.length) toks.push({ k: 'lit', s: sec[++i] }); continue; }
    if (ch === '_') { i++; toks.push({ k: 'lit', s: ' ' }); continue; } // space as wide as the next character
    if (ch === '*') { i++; continue; } // repeat-to-fill: nothing to repeat in plain text
    if (ch === '[') {
      const j = sec.indexOf(']', i); if (j < 0) { ok = false; break; }
      const body = sec.slice(i + 1, j);
      if (body.startsWith('$')) { const sym = body.slice(1).split('-')[0]; if (sym) toks.push({ k: 'lit', s: sym }); }
      else if (/^[<>=]/.test(body) || /^(h|m|s)+$/i.test(body)) ok = false; // conditions and elapsed time: leave to SSF
      // colours and other tags show nothing
      i = j; continue;
    }
    if (ch === '0' || ch === '#' || ch === '?') { toks.push({ k: 'd', c: ch }); continue; }
    if (ch === '.') { toks.push({ k: '.' }); continue; }
    if (ch === ',') { toks.push({ k: ',' }); continue; }
    if (ch === '%') { toks.push({ k: '%' }); continue; }
    if (ch === 'E' || ch === 'e' || ch === '/' || ch === '@') { ok = false; break; }
    // letters that are date/time codes (or General) mean this is not a plain number format
    if (/[dmyhsbgDMYHSBG]/.test(ch)) { ok = false; break; }
    toks.push({ k: 'lit', s: ch });
  }
  p = { toks, ok: ok && toks.some(t => t.k === 'd') };
  if (parsedCache.size > 1000) parsedCache.clear();
  parsedCache.set(sec, p);
  return p;
}

function render(p: Parsed, v: number, sign: boolean): string {
  const toks = p.toks;
  const dot = toks.findIndex(t => t.k === '.');
  const intEnd = dot < 0 ? toks.length : dot;
  const intIdx: number[] = [], decIdx: number[] = [];
  toks.forEach((t, i) => { if (t.k === 'd') (i < intEnd ? intIdx : decIdx).push(i); });
  // commas: between integer digit placeholders they group; after the last one they divide by 1000
  let group = false, scale = 0;
  const firstInt = intIdx[0] ?? intEnd, lastInt = intIdx[intIdx.length - 1] ?? -1;
  const lastDigit = Math.max(lastInt, decIdx[decIdx.length - 1] ?? -1);
  toks.forEach((t, i) => {
    if (t.k !== ',') return;
    if (i > firstInt && i < lastInt) group = true;
    else if (i > (intIdx.length ? lastInt : -1) && i < intEnd && intIdx.length) scale++;
    else if (i > lastDigit && lastDigit >= 0 && i > intEnd) scale++;
  });
  const pct = toks.filter(t => t.k === '%').length;
  let x = Math.abs(v) * Math.pow(100, pct) / Math.pow(1000, scale);
  const nd = decIdx.length;
  // round half away from zero on the decimal digits as shown (1.005 → 1.01), not on binary floats
  const p15 = Number(x.toPrecision(15));
  const r = nd ? Number(Math.round(Number(p15 + 'e' + nd)) + 'e-' + nd) : Math.round(p15);
  let fixed = r.toFixed(Math.min(nd, 20));
  if (/e/.test(fixed)) fixed = BigInt(Math.round(r)).toString();
  let [iStr, dStr = ''] = fixed.split('.');
  if (iStr === '0') iStr = '';
  x = Number(fixed);
  // integer digits right to left over the placeholders; extra digits go to the leftmost one
  const out: string[] = toks.map((t, i) => (t.k === 'lit' ? t.s : t.k === '%' ? '%' : t.k === ',' && i < firstInt ? ',' : ''));
  if (dot >= 0) out[dot] = '.';
  if (group || intIdx.length) {
    const cells: string[] = []; // one entry per integer placeholder, left to right
    const digits = iStr.split('');
    for (let k = intIdx.length - 1; k >= 0; k--) {
      const c = (toks[intIdx[k]] as { c: string }).c;
      const d = digits.length ? digits.pop()! : c === '0' ? '0' : c === '?' ? ' ' : '';
      cells.unshift(d);
    }
    if (digits.length) cells[0] = digits.join('') + (cells[0] ?? '');
    if (group) {
      // regroup the whole integer as one run of characters, then put it at the first placeholder
      const run = cells.join('');
      const chars = run.split('');
      let res = '';
      let count = 0;
      for (let k = chars.length - 1; k >= 0; k--) {
        res = chars[k] + res;
        count++;
        if (count % 3 === 0 && k > 0) res = (chars[k - 1] === ' ' ? ' ' : ',') + res;
      }
      intIdx.forEach((ti, k) => { out[ti] = k === 0 ? res : ''; });
      toks.forEach((t, i) => { if (t.k === ',' && i > firstInt && i < lastInt) out[i] = ''; });
    } else intIdx.forEach((ti, k) => { out[ti] = cells[k]; });
  }
  // decimals left to right; zeros at the end under "#" vanish and under "?" become spaces
  const dd = dStr.padEnd(nd, '0').split('');
  let keep = nd;
  while (keep > 0 && dd[keep - 1] === '0' && (toks[decIdx[keep - 1]] as { c: string }).c !== '0') keep--;
  decIdx.forEach((ti, k) => { out[ti] = k < keep ? dd[k] : (toks[ti] as { c: string }).c === '?' ? ' ' : ''; });
  const s = out.join('');
  return (sign && v < 0 && x !== 0 ? '-' : '') + s;
}

export function splitFormatSections(fmt: string): string[] {
  const out: string[] = [];
  let cur = '', inQ = false;
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i];
    if (ch === '"') inQ = !inQ;
    if (!inQ && ch === '\\' && i + 1 < fmt.length) { cur += ch + fmt[++i]; continue; }
    if (!inQ && ch === ';') { out.push(cur); cur = ''; continue; }
    cur += ch;
  }
  out.push(cur);
  return out;
}

/** The number shown with a plain number format, or undefined when SSF should handle the code. */
export function formatNumberCode(fmt: string, v: number): string | undefined {
  const secs = splitFormatSections(fmt);
  let sec = secs[0], sign = true;
  if (v < 0 && secs.length > 1) { sec = secs[1]; sign = false; }
  else if (v === 0 && secs.length > 2) sec = secs[2];
  const p = parse(sec);
  if (!p.ok) {
    // a section of only text (like "zero" or "-") shows as written
    if (!/[0#?EeDdMmYyHhSs/@]|\[[<>=]/.test(sec.replace(/"[^"]*"|\\./g, ''))) return sec.replace(/"([^"]*)"|\\(.)/g, '$1$2').replace(/_./g, ' ').replace(/\*./g, '').replace(/\[[^\]]*\]/g, '');
    return undefined;
  }
  return render(p, v, sign);
}
