// Reading the text layer of a PDF, with no PDF library: every object is found
// by scanning the file, streams are unpacked (Flate through fflate, ASCII hex
// and ASCII85 by hand), and each page's content stream is played through a
// small text-only interpreter that tracks the text and graphics matrices. The
// result is a list of positioned text pieces; engine/pdfTables.ts groups them
// into rows and columns.
//
// What this does not do: scanned pages (pictures of text, no text layer), encrypted
// files, LZW or JBIG2 streams, and fonts that map codes to glyphs with no Unicode
// table (their text can come out as stand-in characters). Glyph widths come from the
// font's /Widths when it has them, otherwise an average width is assumed.

import { unzlibSync, inflateSync } from 'fflate';
import { HELV } from './textPdf';

/** `run` numbers each text-showing operation: pieces of one run split by a wide kerning gap share it. */
export interface PdfTextItem { str: string; x: number; y: number; w: number; size: number; page: number; run: number }
export interface PdfText { items: PdfTextItem[]; pages: number; notes: string[] }

// ── values and tokens ─────────────────────────────────────────────────────

type PdfVal = number | boolean | null | PdfName | PdfStr | PdfRef | PdfVal[] | PdfDict | PdfOp;
interface PdfName { name: string }
interface PdfStr { str: string }          // bytes as a binary string (one char per byte)
interface PdfRef { ref: number }
interface PdfOp { op: string }
interface PdfDict { dict: Record<string, PdfVal> }

const isName = (v: PdfVal | undefined): v is PdfName => !!v && typeof v === 'object' && 'name' in v;
const isStr = (v: PdfVal | undefined): v is PdfStr => !!v && typeof v === 'object' && 'str' in v;
const isRef = (v: PdfVal | undefined): v is PdfRef => !!v && typeof v === 'object' && 'ref' in v;
const isDict = (v: PdfVal | undefined): v is PdfDict => !!v && typeof v === 'object' && 'dict' in v;
const isOp = (v: PdfVal | undefined): v is PdfOp => !!v && typeof v === 'object' && 'op' in v;

const WS = new Set([0x00, 0x09, 0x0a, 0x0c, 0x0d, 0x20]);
const DELIM = new Set('()<>[]{}/%'.split('').map(c => c.charCodeAt(0)));

/** A tokenizer over a binary string: numbers, names, strings, brackets, dict markers and bare words. */
class Lexer {
  i = 0;
  constructor(readonly s: string, start = 0) { this.i = start; }
  private skip() {
    const s = this.s;
    while (this.i < s.length) {
      const c = s.charCodeAt(this.i);
      if (WS.has(c)) { this.i++; continue; }
      if (c === 0x25) { while (this.i < s.length && s[this.i] !== '\n' && s[this.i] !== '\r') this.i++; continue; }
      break;
    }
  }
  /** The next token, or null at the end. Brackets and dict markers come back as {op}. */
  next(): PdfVal | undefined {
    this.skip();
    const s = this.s;
    if (this.i >= s.length) return undefined;
    const ch = s[this.i];
    if (ch === '[' || ch === ']' || ch === '{' || ch === '}') { this.i++; return { op: ch }; }
    if (ch === '<' && s[this.i + 1] === '<') { this.i += 2; return { op: '<<' }; }
    if (ch === '>' && s[this.i + 1] === '>') { this.i += 2; return { op: '>>' }; }
    if (ch === '<') {
      const end = s.indexOf('>', this.i);
      const hex = s.slice(this.i + 1, end < 0 ? s.length : end).replace(/[^0-9a-fA-F]/g, '');
      this.i = end < 0 ? s.length : end + 1;
      return { str: hexToBinary(hex) };
    }
    if (ch === '(') return { str: this.literal() };
    if (ch === '/') {
      let j = this.i + 1;
      while (j < s.length && !WS.has(s.charCodeAt(j)) && !DELIM.has(s.charCodeAt(j))) j++;
      const raw = s.slice(this.i + 1, j);
      this.i = j;
      return { name: raw.replace(/#([0-9a-fA-F]{2})/g, (_, h) => String.fromCharCode(parseInt(h, 16))) };
    }
    if (ch === ')' || ch === '>') { this.i++; return this.next(); }
    let j = this.i;
    while (j < s.length && !WS.has(s.charCodeAt(j)) && !DELIM.has(s.charCodeAt(j))) j++;
    if (j === this.i) j++;
    const word = s.slice(this.i, j);
    this.i = j;
    if (/^[+-]?(\d+\.?\d*|\.\d+)$/.test(word)) return parseFloat(word);
    if (word === 'true') return true;
    if (word === 'false') return false;
    if (word === 'null') return null;
    return { op: word };
  }
  private literal(): string {
    const s = this.s;
    let depth = 0, out = '';
    this.i++;
    while (this.i < s.length) {
      const ch = s[this.i++];
      if (ch === '\\') {
        const n = s[this.i++];
        if (n === undefined) break;
        if (n === 'n') out += '\n'; else if (n === 'r') out += '\r'; else if (n === 't') out += '\t';
        else if (n === 'b') out += '\b'; else if (n === 'f') out += '\f';
        else if (n === '\r') { if (s[this.i] === '\n') this.i++; }
        else if (n === '\n') { /* line continuation */ }
        else if (n >= '0' && n <= '7') {
          let oct = n;
          while (oct.length < 3 && s[this.i] >= '0' && s[this.i] <= '7') oct += s[this.i++];
          out += String.fromCharCode(parseInt(oct, 8) & 0xff);
        } else out += n;
      } else if (ch === '(') { depth++; out += ch; }
      else if (ch === ')') { if (depth === 0) break; depth--; out += ch; }
      else out += ch;
    }
    return out;
  }
  /** One complete value: arrays and dicts are read whole, `n g R` becomes a reference. */
  value(): PdfVal | undefined {
    const t = this.next();
    if (t === undefined) return undefined;
    if (isOp(t)) {
      if (t.op === '[') {
        const arr: PdfVal[] = [];
        for (;;) {
          const save = this.i;
          const n = this.next();
          if (n === undefined || (isOp(n) && n.op === ']')) break;
          this.i = save;
          const v = this.value();
          if (v === undefined) break;
          arr.push(v);
        }
        return foldRefs(arr);
      }
      if (t.op === '<<') {
        const dict: Record<string, PdfVal> = {};
        for (;;) {
          const k = this.next();
          if (k === undefined || (isOp(k) && k.op === '>>')) break;
          if (!isName(k)) continue;
          const save = this.i;
          const v = this.value();
          if (v === undefined) break;
          if (isOp(v) && v.op === '>>') { this.i = save; continue; }
          // a reference: "12 0 R"
          if (typeof v === 'number') {
            const save2 = this.i;
            const g = this.next(), r = this.next();
            if (typeof g === 'number' && isOp(r) && r.op === 'R') { dict[k.name] = { ref: v }; continue; }
            this.i = save2;
          }
          dict[k.name] = v;
        }
        return { dict };
      }
    }
    return t;
  }
}

/** Arrays read value by value hold "12 0 R" as 12, 0, {op:R}: fold those into references. */
function foldRefs(arr: PdfVal[]): PdfVal[] {
  const out: PdfVal[] = [];
  for (let i = 0; i < arr.length; i++) {
    const a = arr[i], b = arr[i + 1], c = arr[i + 2];
    if (typeof a === 'number' && typeof b === 'number' && isOp(c) && c.op === 'R') { out.push({ ref: a }); i += 2; }
    else out.push(a);
  }
  return out;
}

function hexToBinary(hex: string): string {
  if (hex.length % 2) hex += '0';
  let out = '';
  for (let i = 0; i < hex.length; i += 2) out += String.fromCharCode(parseInt(hex.slice(i, i + 2), 16));
  return out;
}

function bytesToBinary(b: Uint8Array): string {
  let out = '';
  for (let i = 0; i < b.length; i += 0x8000) out += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000) as unknown as number[]);
  return out;
}

function binaryToBytes(s: string): Uint8Array {
  const out = new Uint8Array(s.length);
  for (let i = 0; i < s.length; i++) out[i] = s.charCodeAt(i) & 0xff;
  return out;
}

// ── objects and streams ───────────────────────────────────────────────────

interface PdfObj { value: PdfVal; stream?: string }

export class PdfFile {
  readonly objects = new Map<number, PdfObj>();
  readonly notes: string[] = [];
  trailer: Record<string, PdfVal> = {};
  private decoded = new Map<number, string | null>();

  constructor(bytes: Uint8Array) {
    const s = bytesToBinary(bytes);
    if (!s.slice(0, 1024).includes('%PDF')) throw new Error('This file is not a PDF.');
    this.scan(s);
    this.unpackObjectStreams();
    if (this.trailer.Encrypt !== undefined) throw new Error('This PDF is encrypted (password-protected or copy-protected). Save an unprotected copy and try again.');
  }

  private scan(s: string) {
    const re = /(\d+)\s+(\d+)\s+obj\b/g;
    let m: RegExpExecArray | null;
    while ((m = re.exec(s))) {
      const num = +m[1];
      const lx = new Lexer(s, m.index + m[0].length);
      const value = lx.value();
      if (value === undefined) continue;
      let after = lx.i;
      let stream: string | undefined;
      const look = s.slice(after, after + 20);
      const sm = /^\s*stream(\r\n|\n|\r)/.exec(look);
      if (sm && isDict(value)) {
        const start = after + sm[0].length;
        const len = value.dict.Length;
        let end = -1;
        if (typeof len === 'number' && /^\s*endstream/.test(s.slice(start + len, start + len + 30))) end = start + len;
        if (end < 0) {
          end = s.indexOf('endstream', start);
          if (end < 0) end = s.length;
          // the data ends before the end-of-line in front of "endstream"
          if (s[end - 1] === '\n') end--;
          if (s[end - 1] === '\r') end--;
        }
        stream = s.slice(start, end);
        after = end;
        re.lastIndex = Math.max(re.lastIndex, end);
      }
      if (isDict(value) && isName(value.dict.Type) && value.dict.Type.name === 'XRef') this.mergeTrailer(value.dict);
      this.objects.set(num, { value, stream });
    }
    // classic trailers (the last one written wins)
    const tr = /trailer\s*<</g;
    while ((m = tr.exec(s))) {
      const v = new Lexer(s, m.index + 7).value();
      if (isDict(v)) this.mergeTrailer(v.dict);
    }
  }

  private mergeTrailer(d: Record<string, PdfVal>) {
    for (const k of ['Root', 'Encrypt', 'Info']) if (d[k] !== undefined) this.trailer[k] = d[k];
  }

  private unpackObjectStreams() {
    for (const [num, o] of [...this.objects]) {
      if (!isDict(o.value) || !isName(o.value.dict.Type) || o.value.dict.Type.name !== 'ObjStm') continue;
      const data = this.streamOf(num);
      if (data === null) continue;
      const n = this.num(o.value.dict.N), first = this.num(o.value.dict.First);
      const head = new Lexer(data.slice(0, first));
      const pairs: [number, number][] = [];
      for (let i = 0; i < n; i++) {
        const a = head.next(), b = head.next();
        if (typeof a !== 'number' || typeof b !== 'number') break;
        pairs.push([a, b]);
      }
      pairs.forEach(([objNum, off], i) => {
        const end = i + 1 < pairs.length ? first + pairs[i + 1][1] : data.length;
        const v = new Lexer(data.slice(first + off, end)).value();
        if (v !== undefined && !this.objects.get(objNum)?.stream) this.objects.set(objNum, { value: v });
      });
    }
  }

  num(v: PdfVal | undefined): number { const x = this.get(v); return typeof x === 'number' ? x : 0; }

  /** A value with references followed. */
  get(v: PdfVal | undefined, depth = 0): PdfVal | undefined {
    if (isRef(v) && depth < 32) return this.get(this.objects.get(v.ref)?.value, depth + 1);
    return v;
  }
  dict(v: PdfVal | undefined): Record<string, PdfVal> | null { const x = this.get(v); return isDict(x) ? x.dict : null; }

  /** The decoded bytes of a stream object (as a binary string), or null when its filter isn't supported. */
  streamOf(num: number): string | null {
    if (this.decoded.has(num)) return this.decoded.get(num)!;
    const o = this.objects.get(num);
    let out: string | null = null;
    if (o?.stream !== undefined && isDict(o.value)) {
      const f = this.get(o.value.dict.Filter);
      const filters = (Array.isArray(f) ? f : f === undefined ? [] : [f]).map(x => (isName(this.get(x)) ? (this.get(x) as PdfName).name : ''));
      out = o.stream;
      for (const name of filters) {
        out = decodeFilter(name, out);
        if (out === null) { this.note(`Some content uses ${name}, which MeeBI can't unpack, so its text was skipped.`); break; }
      }
    }
    this.decoded.set(num, out);
    return out;
  }

  note(s: string) { if (!this.notes.includes(s)) this.notes.push(s); }

  /** Pages in reading order, each with the resources it inherits. */
  pages(): { dict: Record<string, PdfVal>; resources: Record<string, PdfVal> | null }[] {
    const out: { dict: Record<string, PdfVal>; resources: Record<string, PdfVal> | null }[] = [];
    const seen = new Set<number>();
    const walk = (v: PdfVal | undefined, inherited: Record<string, PdfVal> | null, depth: number) => {
      if (depth > 64) return;
      if (isRef(v)) { if (seen.has(v.ref)) return; seen.add(v.ref); }
      const d = this.dict(v);
      if (!d) return;
      const res = this.dict(d.Resources) ?? inherited;
      const type = isName(d.Type) ? d.Type.name : '';
      const kids = this.get(d.Kids);
      if (type === 'Pages' || Array.isArray(kids)) { if (Array.isArray(kids)) for (const k of kids) walk(k, res, depth + 1); }
      else out.push({ dict: d, resources: res });
    };
    const root = this.dict(this.trailer.Root);
    if (root) walk(root.Pages, null, 0);
    if (!out.length) {
      // no usable page tree: every page object, in object order
      for (const [, o] of [...this.objects].sort((a, b) => a[0] - b[0])) {
        if (isDict(o.value) && isName(o.value.dict.Type) && o.value.dict.Type.name === 'Page') out.push({ dict: o.value.dict, resources: this.dict(o.value.dict.Resources) });
      }
    }
    return out;
  }

  /** The decoded content of a /Contents entry (one stream or an array of them). */
  contents(v: PdfVal | undefined): string {
    const parts: string[] = [];
    const list = isRef(v) && Array.isArray(this.get(v)) ? this.get(v) as PdfVal[] : Array.isArray(v) ? v : [v];
    for (const x of list) if (isRef(x)) { const s = this.streamOf(x.ref); if (s !== null) parts.push(s); }
    return parts.join('\n');
  }
}

function decodeFilter(name: string, data: string): string | null {
  switch (name) {
    case 'FlateDecode': case 'Fl': {
      const b = binaryToBytes(data);
      try { return bytesToBinary(unzlibSync(b)); } catch { /* not zlib-wrapped */ }
      try { return bytesToBinary(inflateSync(b)); } catch { return null; }
    }
    case 'ASCIIHexDecode': case 'AHx': return hexToBinary(data.replace(/>.*$/s, '').replace(/[^0-9a-fA-F]/g, ''));
    case 'ASCII85Decode': case 'A85': return ascii85(data);
    default: return null;
  }
}

function ascii85(data: string): string {
  const s = data.replace(/^<~/, '').replace(/~>.*$/s, '').replace(/\s+/g, '');
  let out = '';
  let group: number[] = [];
  const flush = (n: number) => {
    while (group.length < 5) group.push(84);
    let v = 0;
    for (const g of group) v = v * 85 + g;
    const bytes = [(v >>> 24) & 0xff, (v >>> 16) & 0xff, (v >>> 8) & 0xff, v & 0xff];
    out += String.fromCharCode(...bytes.slice(0, n));
    group = [];
  };
  for (const ch of s) {
    if (ch === 'z' && !group.length) { out += '\0\0\0\0'; continue; }
    const c = ch.charCodeAt(0) - 33;
    if (c < 0 || c > 84) continue;
    group.push(c);
    if (group.length === 5) flush(4);
  }
  if (group.length) flush(group.length - 1);
  return out;
}

// ── fonts ─────────────────────────────────────────────────────────────────

interface Font {
  /** bytes per character code */
  bytes: number;
  toUnicode: Map<number, string> | null;
  /** simple fonts: code → glyph name from /Differences */
  differences: Map<number, string> | null;
  widths: Map<number, number>;
  defaultWidth: number;
}

/** Glyph names that are not the character itself (letters and digits mostly are). */
const GLYPHS: Record<string, string> = {
  space: ' ', exclam: '!', quotedbl: '"', numbersign: '#', dollar: '$', percent: '%', ampersand: '&', quotesingle: "'", quoteright: '’', quoteleft: '‘',
  parenleft: '(', parenright: ')', asterisk: '*', plus: '+', comma: ',', hyphen: '-', minus: '-', period: '.', slash: '/', colon: ':', semicolon: ';',
  less: '<', equal: '=', greater: '>', question: '?', at: '@', bracketleft: '[', backslash: '\\', bracketright: ']', asciicircum: '^', underscore: '_',
  grave: '`', braceleft: '{', bar: '|', braceright: '}', asciitilde: '~', zero: '0', one: '1', two: '2', three: '3', four: '4', five: '5', six: '6',
  seven: '7', eight: '8', nine: '9', endash: '\u2013', emdash: '\u2014', bullet: '•', quotedblleft: '“', quotedblright: '”', ellipsis: '…',
  Euro: '€', sterling: '£', yen: '¥', degree: '°', copyright: '©', registered: '®', fi: 'fi', fl: 'fl', ff: 'ff', ffi: 'ffi', ffl: 'ffl',
  nbspace: ' ', periodcentered: '·', multiply: '×', divide: '÷', percentmille: '‰',
};

function glyphChar(name: string): string | null {
  if (name.length === 1) return name;
  if (GLYPHS[name]) return GLYPHS[name];
  const uni = /^uni([0-9A-Fa-f]{4,6})$/.exec(name) ?? /^u([0-9A-Fa-f]{4,6})$/.exec(name);
  if (uni) return String.fromCodePoint(parseInt(uni[1], 16));
  return null;
}

/** WinAnsi codes 128 to 159 that differ from Latin-1. */
const WIN_ANSI: Record<number, string> = {
  0x80: '€', 0x82: '‚', 0x83: 'ƒ', 0x84: '„', 0x85: '…', 0x86: '†', 0x87: '‡', 0x88: 'ˆ', 0x89: '‰', 0x8a: 'Š',
  0x8b: '‹', 0x8c: 'Œ', 0x8e: 'Ž', 0x91: '‘', 0x92: '’', 0x93: '“', 0x94: '”', 0x95: '•', 0x96: '\u2013', 0x97: '\u2014',
  0x98: '˜', 0x99: '™', 0x9a: 'š', 0x9b: '›', 0x9c: 'œ', 0x9e: 'ž', 0x9f: 'Ÿ',
};

/** A ToUnicode CMap: codes to text, and the code length from its codespace ranges. */
export function parseCMap(s: string): { map: Map<number, string>; bytes: number } {
  const map = new Map<number, string>();
  let bytes = 0;
  const utf16 = (hex: string) => {
    const b = hexToBinary(hex.replace(/\s+/g, ''));
    let out = '';
    for (let i = 0; i + 1 < b.length; i += 2) out += String.fromCharCode((b.charCodeAt(i) << 8) | b.charCodeAt(i + 1));
    if (b.length % 2) out += b[b.length - 1];
    return out;
  };
  for (const m of s.matchAll(/begincodespacerange([\s\S]*?)endcodespacerange/g)) {
    const first = /<([0-9a-fA-F]+)>/.exec(m[1]);
    if (first) bytes = Math.max(bytes, Math.ceil(first[1].length / 2));
  }
  for (const m of s.matchAll(/beginbfchar([\s\S]*?)endbfchar/g)) {
    for (const p of m[1].matchAll(/<([0-9a-fA-F]+)>\s*<([0-9a-fA-F\s]*)>/g)) {
      map.set(parseInt(p[1], 16), utf16(p[2]));
      if (!bytes) bytes = Math.ceil(p[1].length / 2);
    }
  }
  for (const m of s.matchAll(/beginbfrange([\s\S]*?)endbfrange/g)) {
    for (const p of m[1].matchAll(/<([0-9a-fA-F]+)>\s*<([0-9a-fA-F]+)>\s*(<[0-9a-fA-F\s]*>|\[[^\]]*\])/g)) {
      const lo = parseInt(p[1], 16), hi = Math.min(parseInt(p[2], 16), lo + 65535);
      if (!bytes) bytes = Math.ceil(p[1].length / 2);
      if (p[3].startsWith('[')) {
        const list = [...p[3].matchAll(/<([0-9a-fA-F\s]*)>/g)].map(x => utf16(x[1]));
        list.forEach((t, i) => { if (lo + i <= hi) map.set(lo + i, t); });
      } else {
        const base = utf16(p[3].slice(1, -1));
        const last = base.charCodeAt(base.length - 1);
        for (let c = lo; c <= hi; c++) map.set(c, base.slice(0, -1) + String.fromCharCode(last + (c - lo)));
      }
    }
  }
  return { map, bytes: bytes || 1 };
}

function loadFont(pdf: PdfFile, v: PdfVal | undefined): Font {
  const d = pdf.dict(v) ?? {};
  const sub = isName(d.Subtype) ? d.Subtype.name : '';
  const font: Font = { bytes: sub === 'Type0' ? 2 : 1, toUnicode: null, differences: null, widths: new Map(), defaultWidth: sub === 'Type0' ? 1000 : 500 };
  const tu = d.ToUnicode;
  if (isRef(tu)) {
    const s = pdf.streamOf(tu.ref);
    if (s) { const cm = parseCMap(s); font.toUnicode = cm.map; if (sub === 'Type0') font.bytes = cm.bytes; }
  }
  if (sub === 'Type0') {
    const desc = pdf.get(d.DescendantFonts);
    const cid = pdf.dict(Array.isArray(desc) ? desc[0] : undefined);
    if (cid) {
      if (typeof pdf.get(cid.DW) === 'number') font.defaultWidth = pdf.num(cid.DW);
      const w = pdf.get(cid.W);
      if (Array.isArray(w)) {
        for (let i = 0; i < w.length;) {
          const a = pdf.get(w[i]), b = pdf.get(w[i + 1]);
          if (typeof a !== 'number') break;
          if (Array.isArray(b)) { b.forEach((x, k) => font.widths.set(a + k, pdf.num(x))); i += 2; }
          else { const c = pdf.num(w[i + 2]); for (let k = a; k <= (b as number) && k - a < 65536; k++) font.widths.set(k, c); i += 3; }
        }
      }
    }
  } else {
    const first = pdf.num(d.FirstChar);
    const w = pdf.get(d.Widths);
    if (Array.isArray(w)) w.forEach((x, i) => font.widths.set(first + i, pdf.num(x)));
    else {
      // the standard fonts carry no widths: Helvetica's (and roughly Times') are known, Courier is fixed
      const base = isName(d.BaseFont) ? d.BaseFont.name : '';
      if (/courier/i.test(base)) font.defaultWidth = 600;
      else if (/helvetica|arial|times/i.test(base)) HELV.forEach((x, i) => font.widths.set(32 + i, /times/i.test(base) ? x * 0.9 : x));
    }
    const enc = pdf.get(d.Encoding);
    const diffs = isDict(enc) ? pdf.get(enc.dict.Differences) : undefined;
    if (Array.isArray(diffs)) {
      font.differences = new Map();
      let code = 0;
      for (const x of diffs) {
        const y = pdf.get(x);
        if (typeof y === 'number') code = y;
        else if (isName(y)) font.differences.set(code++, y.name);
      }
    }
  }
  return font;
}

function decodeText(font: Font, s: string): { text: string; codes: number[] } {
  const codes: number[] = [];
  let text = '';
  for (let i = 0; i < s.length; i += font.bytes) {
    let code = 0;
    for (let k = 0; k < font.bytes; k++) code = (code << 8) | (s.charCodeAt(i + k) & 0xff);
    codes.push(code);
    const u = font.toUnicode?.get(code);
    if (u !== undefined) { text += u; continue; }
    const g = font.differences?.get(code);
    const gc = g ? glyphChar(g) : null;
    if (gc) { text += gc; continue; }
    if (font.bytes === 1) text += WIN_ANSI[code] ?? (code >= 32 ? String.fromCharCode(code) : ' ');
    else text += '�';
  }
  return { text, codes };
}

// ── content streams ───────────────────────────────────────────────────────

type M = [number, number, number, number, number, number];
const IDENT: M = [1, 0, 0, 1, 0, 0];
const mul = (a: M, b: M): M => [
  a[0] * b[0] + a[1] * b[2], a[0] * b[1] + a[1] * b[3],
  a[2] * b[0] + a[3] * b[2], a[2] * b[1] + a[3] * b[3],
  a[4] * b[0] + a[5] * b[2] + b[4], a[4] * b[1] + a[5] * b[3] + b[5],
];

/** Plays one content stream, pushing the text it draws onto `out`. */
function runContent(pdf: PdfFile, content: string, resources: Record<string, PdfVal> | null, page: number, ctm0: M, out: PdfTextItem[], depth: number, runs = { n: 0 }) {
  const fonts = new Map<string, Font>();
  const fontRes = pdf.dict(resources?.Font);
  const xobjects = pdf.dict(resources?.XObject);
  const fontOf = (name: string): Font => {
    let f = fonts.get(name);
    if (!f) { f = loadFont(pdf, fontRes?.[name]); fonts.set(name, f); }
    return f;
  };
  let ctm: M = ctm0;
  const stack: { ctm: M; font: Font | null; size: number; tc: number; tw: number; th: number; tl: number; rise: number }[] = [];
  let tm: M = IDENT, tlm: M = IDENT;
  let font: Font | null = null, size = 0, tc = 0, tw = 0, th = 1, tl = 0, rise = 0;
  let ops: PdfVal[] = [];
  const lx = new Lexer(content);

  const show = (pieces: PdfVal[]) => {
    if (!font) font = { bytes: 1, toUnicode: null, differences: null, widths: new Map(), defaultWidth: 500 };
    let cur: { str: string; m: M; adv: number } | null = null;
    const run = ++runs.n;
    const flush = () => {
      if (cur && cur.str.trim()) {
        const m = mul(cur.m, ctm);
        const scaleX = Math.hypot(m[0], m[1]), scaleY = Math.hypot(m[2], m[3]);
        out.push({ str: cur.str, x: m[4], y: m[5] + rise * scaleY, w: cur.adv * scaleX, size: Math.abs(size * scaleY) || 1, page, run });
      }
      cur = null;
    };
    for (const p of pieces) {
      if (typeof p === 'number') {
        const dx = (-p / 1000) * size * th;
        // a wide gap inside one TJ array is a column or word break: start a new piece
        if (-p > 180) flush();
        else if (cur) cur.adv += dx;
        tm = mul([1, 0, 0, 1, dx, 0], tm);
        continue;
      }
      if (!isStr(p)) continue;
      const { text, codes } = decodeText(font, p.str);
      if (!cur) cur = { str: '', m: tm, adv: 0 };
      let adv = 0;
      codes.forEach((code, i) => {
        const w = (font!.widths.get(code) ?? font!.defaultWidth) / 1000;
        const isSpace = font!.bytes === 1 && code === 32;
        adv += (w * size + tc + (isSpace ? tw : 0)) * th;
        void i;
      });
      cur.str += text;
      cur.adv += adv;
      tm = mul([1, 0, 0, 1, adv, 0], tm);
    }
    flush();
  };

  for (;;) {
    const t = lx.value();
    if (t === undefined) break;
    if (!isOp(t)) { ops.push(t); continue; }
    const a = ops;
    ops = [];
    const n = (i: number) => (typeof a[i] === 'number' ? a[i] as number : 0);
    switch (t.op) {
      case 'q': stack.push({ ctm, font, size, tc, tw, th, tl, rise }); break;
      case 'Q': { const s = stack.pop(); if (s) ({ ctm, font, size, tc, tw, th, tl, rise } = s); break; }
      case 'cm': ctm = mul([n(0), n(1), n(2), n(3), n(4), n(5)], ctm); break;
      case 'BT': tm = IDENT; tlm = IDENT; break;
      case 'Tf': { const nm = a[0]; font = isName(nm) ? fontOf(nm.name) : null; size = n(1); break; }
      case 'Tc': tc = n(0); break;
      case 'Tw': tw = n(0); break;
      case 'Tz': th = n(0) / 100; break;
      case 'TL': tl = n(0); break;
      case 'Ts': rise = n(0); break;
      case 'Td': tlm = mul([1, 0, 0, 1, n(0), n(1)], tlm); tm = tlm; break;
      case 'TD': tl = -n(1); tlm = mul([1, 0, 0, 1, n(0), n(1)], tlm); tm = tlm; break;
      case 'Tm': tlm = [n(0), n(1), n(2), n(3), n(4), n(5)]; tm = tlm; break;
      case 'T*': tlm = mul([1, 0, 0, 1, 0, -tl], tlm); tm = tlm; break;
      case 'Tj': show([a[0]]); break;
      case "'": tlm = mul([1, 0, 0, 1, 0, -tl], tlm); tm = tlm; show([a[0]]); break;
      case '"': tw = n(0); tc = n(1); tlm = mul([1, 0, 0, 1, 0, -tl], tlm); tm = tlm; show([a[2]]); break;
      case 'TJ': show(Array.isArray(a[0]) ? a[0] : []); break;
      case 'Do': {
        const nm = a[0];
        const ref = isName(nm) ? xobjects?.[nm.name] : undefined;
        const xd = pdf.dict(ref);
        if (!isRef(ref) || !xd || !isName(xd.Subtype) || xd.Subtype.name !== 'Form' || depth > 6) break;
        const body = pdf.streamOf(ref.ref);
        if (body === null) break;
        const fm = pdf.get(xd.Matrix);
        const mtx: M = Array.isArray(fm) && fm.length === 6 ? fm.map(x => pdf.num(x)) as M : IDENT;
        runContent(pdf, body, pdf.dict(xd.Resources) ?? resources, page, mul(mtx, ctm), out, depth + 1, runs);
        break;
      }
      case 'BI': {
        // inline image: skip its data up to EI
        const end = content.indexOf('EI', lx.i);
        let j = end;
        while (j >= 0 && !(WS.has(content.charCodeAt(j - 1)) && (j + 2 >= content.length || WS.has(content.charCodeAt(j + 2))))) j = content.indexOf('EI', j + 2);
        lx.i = j < 0 ? content.length : j + 2;
        break;
      }
      default: break;
    }
  }
}

/** Every piece of text on every page, with its position in points from the page's bottom-left. */
export function readPdfText(bytes: Uint8Array, maxPages = 500): PdfText {
  const pdf = new PdfFile(bytes);
  const pages = pdf.pages();
  const items: PdfTextItem[] = [];
  const runs = { n: 0 };
  pages.slice(0, maxPages).forEach((p, i) => {
    runContent(pdf, pdf.contents(p.dict.Contents), p.resources, i + 1, IDENT, items, 0, runs);
  });
  if (pages.length > maxPages) pdf.note(`Only the first ${maxPages} of ${pages.length} pages were read.`);
  if (!items.length) pdf.note('No text was found. A scanned PDF holds pictures of pages, not text, so there are no tables to read from it.');
  return { items, pages: pages.length, notes: pdf.notes };
}
