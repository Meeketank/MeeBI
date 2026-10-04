// The macro recorder writes down what you do as steps; this turns those steps
// into clean code, in JavaScript (the macro API) or Python (the meebi module).

export interface RecordedStep {
  /** the sheet the step happened on (its name at the time) */
  sheet: string;
  fn: 'setValue' | 'clear' | 'format' | 'insertRows' | 'deleteRows' | 'insertColumns' | 'deleteColumns' | 'sort' | 'freeze' | 'autoFilter' | 'addSheet' | 'rename';
  args: unknown[];
}

/** Cell style keys as the readable names the macro APIs take. */
const STYLE_NAMES: Record<string, { js: string; py: string }> = {
  b: { js: 'bold', py: 'bold' }, i: { js: 'italic', py: 'italic' }, u: { js: 'u', py: 'underline' },
  fc: { js: 'color', py: 'color' }, bg: { js: 'fill', py: 'fill' }, nf: { js: 'numberFormat', py: 'number_format' },
  ha: { js: 'ha', py: 'align' }, fs: { js: 'fs', py: 'font_size' }, wrap: { js: 'wrap', py: 'wrap' },
};

const IDENT = /^[A-Za-z_$][\w$]*$/;

function jsValue(v: unknown): string {
  if (v === null || v === undefined) return 'null';
  if (Array.isArray(v)) return `[${v.map(jsValue).join(', ')}]`;
  if (typeof v === 'object') {
    const parts = Object.entries(v as Record<string, unknown>).filter(([, x]) => x !== undefined).map(([k, x]) => `${IDENT.test(k) ? k : JSON.stringify(k)}: ${jsValue(x)}`);
    return parts.length ? `{ ${parts.join(', ')} }` : '{}';
  }
  return JSON.stringify(v);
}

function pyValue(v: unknown): string {
  if (v === null || v === undefined) return 'None';
  if (v === true) return 'True';
  if (v === false) return 'False';
  if (typeof v === 'number') return String(v);
  if (typeof v === 'string') return JSON.stringify(v);
  if (Array.isArray(v)) return `[${v.map(pyValue).join(', ')}]`;
  return `{${Object.entries(v as Record<string, unknown>).map(([k, x]) => `${JSON.stringify(k)}: ${pyValue(x)}`).join(', ')}}`;
}

/** What was typed, as the value it stands for: numbers stay numbers, everything else is text. */
function typed(text: string): string | number {
  const t = text.trim();
  return /^-?\d+(\.\d+)?$/.test(t) && !/^-?0\d/.test(t) ? Number(t) : text;
}

function jsStyle(style: Record<string, unknown>): Record<string, unknown> {
  return Object.fromEntries(Object.entries(style).map(([k, v]) => [STYLE_NAMES[k]?.js ?? k, v]));
}

function pyStyle(style: Record<string, unknown>): string {
  return Object.entries(style).map(([k, v]) => {
    const name = STYLE_NAMES[k]?.py ?? k;
    return IDENT.test(name) ? `${name}=${pyValue(v)}` : `**{${JSON.stringify(name)}: ${pyValue(v)}}`;
  }).join(', ');
}

/** Variable name for a sheet in Python ("Sales 2024" → sales_2024). */
function pyVar(name: string, used: Map<string, string>): string {
  const have = used.get(name);
  if (have) return have;
  let v = name.toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, '') || 'sheet';
  if (/^\d/.test(v)) v = 's_' + v;
  if (['meebi', 'print', 'list', 'dict', 'str', 'int', 'float', 'sum', 'min', 'max'].includes(v)) v += '_sheet';
  let k = v, n = 2;
  while ([...used.values()].includes(k)) k = `${v}_${n++}`;
  used.set(name, k);
  return k;
}

export function recordedJs(steps: RecordedStep[], startSheet: string, when = ''): string {
  const out: string[] = [`// Recorded${when ? ` ${when}` : ''}`];
  let cur = startSheet;
  for (const s of steps) {
    if (s.fn === 'addSheet') { out.push(`sheet = wb.addSheet(${jsValue(s.args[0])});`); cur = String(s.args[0]); continue; }
    if (s.sheet !== cur) { out.push(`sheet = wb.sheet(${jsValue(s.sheet)});`); cur = s.sheet; }
    const [a, b, c] = s.args;
    switch (s.fn) {
      case 'setValue': out.push(`sheet.setValue(${jsValue(a)}, ${jsValue(typed(String(b)))});`); break;
      case 'format': out.push(`sheet.format(${jsValue(a)}, ${jsValue(jsStyle(b as Record<string, unknown>))});`); break;
      case 'sort': out.push(`sheet.sort(${jsValue(a)}, ${jsValue(b)}, ${jsValue(c)});`); break;
      case 'rename': out.push(`sheet.rename(${jsValue(a)});`); cur = String(a); break;
      default: out.push(`sheet.${s.fn}(${s.args.map(jsValue).join(', ')});`);
    }
  }
  return out.join('\n') + '\n';
}

export function recordedPython(steps: RecordedStep[], startSheet: string, when = ''): string {
  const used = new Map<string, string>();
  const out: string[] = [`# Recorded${when ? ` ${when}` : ''}`];
  const declared = new Set<string>();
  const v = (name: string) => {
    const k = pyVar(name, used);
    if (!declared.has(name)) { declared.add(name); out.push(`${k} = meebi.sheet(${pyValue(name)})`); }
    return k;
  };
  void startSheet;
  for (const s of steps) {
    if (s.fn === 'addSheet') { const name = String(s.args[0]); declared.add(name); out.push(`${pyVar(name, used)} = meebi.add_sheet(${pyValue(name)})`); continue; }
    const x = v(s.sheet);
    const [a, b, c] = s.args;
    switch (s.fn) {
      case 'setValue': {
        const t = typed(String(b));
        const plain = typeof t === 'number' || t.startsWith('=') || t === '' || /^[A-Za-z][\w\s.,'&()-]*$/.test(t);
        out.push(`${x}.${plain ? 'set_value' : 'enter'}(${pyValue(a)}, ${pyValue(t)})`);
        break;
      }
      case 'clear': out.push(`${x}.clear(${pyValue(a)}${b && b !== 'contents' ? `, ${pyValue(b)}` : ''})`); break;
      case 'format': out.push(`${x}.format(${pyValue(a)}, ${pyStyle(b as Record<string, unknown>)})`); break;
      case 'insertRows': out.push(`${x}.insert_rows(${a}, ${b})`); break;
      case 'deleteRows': out.push(`${x}.delete_rows(${a}, ${b})`); break;
      case 'insertColumns': out.push(`${x}.insert_columns(${pyValue(a)}, ${b})`); break;
      case 'deleteColumns': out.push(`${x}.delete_columns(${pyValue(a)}, ${b})`); break;
      case 'sort': out.push(`${x}.sort(${pyValue(a)}, [${(b as { column: string; ascending: boolean }[]).map(k => `(${pyValue(k.column)}, ${pyValue(k.ascending)})`).join(', ')}]${c === false ? ', has_header=False' : ''})`); break;
      case 'freeze': out.push(`${x}.freeze(${a}${b ? `, ${b}` : ''})`); break;
      case 'autoFilter': out.push(`${x}.auto_filter()`); break;
      case 'rename': {
        const name = String(a);
        out.push(`${x}.rename(${pyValue(name)})`);
        used.set(name, x); declared.add(name);
        break;
      }
    }
  }
  return out.join('\n') + '\n';
}
