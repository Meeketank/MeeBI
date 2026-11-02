// A quiet helper for sentences the built-in English reader can't follow. It only ever sees the
// sentence and the sheet and column names (never any data), and asks for the same request back in
// the plain phrasings the built-in reader understands. The built-in reader then does all the work,
// so a missing network, a missing key or a used-up quota changes nothing but the fallback.

export interface AssistSheet { name: string; columns: string[] }

// The helper is off until the person turns it on (Trust & security): until then nothing leaves
// the device, as the rest of MeeBI promises. Sheet and column names can be sensitive themselves.
const ON_KEY = 'meebi.assist.on';
/** May sentences the built-in reader can't follow be sent to the helper? Only after the person said yes. */
export function assistAllowed(): boolean {
  try { return localStorage.getItem(ON_KEY) === '1'; } catch { return false; }
}
export function setAssistAllowed(on: boolean) {
  try { if (on) localStorage.setItem(ON_KEY, '1'); else localStorage.removeItem(ON_KEY); localStorage.removeItem('meebi.assist.off'); } catch { /* this visit only */ }
}

export const ASSIST_LIMITS = { sentence: 600, sheets: 12, columns: 40, name: 40, lines: 20 };

/** Phrasings the built-in reader understands, shown to the helper as the target language. */
export const ASSIST_GUIDE = [
  'go to sheet Sales',
  'create a new sheet called Pune',
  'filter City is Pune',
  'filter Amount greater than 1000 and Status is "Open"',
  'filter Region is North or South',
  'filter Skills contains "python"',
  'clear filters',
  'copy the rows where Employee Name is "Asha Rao" to a new sheet called Asha',
  'copy the rows where Grade is G4 to sheet "G4 people"',
  'delete rows where Qty is empty',
  'remove duplicates',
  'sort by Amount descending, then by Name ascending',
  'highlight rows where Status is "Pending" in yellow',
  'make the header bold',
  'freeze the top row',
  'format column Amount as currency in USD',
  'add a total row',
  'what is the average of Amount where City is Pune',
  'how many rows where Status is "Returned"',
  'how many rows for each Region',
  'total Amount for each Region',
  'delete column Notes',
  'hide sheet Old',
  'add a bar chart of Amount by Region',
  'create a measure for Amount year to date',
  'create a measure for Amount vs last year',
  'create a measure for rank Region by Amount',
  'create a measure for Amount where City is "Pune"',
];

/** Business questions the built-in analyst answers; a question it can't read is rewritten into these shapes. */
export const ASSIST_QUESTIONS = [
  'where is the business creating sales but destroying value',
  'which Region is least profitable',
  'is Discount associated with lower profitability',
  'are Returns concentrated in a particular Segment',
  'which Channel has the highest return rate',
  'what drives Amount',
  'where are we losing money',
  'what combinations of factors define high attrition risk',
  'what will Amount look like next year and how reliable is the forecast',
  'if Discount rises by 10%, what happens to profit',
];

const clip = (s: string, n: number) => (s.length > n ? s.slice(0, n) : s);

/** The whole prompt: instructions, the names in the workbook, and the sentence. No cell values. */
export function buildAssistPrompt(sentence: string, sheets: AssistSheet[]): string {
  const names = sheets.slice(0, ASSIST_LIMITS.sheets).map(s => {
    const cols = s.columns.filter(Boolean).slice(0, ASSIST_LIMITS.columns).map(c => clip(c.replace(/\s+/g, ' ').trim(), ASSIST_LIMITS.name));
    return `- ${clip(s.name, ASSIST_LIMITS.name)}: ${cols.join(', ') || '(empty)'}`;
  }).join('\n');
  return [
    'You rewrite a spreadsheet user\'s request into short plain commands, one per line.',
    'Write each command in the same style as these examples (their sheet, column and value names are only examples):',
    ...ASSIST_GUIDE.map(g => `  ${g}`),
    'When the request is a question about what the data means rather than a command, rewrite it as one or more of these question shapes instead:',
    ...ASSIST_QUESTIONS.map(g => `  ${g}`),
    'Rules: use the exact sheet and column names listed below, never the example names. Put text values in double quotes. Keep every value the user wrote.',
    'When the user wants rows put in a sheet that is not listed, write "to a new sheet called <name>".',
    'When the user names a value but no column, pick the column it most likely belongs to.',
    'Keep the steps in the user\'s order. Do not explain. If the request is not about the spreadsheet, answer with the single word NONE.',
    'Sheets and their columns:',
    names || '- (none)',
    `Request: ${clip(sentence.replace(/\s+/g, ' ').trim(), ASSIST_LIMITS.sentence)}`,
    'Commands:',
  ].join('\n');
}

/** Turn the helper's answer into lines for the built-in reader (null when it gave nothing usable). */
export function parseAssistReply(text: string): string | null {
  const lines = text.replace(/```[a-z]*\n?|```/gi, '').split(/\r?\n/)
    .map(l => l.replace(/^\s*(?:[-*•]|\d+[.)]|step\s*\d+[:.)]?)\s*/i, '').trim())
    .filter(l => l && !/^commands?:?$/i.test(l));
  if (!lines.length || /^none\.?$/i.test(lines[0])) return null;
  return lines.slice(0, ASSIST_LIMITS.lines).join('\n');
}

// ── in the app ────────────────────────────────────────────────────────────

const cache = new Map<string, string | null>();

/**
 * Ask the helper (through the app's own server, which holds the key) for a rewrite of a sentence.
 * Resolves to null on any failure — offline, no server, no key, quota used up, slow answer.
 */
export async function askAssist(sentence: string, sheets: AssistSheet[], timeoutMs = 6000): Promise<string | null> {
  const key = sentence.trim().toLowerCase() + '\u0000' + sheets.map(s => s.name + ':' + s.columns.join('|')).join('/');
  if (cache.has(key)) return cache.get(key)!;
  if (!assistAllowed()) return null;
  if (typeof fetch !== 'function' || typeof location === 'undefined' || !/^https?:$/.test(location.protocol)) return null;
  // the helper runs on the website's server; the desktop app always uses its own understanding
  if (typeof window !== 'undefined' && '__TAURI_INTERNALS__' in window) return null;
  if (typeof navigator !== 'undefined' && navigator.onLine === false) return null;
  const ctl = new AbortController();
  const timer = setTimeout(() => ctl.abort(), timeoutMs);
  let out: string | null = null;
  try {
    const res = await fetch('/api/understand', {
      method: 'POST', headers: { 'content-type': 'application/json' }, signal: ctl.signal,
      body: JSON.stringify({ sentence: clip(sentence, ASSIST_LIMITS.sentence), sheets: sheets.slice(0, ASSIST_LIMITS.sheets).map(s => ({ name: s.name, columns: s.columns.slice(0, ASSIST_LIMITS.columns) })) }),
    });
    if (res.ok && (res.headers.get('content-type') ?? '').includes('application/json')) {
      const j = await res.json() as { text?: unknown };
      out = typeof j.text === 'string' && j.text.trim() ? j.text : null;
    }
  } catch { out = null; } finally { clearTimeout(timer); }
  // remember answers; a failure is only remembered briefly so a later try can still succeed
  cache.set(key, out);
  if (out === null) setTimeout(() => { if (cache.get(key) === null) cache.delete(key); }, 60000);
  return out;
}
