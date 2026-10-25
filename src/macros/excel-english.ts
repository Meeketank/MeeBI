// Plain-English commands for Excel's outline, table Total Row, Watch Window
// and Evaluate Formula, read fully offline:
//
//   group rows 3 to 8 / group columns C to E / group the selected rows
//   ungroup rows 3 to 8 / clear the outline
//   collapse rows 3 to 8 / expand the group at row 9 / hide detail / show detail
//   show outline level 1
//   turn on the total row for the Sales table / remove the table total row
//   show the average of Units in the total row
//   watch B10 / open the watch window
//   evaluate the formula in B10 step by step
//
// Each sentence becomes a line of ordinary macro code calling wb.excel.

import type { EnglishProgram, EnglishStep } from './english';
import type { TotalFn } from '../engine/types';

const J = JSON.stringify;
type Hit = EnglishStep | null;

const ROWS = String.raw`rows?\s+(\d+)(?:\s*(?:to|through|thru|and|:|-)\s*(\d+))?`;
const COLS = String.raw`columns?\s+([a-z]{1,3})(?:\s*(?:to|through|thru|and|:|-)\s*([a-z]{1,3}))?`;
const SEL = String.raw`(?:the\s+)?(?:selected|selection|these|those|this)(?:\s+(rows?|columns?|cells?))?|(?:the\s+)?selection`;

/** "rows 3 to 8" → "3:8", "columns c to e" → "C:E", nothing for the selection. */
function where(text: string): { a1?: string; axis?: 'rows' | 'cols'; say: string } | null {
  let m: RegExpExecArray | null;
  if ((m = new RegExp(`^(?:the\\s+)?${ROWS}$`, 'i').exec(text))) { const a = +m[1], b = +(m[2] ?? m[1]); return { a1: `${Math.min(a, b)}:${Math.max(a, b)}`, axis: 'rows', say: a === b ? `row ${a}` : `rows ${Math.min(a, b)} to ${Math.max(a, b)}` }; }
  if ((m = new RegExp(`^(?:the\\s+)?${COLS}$`, 'i').exec(text))) { const a = m[1].toUpperCase(), b = (m[2] ?? m[1]).toUpperCase(); return { a1: `${a}:${b}`, axis: 'cols', say: a === b ? `column ${a}` : `columns ${a} to ${b}` }; }
  if ((m = new RegExp(`^(?:${SEL})$`, 'i').exec(text)) || !text) { const w = m?.[1]?.toLowerCase() ?? ''; return { axis: w.startsWith('row') ? 'rows' : w.startsWith('col') ? 'cols' : undefined, say: 'the selection' }; }
  if ((m = /^(rows|columns)$/i.exec(text))) return { axis: m[1].toLowerCase() === 'rows' ? 'rows' : 'cols', say: `the selected ${m[1].toLowerCase()}` };
  return null;
}
const args = (w: { a1?: string; axis?: string }) => [w.a1 ? J(w.a1) : 'undefined', w.axis ? J(w.axis) : ''].filter(Boolean).join(', ').replace(/^undefined$/, '');

const FN_WORDS: [RegExp, TotalFn][] = [
  [/^(?:sum|total|add(?:ed)?\s+up)$/, 'sum'], [/^(?:average|avg|mean)$/, 'average'], [/^count(?:\s+of\s+(?:values|items))?$/, 'count'],
  [/^count\s+(?:of\s+)?numbers$/, 'countNums'], [/^(?:min|minimum|smallest|lowest)$/, 'min'], [/^(?:max|maximum|largest|biggest|highest)$/, 'max'],
  [/^(?:std\s*dev|standard\s+deviation|stdev)$/, 'stdDev'], [/^(?:var|variance)$/, 'var'], [/^(?:none|nothing|blank)$/, 'none'],
];
const fnOf = (w: string) => FN_WORDS.find(([re]) => re.test(w.trim().toLowerCase()))?.[1] ?? null;
const tableName = (s?: string) => (s ? s.replace(/^the\s+/i, '').replace(/\s+table$/i, '').replace(/^table\s+/i, '').replace(/^["']|["']$/g, '').trim() : '');

const readers: ((t: string) => Hit)[] = [
  // group / ungroup
  t => {
    const m = /^(un)?group\s+(.*)$/i.exec(t);
    if (!m) return null;
    const w = where(m[2].replace(/\s+together$/i, ''));
    if (!w) return null;
    const un = !!m[1];
    return { say: `${un ? 'Ungroup' : 'Group'} ${w.say}`, code: `wb.excel.${un ? 'ungroup' : 'group'}(${args(w)});` };
  },
  // collapse / expand
  t => {
    const m = /^(collapse|fold|close|expand|unfold|open)\s+(?:the\s+)?(?:group\s+(?:at|on|for|of)\s+|group\b\s*)?(.*)$/i.exec(t);
    if (!m) return null;
    const w = where(m[2]);
    if (!w) return null;
    const show = /^(expand|unfold|open)$/i.test(m[1]);
    return { say: `${show ? 'Expand' : 'Collapse'} the group at ${w.say}`, code: `wb.excel.${show ? 'expand' : 'collapse'}(${args(w)});` };
  },
  t => {
    const m = /^(show|hide)\s+(?:the\s+)?detail(?:s)?$/i.exec(t);
    return m ? { say: `${m[1][0].toUpperCase()}${m[1].slice(1).toLowerCase()} detail of the group at the selection`, code: `wb.excel.${m[1].toLowerCase() === 'show' ? 'expand' : 'collapse'}();` } : null;
  },
  t => {
    const m = /^show\s+(?:outline\s+)?level\s+(\d)(?:\s+of\s+the\s+outline)?(?:\s+(?:for\s+)?(rows|columns))?$/i.exec(t);
    return m ? { say: `Show outline level ${m[1]}`, code: `wb.excel.showLevel(${+m[1]}${m[2] ? `, ${J(/^c/i.test(m[2]) ? 'cols' : 'rows')}` : ''});` } : null;
  },
  t => (/^(?:clear|remove)\s+(?:the\s+)?(?:outline|all\s+(?:the\s+)?group(?:ing|s))$/i.test(t) ? { say: 'Clear the outline', code: 'wb.excel.clearOutline();' } : null),
  // table Total Row
  t => {
    const m = /^(turn\s+on|switch\s+on|show|add|turn\s+off|switch\s+off|hide|remove)\s+(?:the\s+)?(table(?:'s)?\s+)?total\s+row(?:\s+(?:for|to|in|on|of)\s+(.+?))?(?:\s+(on|off))?$/i.exec(t)
      ?? /^(?:table\s+)?total\s+row\s+(on|off)(?:\s+(?:for|in)\s+(.+))?$/i.exec(t);
    if (!m) return null;
    let on: boolean, name: string;
    if (/^(on|off)$/i.test(m[1])) { on = m[1].toLowerCase() === 'on'; name = tableName(m[2]); } else {
      // "add a total row" without the word table stays the sheet's own SUM row
      if (/^add$/i.test(m[1]) && !m[2] && !/table/i.test(m[3] ?? '')) return null;
      on = !/off|hide|remove/i.test(m[1]) && (m[4] ?? 'on').toLowerCase() !== 'off';
      name = tableName(m[3]);
    }
    return { say: `${on ? 'Turn on' : 'Turn off'} the Total Row${name ? ` of table ${name}` : ''}`, code: `wb.excel.totalRow(${name ? J(name) : 'undefined'}, ${on});` };
  },
  t => {
    const m = /^(?:show|use|put)\s+(?:the\s+)?(.+?)\s+(?:of|for)\s+(.+?)\s+in\s+the\s+(?:table(?:'s)?\s+)?total\s+row(?:\s+(?:of|for|in)\s+(.+))?$/i.exec(t)
      ?? /^(?:set|make|change)\s+(?:the\s+)?total\s+(?:row\s+)?(?:for|of)\s+(?<col>.+?)\s+(?:to|show|as)\s+(?:the\s+)?(?<fn>.+?)(?:\s+in\s+(?<tb>.+))?$/i.exec(t);
    if (!m) return null;
    const fnWord = m.groups ? m.groups.fn : m[1], col = m.groups ? m.groups.col : m[2], tb = tableName(m.groups ? m.groups.tb : m[3]);
    const fn = fnOf(fnWord);
    if (!fn) return null;
    return { say: `Show ${fn === 'none' ? 'nothing' : fnWord.toLowerCase()} under ${col} in the Total Row`, code: `wb.excel.setTotal(${tb ? J(tb) : 'undefined'}, ${J(col.replace(/^the\s+/i, '').replace(/\s+column$/i, ''))}, ${J(fn)});` };
  },
  // Watch Window
  t => {
    const m = /^(?:watch|add\s+(?:a\s+)?watch\s+(?:on|to|for)|keep\s+an\s+eye\s+on|add)\s+(?:cells?\s+)?(\$?[a-z]{1,3}\$?\d+(?::\$?[a-z]{1,3}\$?\d+)?|the\s+selection|this\s+cell|these\s+cells)(?:\s+(?:to|in)\s+the\s+watch\s+window)?$/i.exec(t);
    if (!m) return null;
    if (/^add$/i.test(t.split(/\s+/)[0]) && !/watch\s+window$/i.test(t)) return null;
    const a1 = /^[$a-z]/i.test(m[1]) && !/\s/.test(m[1]) ? m[1].toUpperCase().replace(/\$/g, '') : '';
    return { say: `Watch ${a1 || 'the selected cells'} in the Watch Window`, code: `wb.excel.watch(${a1 ? J(a1) : ''});` };
  },
  t => (/^(?:open|show)\s+(?:the\s+)?watch\s+window$/i.test(t) ? { say: 'Open the Watch Window', code: 'wb.excel.showWatchWindow();' } : null),
  t => (/^(?:close|hide)\s+(?:the\s+)?watch\s+window$/i.test(t) ? { say: 'Close the Watch Window', code: 'wb.excel.showWatchWindow(false);' } : null),
  // Evaluate Formula
  t => {
    const m = /^(?:evaluate|step\s+through|walk\s+(?:me\s+)?through)\s+(?:the\s+)?formula(?:\s+(?:in|at|of)\s+(?:cell\s+)?(\$?[a-z]{1,3}\$?\d+))?(?:\s+step\s+by\s+step)?$/i.exec(t);
    if (!m) return null;
    const a1 = m[1]?.toUpperCase().replace(/\$/g, '');
    return { say: `Evaluate the formula in ${a1 ?? 'the selected cell'} step by step`, code: `wb.excel.evaluate(${a1 ? J(a1) : ''});` };
  },
];

/** The reading of a command as Excel outline, Total Row, Watch Window or Evaluate Formula, or null. */
export function translateExcelTools(input: string): EnglishProgram | null {
  const sentences = input.split(/\n+|\.\s+|;\s*|\s+then\s+/i).map(s => s.trim().replace(/[.!?]+$/, '').replace(/\s+/g, ' ')).filter(Boolean);
  if (!sentences.length) return null;
  const steps: EnglishStep[] = [];
  for (const s of sentences) {
    const text = s.replace(/^(?:please|pls|kindly|can\s+you|could\s+you|i\s+want\s+to|i'd\s+like\s+to|let's|lets)\s+/i, '').replace(/\s+please$/i, '');
    let hit: Hit = null;
    for (const read of readers) { hit = read(text); if (hit) break; }
    if (!hit) return null;
    steps.push(hit);
  }
  const code = [
    '// Written in plain English:',
    ...input.trim().split('\n').map(l => `//   ${l}`),
    '',
    ...steps.map((st, i) => `// ${i + 1}. ${st.say}\n${st.code}`),
  ].join('\n');
  return { steps, code, problems: [] };
}
