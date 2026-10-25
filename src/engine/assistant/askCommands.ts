// Two kinds of Ask commands the question readers do not cover on their own:
//
//   "Create a composite Engagement Index combining JobSatisfaction, EnvironmentSatisfaction and
//   WorkLifeBalance": a calculated column on every row (the average of the columns, or of each
//   column scaled to 0 to 100 when their ranges differ), an average measure, a card and a bar
//   chart. When a named column is not in the data, the answer says which ones are missing.
//
//   "Make a composite tree chart", "create a treemap": a chart asked for by its kind alone. The
//   main measure and the fields that suit the chart are picked from the data, and the answer says
//   which were picked so the person can name others.

import type { Model, Dataset } from '../model';
import type { VisualType } from '../types';
import type { Reply } from './types';
import type { Build, BuildVisual } from './measureAsk';
import { chartNamed } from './measureAsk';
import { profileWorkbook } from '../understand';
import { colRef, tableRef } from '../quickMeasures';
import { derivedFormula } from '../derivedField';
import { daxFromEnglish } from '../daxFromEnglish';
import { isError, type Measure } from '../types';

const key = (s: string) => s.toLowerCase().replace(/[^a-z0-9]/g, '');
const listOf = (xs: string[]) => (xs.length <= 1 ? xs.join('') : `${xs.slice(0, -1).join(', ')} and ${xs[xs.length - 1]}`);
const fmt = (n: number) => (Math.abs(n) >= 100 ? n.toFixed(0) : n.toFixed(2));

/** The data tables (not calendars or calculated tables), each with its dataset. */
function dataTables(model: Model): Dataset[] {
  return model.wb.tables.filter(t => !t.dateTable && !t.calcTable).map(t => model.dataset(t.id)).filter((d): d is Dataset => !!d && d.rowCount > 0);
}

const isNum = (v: unknown): v is number => typeof v === 'number' && Number.isFinite(v);
const blank = (v: unknown) => v === null || v === undefined || v === '';

/** A text column that splits the rows into a few groups, the best one to compare first. */
function groupColumn(ds: Dataset, skip: string[] = []): string | undefined {
  const cands: { h: string; n: number; score: number }[] = [];
  ds.headers.forEach((h, c) => {
    if (skip.includes(h) || ds.types[c] !== 'text' || /\b(?:id|name|code|email|phone|address)\b|_id$|id$/i.test(h)) return;
    const seen = new Set<string>();
    let blanks = 0;
    for (const v of ds.cols[c]) { if (blank(v)) blanks++; else seen.add(String(v)); if (seen.size > 40) break; }
    if (seen.size < 2 || seen.size > 15) return;
    const pref = /department|region|category|segment|role|class|team|division|location|market|type|level|group|gender/i.test(h) ? 2 : 0;
    cands.push({ h, n: seen.size, score: pref - blanks / Math.max(1, ds.rowCount) * 3 - Math.abs(seen.size - 5) / 10 });
  });
  return cands.sort((a, b) => b.score - a.score)[0]?.h;
}

// ── composite index ──

const INDEX_WORD = /\b(?:index|score|indicator|composite|rating|metric|kpi)\b/i;
const MAKE_WORD = /\b(?:create|make|build|add|compute|calculate|derive|construct|generate|define|give|want|need)\b/i;
const FROM_WORD = /\b(?:combining|combines?|combined|from|using|of|based\s+on|made\s+(?:up\s+)?(?:of|from)|out\s+of|averaging|with)\s+(?:the\s+)?(?:columns?\s+|fields?\s+)?/i;

function indexName(q: string): string {
  const quoted = /["“‘']([^"”’']{2,40})["”’']/.exec(q);
  if (quoted) return quoted[1].trim();
  const m = /\b((?:[A-Z][\w-]*\s+){0,3}(?:Index|Score|Indicator|Rating))\b/.exec(q) ?? /\b((?:[a-z][\w-]*\s+){0,2}(?:index|score|indicator))\b/i.exec(q);
  const words = (m?.[1] ?? '').split(/\s+/).filter(w => !/^(?:a|an|the|new|composite|create|make|build|add|compute|calculate|my|our)$/i.test(w));
  const name = words.join(' ').trim();
  return name ? name.replace(/\b\w/g, c => c.toUpperCase()) : 'Composite Index';
}

/** The columns named after "combining" ("A, B, C and D"), as written. */
function namedParts(q: string): string[] {
  const body = q.replace(/["“”‘’]/g, '');
  const at = FROM_WORD.exec(body.replace(/^[^]*?\b(?:index|score|indicator|composite|rating)\b/i, m => ' '.repeat(m.length)));
  if (!at) return [];
  return body.slice(at.index + at[0].length)
    .replace(/\s*(?:[.?!]|\b(?:for|per|by|across|on|in)\s+(?:each|every|all)\b.*)$/i, '')
    .split(/,|;|\s+\band\b\s+|&|\+|\//)
    .map(x => x.replace(/^\s*(?:the|columns?|fields?)\s+/i, '').replace(/\s*\((?:[^)]*)\)\s*$/, '').trim())
    .filter(x => x && x.split(/\s+/).length <= 5);
}

export function compositeIndex(asked: string, model: Model): Reply | null {
  if (!INDEX_WORD.test(asked) || !(MAKE_WORD.test(asked) || /\bcomposite\b/i.test(asked))) return null;
  const parts = namedParts(asked);
  if (parts.length < 2) return null;
  const tables = dataTables(model);
  if (!tables.length) return null;
  const name = indexName(asked);
  // the table holding most of the named columns
  const match = (ds: Dataset) => parts.map(p => ds.headers.find(h => key(h) === key(p)));
  const ds = [...tables].sort((a, b) => match(b).filter(Boolean).length - match(a).filter(Boolean).length)[0];
  const cols = match(ds);
  const missing = parts.filter((_, i) => !cols[i]);
  const found = cols.filter((h): h is string => !!h);
  const tname = ds.table.name;
  if (missing.length) {
    const has = ds.headers.slice(0, 10);
    const text = found.length
      ? `${tname} has no column called ${listOf(missing.map(m => `"${m}"`))}, so I have not made the ${name}. It does have ${listOf(found)}.`
      : `None of ${listOf(missing.map(m => `"${m}"`))} is a column in this data, so I could not make the ${name}. ${tname} has ${listOf(has)}${ds.headers.length > has.length ? ` and ${ds.headers.length - has.length} more` : ''}.`;
    return {
      text,
      points: [found.length >= 2 ? `I can make it from the columns that are there (${listOf(found)}), or you can name others.` : `Open the data that holds these columns (for example the HR file), or name columns from ${tname}, such as "Create an index combining ${listOf(measureColumns(ds).slice(0, 3))}".`],
      followUps: [],
      confidence: 0.9,
      ...(found.length >= 2 ? { choices: [{ label: `Use ${listOf(found)}`, ask: `Create ${name} combining ${found.join(', ')}` }] } : {}),
    };
  }
  const idx = found.map(h => ds.colIndex.get(h) ?? ds.headers.indexOf(h));
  const notNumbers = found.filter((_, i) => !ds.cols[idx[i]].some(isNum));
  if (notNumbers.length) {
    return { text: `${listOf(notNumbers)} ${notNumbers.length === 1 ? 'holds' : 'hold'} text, not numbers, so ${notNumbers.length === 1 ? 'it' : 'they'} cannot be averaged into the ${name}. Name number columns, or turn the text into scores first (for example "add a column that is 1 when OverTime is Yes").`, points: [], followUps: [], confidence: 0.9 };
  }
  // the range of each column: alike (all 1 to 4) means a plain average; unlike means each is scaled to 0 to 100 first
  const range = idx.map(c => { let lo = Infinity, hi = -Infinity; for (const v of ds.cols[c]) if (isNum(v)) { if (v < lo) lo = v; if (v > hi) hi = v; } return { lo, hi }; });
  const spans = range.map(r => r.hi - r.lo);
  const alike = Math.max(...spans) <= 2 * Math.max(1e-9, Math.min(...spans)) && Math.max(...range.map(r => r.hi)) <= 2 * Math.max(1e-9, Math.min(...range.map(r => r.hi)));
  const ref = (h: string) => `[@[${h}]]`;
  const piece = (h: string, i: number) => (alike ? ref(h) : `(${ref(h)}-${range[i].lo})/${spans[i] || 1}`);
  const core = alike ? `(${found.map(piece).join('+')})/${found.length}` : `ROUND((${found.map(piece).join('+')})/${found.length}*100,1)`;
  const blanksIn = found.filter((_, i) => ds.cols[idx[i]].some(blank));
  const formula = `=${blanksIn.length ? `IF(OR(${blanksIn.map(h => `ISBLANK(${ref(h)})`).join(',')}),BLANK(),${core})` : core}`;
  // the index on every row, worked out here for the answer's numbers
  const rowVal = (r: number): number | null => {
    let s = 0;
    for (let i = 0; i < found.length; i++) {
      const v = ds.cols[idx[i]][r];
      if (!isNum(v)) return null;
      s += alike ? v : (v - range[i].lo) / (spans[i] || 1);
    }
    return alike ? s / found.length : (s / found.length) * 100;
  };
  const vals: number[] = [];
  for (let r = 0; r < ds.rowCount; r++) { const v = rowVal(r); if (v !== null) vals.push(v); }
  const mean = vals.reduce((a, b) => a + b, 0) / Math.max(1, vals.length);
  const group = groupColumn(ds, found);
  let groupLine = '';
  if (group) {
    const gc = ds.cols[ds.colIndex.get(group) ?? ds.headers.indexOf(group)];
    const acc = new Map<string, [number, number]>();
    for (let r = 0; r < ds.rowCount; r++) { const v = rowVal(r); if (v === null || blank(gc[r])) continue; const k = String(gc[r]); const a = acc.get(k) ?? [0, 0]; a[0] += v; a[1]++; acc.set(k, a); }
    const avgs = [...acc].map(([k, [s, n]]) => [k, s / n] as const).sort((a, b) => b[1] - a[1]);
    if (avgs.length >= 2) groupLine = `By ${group}, it is highest in ${avgs[0][0]} (${fmt(avgs[0][1])}) and lowest in ${avgs[avgs.length - 1][0]} (${fmt(avgs[avgs.length - 1][1])}).`;
  }
  const avgName = `Avg ${name}`;
  const visuals: BuildVisual[] = [
    { type: 'card', title: avgName, category: [], values: [{ measure: `@${avgName}`, label: avgName }], filters: [], format: { showLegend: false } } as BuildVisual,
    ...(group ? [{ type: 'bar', title: `${avgName} by ${group}`, category: [{ table: ds.table.id, column: group }], values: [{ measure: `@${avgName}`, label: avgName }], filters: [], format: {} } as BuildVisual] : []),
  ];
  const build: Build = {
    tableId: ds.table.id,
    columns: [{ name, formula }],
    measures: [{ name: avgName, formula: `AVERAGE ( ${colRef(tname, name)} )`, format: alike ? '0.00' : '0.0', folder: 'KPIs' }],
    visuals,
  };
  const how = alike
    ? `${name} is the average of ${listOf(found)} on each row (they share the same scale, ${range[0].lo} to ${Math.max(...range.map(r => r.hi))}).`
    : `${name} scales each of ${listOf(found)} to 0 to 100 (its lowest value is 0, its highest 100) and averages them on each row, because their ranges differ (${found.map((h, i) => `${h} ${range[i].lo} to ${range[i].hi}`).join(', ')}).`;
  return {
    text: `${name} made as a calculated column on ${tname}: it averages ${fmt(mean)} over ${vals.length.toLocaleString('en-US')} rows.`,
    points: [
      how,
      ...(groupLine ? [groupLine] : []),
      ...(blanksIn.length ? [`Rows with a blank in ${listOf(blanksIn)} get a blank ${name}, so they are left out of the average rather than counted as 0.`] : []),
      `${avgName} is a measure, so the card and chart follow slicers, and both export to Power BI with the column.`,
    ],
    build,
    followUps: group ? [`${avgName} by ${group}`, `what drives ${name}?`] : [`what drives ${name}?`],
    confidence: 0.95,
  };
}

// ── a chart asked for by its kind alone ──

const TREE_WORDS = /\b(?:composite\s+tree|tree\s*(?:chart|diagram|graph|visual)|hierarchy\s+tree|drill\s*down\s+tree|break\s*down\s+tree)\b/i;
const SAY: Partial<Record<VisualType, string>> = {
  decomposition: 'decomposition tree', treemap: 'treemap', pie: 'pie chart', donut: 'donut chart', bar: 'bar chart', column: 'column chart', line: 'line chart', area: 'area chart',
  funnel: 'funnel', waterfall: 'waterfall chart', matrix: 'matrix', heatmap: 'heatmap', table: 'table', card: 'card', gauge: 'gauge', ribbon: 'ribbon chart', stackedColumn: 'stacked column chart',
  stackedBar: 'stacked bar chart', scatter: 'scatter chart', histogram: 'histogram', radar: 'radar chart', combo: 'combo chart', kpi: 'KPI', multiCard: 'multi-row card',
};

/** The number column people would most want shown ("Sales", "grade", "MonthlyIncome"), or none (then rows are counted). */
function measureColumns(ds: Dataset, model?: Model): string[] {
  // the schema profile ranks the amounts (revenue before costs, money before counts) and leaves out identifiers
  const prof = model ? profileWorkbook(model).find(p => p.table.id === ds.table.id) : undefined;
  if (prof?.measures.length) return prof.measures.filter(m => !m.binary && m.kind !== 'year').map(m => m.name);
  const nums = ds.headers.filter((h, c) => ds.types[c] === 'number' && !/\b(?:id|code|zip|postal|row|number|no|year|month|day|date|lat|lon|latitude|longitude)\b|_id$|id$|number$|date$/i.test(h));
  const pref = [/sales|revenue|amount|turnover/i, /profit|margin/i, /grade|score|marks?|result/i, /income|salary|pay|cost|price|value/i, /quantity|units|count|hours/i];
  const rank = (h: string) => { const i = pref.findIndex(re => re.test(h)); return i < 0 ? pref.length : i; };
  return [...nums].sort((a, b) => rank(a) - rank(b));
}
const mainMeasure = (ds: Dataset, model?: Model) => measureColumns(ds, model)[0];
/** A chart word with no kind ("make a chart", "plot something", "give me a visual"). */
const ANY_CHART = /\b(?:chart|graph|plot|visual|visualisation|visualization|diagram)s?\b/i;

/** "Make a composite tree chart": the same request with a measure and fields that suit the chart, or null when the request names its own. */
export function bareChartQuestion(asked: string, model: Model): { question: string; picked: string } | null {
  if (!/\b(?:make|create|build|add|draw|plot|show|give|generate|insert|put|want|need)\b/i.test(asked)) return null;
  // "show it as a pie chart", "make that a treemap": the last answer, drawn again, not a new chart
  if (/\b(?:it|this|that|them|these|those|same|above|previous|last|again|instead)\b/i.test(asked)) return null;
  let type: VisualType | undefined = TREE_WORDS.test(asked) ? 'decomposition' : chartNamed(asked);
  // a chart of no named kind is made only when asked to make one, never for a question about a chart ("what does the chart show")
  const anyKind = !type && ANY_CHART.test(asked) && /\b(?:make|create|build|draw|plot|generate|insert|design|give\s+me|i\s+(?:want|need))\b/i.test(asked) && !/^\s*(?:what|which|why|how|explain|describe|tell|summari[sz]e)\b/i.test(asked);
  if (!type && !anyKind) return null;
  if (type === 'slicer' || type === 'keyInfluencers' || type === 'filledMap' || type === 'map') return null;
  const tables = dataTables(model);
  if (!tables.length) return null;
  // the request names a column or a measure: the readers take it from there
  const said = ` ${key(asked.replace(/\b(?:chart|graph|plot|visual|tree|map)\b/gi, ' '))} `;
  const words = asked.toLowerCase().split(/[^a-z0-9%]+/).filter(w => w.length >= 3);
  for (const ds of tables) for (const h of ds.headers) { const k = key(h); if (k.length >= 3 && (said.includes(k) || words.includes(h.toLowerCase()))) return null; }
  for (const m of model.wb.measures) if (key(m.name).length >= 3 && said.includes(key(m.name))) return null;
  if (/\b(?:sales|profit|revenue|count|number|total|average|avg|sum|share|percent|growth|trend|attrition|headcount)\b/i.test(asked)) return null;
  const ds = [...tables].sort((a, b) => b.rowCount - a.rowCount)[0];
  const value = mainMeasure(ds, model);
  const what = value ? `total ${value}` : 'number of rows';
  const dims: string[] = [];
  for (let i = 0; i < 4; i++) { const g = groupColumn(ds, dims); if (!g) break; dims.push(g); }
  const date = ds.headers.find((_, c) => ds.types[c] === 'date');
  // "make a chart": the kind that suits the data, a column chart over the best split, else a line over time
  if (!type) type = dims[0] ? 'column' : date ? 'line' : 'card';
  // a second number that can be added up (a total of ages or of days waited would mean nothing)
  const sumsOf = profileWorkbook(model).find(p => p.table.id === ds.table.id)?.sums.filter(m => !m.binary).map(m => m.name);
  const other = (sumsOf ?? measureColumns(ds, model)).find(h => h !== value);
  let question: string;
  if (type === 'line' || type === 'area') question = date ? `show ${what} by month of ${date} as a ${SAY[type]}` : dims[0] ? `show ${what} by ${dims[0]} as a ${SAY[type]}` : '';
  else if (type === 'card' || type === 'gauge' || type === 'kpi' || type === 'multiCard') question = `show ${what} as a ${SAY[type]}`;
  else if (type === 'decomposition') question = dims.length ? `show ${what} by ${dims.slice(0, 3).join(' and ')} as a decomposition tree` : '';
  else if (type === 'matrix' || type === 'heatmap' || type === 'stackedColumn' || type === 'stackedBar' || type === 'ribbon') question = dims.length >= 2 ? `show ${what} by ${dims[0]} and ${dims[1]} as a ${SAY[type]}` : dims[0] ? `show ${what} by ${dims[0]} as a ${SAY[type]}` : '';
  // a combo (composite) chart: two numbers on one chart, the main one as columns and a second as a line
  else if (type === 'combo' || type === 'comboStacked') question = (dims[0] || date) ? `show ${what} and ${other ? `total ${other}` : 'number of rows'} by ${date ? `month of ${date}` : dims[0]} as a combo chart` : '';
  else if (type === 'scatter') {
    // one dot per member of a column with enough members to show a pattern
    const many = ds.headers.filter((h, c) => ds.types[c] === 'text' && !/\b(?:id|code|email|phone)\b|_id$|id$/i.test(h)).map(h => ({ h, n: new Set(ds.cols[ds.colIndex.get(h) ?? ds.headers.indexOf(h)].filter(v => !blank(v)).map(String)).size })).filter(x => x.n >= 5 && x.n <= 60).sort((a, b) => b.n - a.n)[0]?.h ?? dims[0];
    if (many) dims.splice(0, dims.length, many);
    question = value && other && many ? `show ${value} against ${other} by ${many} as a scatter chart` : '';
  } else question = dims[0] ? `show ${what} by ${dims[0]} as a ${SAY[type] ?? 'chart'}` : '';
  if (!question) return null;
  const two = ['matrix', 'heatmap', 'stackedColumn', 'stackedBar', 'ribbon'].includes(type);
  if (type === 'combo' || type === 'comboStacked') {
    const second = other ?? 'number of rows';
    return { question, picked: `You did not say what to show, so the combo chart shows ${what} as columns and ${second.startsWith('number') ? second : `total ${second}`} as a line, by ${date ? `month of ${date}` : dims[0]}. Name the numbers or fields to change it, for example "make a combo chart of ${value ?? 'count'} and ${other ?? 'count'} by ${dims[0] ?? 'category'}".` };
  }
  const fields = type === 'decomposition' ? dims.slice(0, 3) : type === 'line' || type === 'area' ? [date ?? dims[0]] : type === 'card' || type === 'gauge' || type === 'kpi' || type === 'multiCard' ? [] : dims.slice(0, two ? 2 : 1);
  return { question, picked: `You did not say what to show, so the ${SAY[type] ?? 'chart'} shows ${what}${fields.filter(Boolean).length ? ` by ${listOf(fields.filter(Boolean) as string[])}` : ''}. Name a measure or fields to change it, for example "make a ${SAY[type] ?? 'chart'} of ${value ?? 'count'} by ${dims[1] ?? dims[0] ?? 'category'}".` };
}

// ── "add a column ...", "create a measure ..." ──

const COLUMN_NOUN = String.raw`(?:calculated\s+|calc\s+|computed\s+|derived\s+|new\s+|helper\s+)*(?:column|field|flag|band|slab|bucket|tier|bracket|indicator)`;
const COLUMN_ASK = new RegExp(String.raw`^\s*(?:please\s+|can\s+you\s+|could\s+you\s+|i\s+(?:want|need)\s+(?:you\s+to\s+)?)?(?:add|create|make|build|define|write|calculate|compute|derive|generate|give\s+me|insert)\s+(?:me\s+)?(?:(?:a|an|the|one|new)\s+)?(.{0,40}?)\b(${COLUMN_NOUN}s?(?:\s+${COLUMN_NOUN}s?)?)\b\s*(.*)$`, 'i');
const MEASURE_ASK = /^\s*(?:please\s+|can\s+you\s+|could\s+you\s+)?(?:add|create|make|build|define|write|calculate|compute|give\s+me|generate)\s+(?:me\s+)?(?:a|an|the|new)?\s*(?:dax\s+)?measures?\b\s*(?:called|named|for|of|that\s+(?:shows|gives|calculates)|to\s+(?:show|calculate))?\s*(.+)$/i;
const title = (x: string) => x.trim().replace(/\s+/g, ' ').replace(/(^|\s)([a-z])/g, (_, a, b) => a + b.toUpperCase());

/** "add a column Pass that is Pass when grade is at least 60 else Fail", "create a salary band column from MonthlyIncome". */
export function derivedColumnAsk(asked: string, model: Model): Reply | null {
  const m = COLUMN_ASK.exec(asked.replace(/[?.!]+$/, ''));
  if (!m) return null;
  // "make a table of Region, Category and Sales", "a chart with a band of ...": a visual, not a column
  if (chartNamed(m[1]) || /\b(?:chart|graph|plot|visual|table|matrix|page|report|dashboard|slicer)\b/i.test(m[1]) || /^(?:charts?|graphs?|plots?|visuals?)\b/i.test(m[3]) || /\b(?:stacked|clustered|100%)\s*$/i.test(m[1])) return null;
  const tables = dataTables(model);
  if (!tables.length) return null;
  const before = m[1].trim().replace(/^(?:calculated|new|derived)\s+/i, '');
  let rest = m[3].trim();
  const noun = m[2].replace(/\b(?:calculated|calc|computed|derived|new|helper)\s+/gi, '').trim().toLowerCase().split(/\s+/)[0].replace(/s$/, '');
  // the name: "called X", a name right after the noun before "that is / = / :", or the words before the noun
  let name = '';
  const called = /^(?:called|named|titled)\s+["\u201c']?([^"\u201d':=,]+?)["\u201d']?(?=\s*(?:[:=,]|\s(?:that|which|as|from|based|using|where|when|showing|with|for|=)\b|$))/i.exec(rest);
  if (called) { name = called[1]; rest = rest.slice(called[0].length); }
  else {
    const right = /^["\u201c']?([A-Za-z][\w %/&-]{0,30}?)["\u201d']?\s*(?:[:=]|\s(?:that\s+(?:is|says|shows|gives)|which\s+is|is|as)\b)/i.exec(rest);
    if (right && !/^(?:that|which|from|based|using|where|when|for|of|to|in)$/i.test(right[1].split(/\s+/)[0]) && !/\b(?:when|if|where|from|for|of|by)\b/i.test(right[1])) { name = right[1]; rest = rest.slice(right[0].length); }
  }
  rest = rest.replace(/^\s*(?:[:=]|that\s+(?:is|says|shows|gives|marks|flags)|which\s+is|is|as|to\s+show)\s*/i, '').trim();
  if (!name) name = before ? `${before} ${/^(?:column|field)$/.test(noun) ? '' : noun}` : /^(?:column|field)$/.test(noun) ? '' : noun;
  name = title(name.replace(/^(?:a|an|the)\s+/i, ''));
  if (!name) { const firstCol = tables.flatMap(d => d.headers).find(h => rest.toLowerCase().includes(h.toLowerCase())); name = firstCol ? `${firstCol} Group` : 'New Column'; }
  // the table: the one whose columns the request names most
  const t = [...tables].sort((a, b) => b.headers.filter(h => asked.toLowerCase().includes(h.toLowerCase())).length - a.headers.filter(h => asked.toLowerCase().includes(h.toLowerCase())).length)[0].table;
  const words = rest || before;
  let d = derivedFormula(model, t, { name, text: words });
  if ('error' in d) {
    // the plain-English DAX writer reads arithmetic and text columns ("Price times Quantity", "first 3 letters of Region")
    const draft = daxFromEnglish(model, `new column ${rest || words}`);
    if (draft?.kind === 'column' && draft.formula) d = { formula: draft.formula.startsWith('=') ? draft.formula : `=${draft.formula}`, numeric: true, how: draft.explain };
  }
  const ds = model.dataset(t.id)!;
  if ('error' in d) {
    return { text: `I could not make the ${name} ${noun}: ${d.error}.`, points: [`Write it the way you would explain it, for example "add a column ${name} that is High when ${ds.headers.find((_, c) => ds.types[c] === 'number') ?? 'Sales'} is above 100 else Low", or "create a band column for ${ds.headers.find((_, c) => ds.types[c] === 'number') ?? 'Sales'}: low under 50, medium 50 to 100, high above 100".`], followUps: [], confidence: 0.6 };
  }
  if (ds.headers.some(h => h.toLowerCase() === name.toLowerCase())) {
    return { text: `${t.name} already has a column called ${name}, so I have left it as it is.`, points: [`Ask for it with another name to make a second one, for example "add a column ${name} 2 ...".`], followUps: [], confidence: 0.8 };
  }
  const build: Build = { tableId: t.id, columns: [{ name, formula: d.formula }], measures: [], visuals: [] };
  if (d.numeric) {
    const avg = d.measure ?? { name: `Avg ${name}`, dax: `AVERAGE ( ${colRef(t.name, name)} )`, format: '0.00' };
    build.measures.push({ name: avg.name, formula: avg.dax, format: avg.format, folder: 'Derived' });
    build.visuals.push({ type: 'card', title: avg.name, category: [], values: [{ measure: `@${avg.name}`, label: avg.name }], filters: [], format: { showLegend: false } } as BuildVisual);
  } else {
    const rows = `Count of ${t.name}`;
    build.measures.push({ name: rows, formula: `COUNTROWS ( ${tableRef(t.name)} )`, format: '#,##0', folder: 'Derived' });
    build.visuals.push({ type: 'column', title: `${rows} by ${name}`, category: [{ table: t.id, column: name }], values: [{ measure: `@${rows}`, label: rows }], filters: [], format: {} } as BuildVisual);
  }
  return {
    text: `${name} made as a calculated column on ${t.name}: ${d.how}.`,
    points: [`Formula: ${d.formula}`, d.numeric ? `${build.measures[0].name} averages it, on a card, and it exports to Power BI with the column.` : `A column chart counts the rows in each ${name} value, and it exports to Power BI with the column.`],
    build,
    followUps: [`${d.numeric ? `average ${name}` : 'count'} by ${name === 'New Column' ? 'category' : d.numeric ? groupColumn(ds) ?? 'category' : name}`],
    confidence: 0.9,
  };
}

/** "create a measure average grade per student", "make a measure attrition rate": the DAX, made and on a card. */
export function measureAsk(asked: string, model: Model): Reply | null {
  const m = MEASURE_ASK.exec(asked.replace(/[?.!]+$/, ''));
  // "a measure of sales by region as a chart" is a chart: the chart readers make it
  if (!m || (/\s(?:by|per\s+each|across)\s/i.test(m[1]) && !/[=(]/.test(m[1])) || chartNamed(m[1])) return null;
  const tables = dataTables(model);
  if (!tables.length) return null;
  let text = m[1].trim();
  let name: string | undefined;
  const named = /^["\u201c']?([^"\u201d'=:]+?)["\u201d']?\s*(?:=|:)\s*(.+)$/.exec(text);
  if (named) { name = title(named[1]); text = named[2]; }
  const draft = rateOrCount(text, tables) ?? daxFromEnglish(model, /^[A-Z]+\s*\(/.test(text) ? text : `measure ${text}`);
  if (!draft || draft.kind !== 'measure') {
    const ds0 = tables[0];
    return { text: `I could not work out the measure "${text}" from the columns of ${ds0.table.name}.`, points: [`Say what to count, add up or divide, for example "create a measure average ${measureColumns(ds0)[0] ?? 'Sales'}", "create a measure share of rows where ${groupColumn(ds0) ?? 'Category'} is ...", or write the DAX: "create a measure My Measure = SUM ( ${colRef(ds0.table.name, measureColumns(ds0)[0] ?? 'Sales')} )".`], followUps: [], confidence: 0.6 };
  }
  const finalName = name ?? title(text.replace(/^(?:the|a|an)\s+/i, '').replace(/_/g, ' '));
  const ds = tables.find(d => d.table.id === draft.tableId) ?? tables[0];
  const fmt = draft.format === 'percent' ? '0.0%' : draft.format === 'whole' ? '#,##0' : '#,##0.00';
  const probe = { id: '__ask_probe', name: finalName, tableId: ds.table.id, formula: draft.dax, format: fmt } as Measure;
  let value = '';
  try { const v = model.evalMeasure(probe, []); if (!isError(v) && typeof v === 'number') value = draft.format === 'percent' ? `${(v * 100).toFixed(1)}%` : fmt === '#,##0' ? Math.round(v).toLocaleString('en-US') : v.toLocaleString('en-US', { maximumFractionDigits: 2 }); } catch { /* shown without its value */ }
  const group = groupColumn(ds);
  const build: Build = {
    tableId: ds.table.id,
    columns: [],
    measures: [{ name: finalName, formula: draft.dax, format: fmt, folder: 'KPIs' }],
    visuals: [
      { type: 'card', title: finalName, category: [], values: [{ measure: `@${finalName}`, label: finalName }], filters: [], format: { showLegend: false } } as BuildVisual,
      ...(group ? [{ type: 'column', title: `${finalName} by ${group}`, category: [{ table: ds.table.id, column: group }], values: [{ measure: `@${finalName}`, label: finalName }], filters: [], format: {} } as BuildVisual] : []),
    ],
  };
  return {
    text: `Made the measure ${finalName}${value ? `: it is ${value} over all the data` : ''}.`,
    points: [`${finalName} = ${draft.dax}`, `It is on a card${group ? ` and a column chart by ${group}` : ''}, follows slicers, and exports to Power BI.`].filter(Boolean),
    build,
    followUps: group ? [`${finalName} by ${group}`] : [],
    confidence: 0.9,
  };
}

const YES = /^(?:yes|y|true|1|left|churned|leaver|exited)$/i;
const LEAVE_WORDS = /\b(?:leavers?|left|attrition|churn(?:ed)?|turnover|exits?|resigned|quit)\b/i;

/** "attrition rate", "pass rate", "count of leavers": rows with one value of a column, counted or as a share of all rows. */
interface RateDraft { kind: 'measure'; name: string; dax: string; explain: string; format?: 'percent' | 'whole'; tableId: string; fixes: []; ds: Dataset; col: number; value: string; rate: boolean }
function rateOrCount(text: string, tables: Dataset[]): RateDraft | null {
  const rate = /\b(?:rate|ratio|share|percent(?:age)?|%|proportion)\b/i.test(text);
  const count = /\b(?:count|number|how\s+many|total)\b/i.test(text);
  if (!rate && !count) return null;
  for (const ds of tables) {
    for (let c = 0; c < ds.headers.length; c++) {
      if (ds.types[c] !== 'text' && ds.types[c] !== 'bool') continue;
      const h = ds.headers[c];
      const vals = [...new Set(ds.cols[c].filter(v => !blank(v)).map(v => String(v)))];
      if (vals.length < 2 || vals.length > 30) continue;
      // the value the words name ("pass rate" with Result = Pass), or Yes in a yes/no column the words name
      const lower = ` ${text.toLowerCase()} `;
      let pickV = vals.find(v => v.length >= 3 && new RegExp(`(?<![a-z0-9])${v.toLowerCase().replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(?![a-z0-9])`).test(lower));
      const namesCol = lower.includes(h.toLowerCase()) || (LEAVE_WORDS.test(text) && /attrition|left|churn|exit|status|leaver/i.test(h));
      if (!pickV && namesCol && vals.length === 2) pickV = vals.find(v => YES.test(v));
      if (!pickV) continue;
      const tr = tableRef(ds.table.name), cr = colRef(ds.table.name, h);
      const lit = `"${pickV.replace(/"/g, '""')}"`;
      return rate
        ? { kind: 'measure', name: '', dax: `DIVIDE ( CALCULATE ( COUNTROWS ( ${tr} ), ${cr} = ${lit} ), COUNTROWS ( ${tr} ) )`, explain: `the share of rows where ${h} is ${pickV}`, format: 'percent', tableId: ds.table.id, fixes: [], ds, col: c, value: pickV, rate }
        : { kind: 'measure', name: '', dax: `CALCULATE ( COUNTROWS ( ${tr} ), ${cr} = ${lit} )`, explain: `the rows where ${h} is ${pickV}`, format: 'whole', tableId: ds.table.id, fixes: [], ds, col: c, value: pickV, rate };
    }
  }
  return null;
}

// ── "attrition rate by department as a column chart": a rate measure, charted as asked ──

export function rateChartAsk(asked: string, model: Model): Reply | null {
  const q = asked.replace(/[?.!]+$/, '');
  if (!/\b(?:rate|ratio|share|percent(?:age)?|%|proportion)\b/i.test(q)) return null;
  // a question ("attrition rate by department") is answered by the readers; a chart or a make request builds the measure
  if (!chartNamed(q) && !TREE_WORDS.test(q) && !/^\s*(?:please\s+)?(?:make|create|build|add|draw|plot|chart|graph|visuali[sz]e)\b/i.test(q)) return null;
  const by = /^(.*?)\s+\b(?:by|per|across|for\s+each|split\s+by|broken\s+down\s+by)\b\s+(.+)$/i.exec(q);
  if (!by) return null;
  const phrase = by[1].replace(/^\s*(?:please\s+)?(?:show|make|create|build|draw|plot|give|add|display|chart|graph)\s+(?:me\s+)?(?:(?:a|an|the)\s+)?(?:(?:[\w-]+\s+){0,3}(?:chart|graph|plot|tree|map|visual|table|matrix)\s+(?:of|for|showing)\s+)?/i, '').trim();
  const tables = dataTables(model);
  const r = rateOrCount(phrase, tables);
  if (!r || !r.rate) return null;
  const ds = r.ds;
  const lowerBy = by[2].toLowerCase();
  const dims = ds.headers
    .map((h, c) => ({ h, c, at: lowerBy.search(new RegExp(`(?<![a-z0-9])${h.toLowerCase().replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(?![a-z0-9])`)) }))
    .filter(x => x.at >= 0 && x.c !== r.col).sort((a, b) => a.at - b.at);
  if (!dims.length) return null;
  const type: VisualType = (TREE_WORDS.test(q) ? 'decomposition' : chartNamed(q)) ?? 'column';
  const name = title(phrase.replace(/^(?:the|a|an)\s+/i, ''));
  const fieldDims = type === 'decomposition' || type === 'matrix' || type === 'table' ? dims : dims.slice(0, type === 'stackedColumn' || type === 'heatmap' ? 2 : 1);
  const v: BuildVisual = {
    type, title: `${name} by ${fieldDims.map(d => d.h).join(type === 'decomposition' ? ' → ' : ' and ')}`,
    category: (type === 'decomposition' || type === 'table' ? fieldDims : fieldDims.slice(0, 1)).map(d => ({ table: ds.table.id, column: d.h })),
    ...(fieldDims.length > 1 && type !== 'decomposition' && type !== 'table' ? { series: { table: ds.table.id, column: fieldDims[1].h } } : {}),
    values: [{ measure: `@${name}`, label: name }], filters: [], format: {},
  } as BuildVisual;
  // the rate in each group of the first field, worked out here for the answer
  const target = ds.cols[r.col], g = ds.cols[dims[0].c];
  const acc = new Map<string, [number, number]>();
  let hit = 0;
  for (let i = 0; i < ds.rowCount; i++) {
    const yes = String(target[i] ?? '') === r.value ? 1 : 0;
    hit += yes;
    if (blank(g[i])) continue;
    const a = acc.get(String(g[i])) ?? [0, 0]; a[0] += yes; a[1]++; acc.set(String(g[i]), a);
  }
  const pct = (x: number) => `${(x * 100).toFixed(1)}%`;
  // "where OverTime is Yes" reads better than "in Yes"
  const flagLike = [...acc.keys()].every(k => /^(?:yes|no|y|n|true|false|0|1)$/i.test(k));
  const groups = [...acc].map(([k, [y, n]]) => ({ k: flagLike ? `${dims[0].h} = ${k}` : k, rate: y / n, y, n })).sort((a, b) => b.rate - a.rate);
  const all = hit / Math.max(1, ds.rowCount);
  return {
    text: groups.length >= 2
      ? `${name} is highest in ${groups[0].k} at ${pct(groups[0].rate)} (${groups[0].y} of ${groups[0].n}) and lowest in ${groups[groups.length - 1].k} at ${pct(groups[groups.length - 1].rate)}, against ${pct(all)} overall.`
      : `${name} is ${pct(all)} overall.`,
    points: [
      `By ${dims[0].h}: ${groups.slice(0, 8).map(x => `${x.k} ${pct(x.rate)}`).join(', ')}.`,
      `${name} = ${r.dax}, the share of rows where ${ds.headers[r.col]} is ${r.value}. It is a measure, so the ${SAY[type] ?? 'chart'} follows slicers and exports to Power BI.`,
    ],
    build: { tableId: ds.table.id, columns: [], measures: [{ name, formula: r.dax, format: '0.0%', folder: 'KPIs' }], visuals: [v] },
    followUps: [`what drives ${name}?`],
    confidence: 0.92,
  };
}

/** The chart the question names, kept: a key influencers visual, a histogram from the rows, one table of every field named. */
export function honourChart(asked: string, r: Reply, model: Model): Reply {
  const type = TREE_WORDS.test(asked) ? 'decomposition' : chartNamed(asked);
  if (!type) return r;
  // a histogram or box plot reads the rows themselves: the plain visual is the one to make, not a card of the total
  if ((type === 'histogram' || type === 'boxPlot') && r.visual?.type === type && r.build && !r.build.visuals.some(v => v.type === type)) r.build = undefined;
  // "a table of student_id, category and grade": one table with every field, not one table a field
  if ((type === 'table' || type === 'matrix') && r.build && r.build.visuals.filter(v => v.type === type).length > 1) {
    const vs = r.build.visuals.filter(v => v.type === type);
    const cats = vs.flatMap(v => v.category).filter((c, i, a) => a.findIndex(x => x.table === c.table && x.column === c.column) === i);
    const vals = vs.flatMap(v => v.values).filter((c, i, a) => a.findIndex(x => (x.measure ?? x.column) === (c.measure ?? c.column)) === i);
    r.build = { ...r.build, visuals: [{ ...vs[0], category: cats, values: vals, title: `${[...cats.map(c => c.column), ...vals.map(v => v.label ?? v.measure?.replace(/^@/, '') ?? v.column)].join(', ')}` }] };
  }
  // "make a key influencers visual for attrition": the visual, analysing the column named, explained by the others
  if (type === 'keyInfluencers' && !r.visual && !r.build?.visuals.some(v => v.type === 'keyInfluencers')) {
    const tables = dataTables(model);
    const ds = tables[0];
    if (ds) {
      const lower = ` ${asked.toLowerCase()} `;
      const named = ds.headers.filter(h => lower.includes(h.toLowerCase()));
      const lv = rateOrCount(`rate ${asked}`, tables);
      const target = named[0] ?? (lv ? ds.headers[lv.col] : undefined);
      if (target) {
        const explain: string[] = [];
        for (let i = 0; i < 8; i++) { const g = groupColumn(ds, [target, ...explain]); if (!g) break; explain.push(g); }
        for (const h of measureColumns(ds)) if (explain.length < 10 && h !== target) explain.push(h);
        r.visual = { type: 'keyInfluencers', title: `Key influencers of ${target}`, category: explain.map(h => ({ table: ds.table.id, column: h })), values: [{ table: ds.table.id, column: target }], filters: [], format: {} };
      }
    }
  }
  return r;
}
