// Diagnostic assistant for questions about blank, empty, null or missing cells and columns.
// Analyzes why cells/columns are blank, evaluates missingness percentage, checks cross-column
// correlations (e.g. Discount is blank when Order Type is Standard), detects trailing empty rows,
// and explains domain-specific root causes with actionable fixes.

import type { Model } from '../model';
import type { Reply, AskContext } from './types';

const BLANK_WORDS = /\b(blank|empty|null|missing|unfilled|n\/a|unassigned|unrecorded|no\s+values?|values?\s+missing)\b/i;
const WHY_WORDS = /\b(why|explain|reason|reasons|cause[ds]?|causes|how\s+come|what\s+happened|check|tell\s+me\s+about|what('?s|\s+is)\s+with|indicates?|means?|meaning|signif(?:y|ies)|stands?\s+for|represents?|denotes?|implies?|describes?)\b/i;

interface BlankColStats {
  table: { id: string; name: string };
  column: string;
  totalRows: number;
  blankCount: number;
  filledCount: number;
  blankPct: number;
  type: string;
  isEntireRowEmptyCount: number;
  correlations: { otherCol: string; value: string; count: number; pctOfBlanks: number; pctOfAll?: number }[];
  /** the main number column, averaged where this column is blank and where it is filled */
  compare?: { column: string; blankAvg: number; filledAvg: number };
  /** columns checked for a group the blanks gather in */
  checked: string[];
  statusEvidence: string[];
}

/** Check if question is asking why cell(s) or column(s) are blank/missing. */
export function isBlankQuestion(asked: string, q: string): boolean {
  // Listing, counting, filtering and changing blanks are different operations.
  if (/^\s*(?:please\s+)?(?:show|list|count|how many|fill|replace|remove|delete|filter|make|create|build|plot|calculate|sum|average)\b/i.test(asked)) return false;
  const s = `${asked} ${q}`.toLowerCase();
  if (BLANK_WORDS.test(s) && /\bwhat\s+(?:does|do|can|would)\b.*\b(?:show|showcase|tell|suggest|imply)\b/i.test(s)) return true;
  if (WHY_WORDS.test(s) && BLANK_WORDS.test(s)) return true;
  if (/\bwhy\s+(?:is|are|do|did|does|was|were)\s+.*(blank|empty|missing|null)\b/i.test(s)) return true;
  if (/\bwhy\s+are\s+blank\s+values\b/i.test(s)) return true;
  if (/\b(?:why|how\s+come)\s+(?:is\s+)?(?:that|this|the)?\s*(?:cell|row|column)\s*(?:is\s+)?(?:blank|empty)\b/i.test(s)) return true;
  if (/\b(blank|empty|null|missing)\s+(?:cells?|values?|data|rows?|entries)\s*(?:in|for|why)\b/i.test(s)) return true;
  return false;
}

/** Analyze why a cell or column has blank values and provide diagnostic explanation. */
export function aboutBlanks(asked: string, q: string, model: Model, _ctx: AskContext = {}): Reply | null {
  if (!isBlankQuestion(asked, q)) return null;

  const tables = model.wb.tables;
  if (!tables.length) return null;

  // 1. Identify which column or table the user is asking about
  const candidates = findTargetColumns(asked, q, model);
  if (candidates.length > 1) return chooseColumn(candidates);
  const matched = candidates[0];
  const unnamed = words(asked).split(' ').filter(w => !new Set(
    'what why how does do is are was were can would the a an this that such in for of my our all some these those blank blanks empty missing null values value variable variables cells cell rows row columns column data sheet table workbook mean means meaning show shows showcase tell explain check about please there'.split(' ')
  ).has(w));
  if (!matched && unnamed.length) {
    return chooseColumn(allColumns(model), 'I could not identify the field you named. Which column do you mean?');
  }
  const stats = matched ? analyzeColumnBlanks(matched.table, matched.column, model) : findMostProminentBlanks(model);
  if (!stats) {
    return {
      text: matched ? `There are no readable rows in "${matched.table.name}" to check "${matched.column}".`
        : 'I found no blank cells in the table rows I could inspect.',
      points: ['A blank check does not validate the contents of filled cells.'],
      followUps: ['overview of data quality'], confidence: 0.9,
    };
  }
  const reply = formatBlankDiagnosis(stats, model);
  const source = model.wb.tables.find(t => t.id === stats.table.id);
  if (source?.big && source.big.rows > stats.totalRows) {
    reply.text = `Preview only: ${reply.text}`;
    reply.caveats = [...(reply.caveats ?? []), `Inspected ${stats.totalRows.toLocaleString('en-US')} preview rows out of ${source.big.rows.toLocaleString('en-US')} rows. These counts and patterns do not describe the full table.`];
  }
  if (!matched) reply.points.unshift(`No specific column was identified; this checks "${stats.column}", the column with the most blanks.`);
  return reply;
}

type TargetColumn = { table: { id: string; name: string }; column: string };
const words = (s: string) => s.toLowerCase().replace(/[_-]+/g, ' ').replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim();

function allColumns(model: Model): TargetColumn[] {
  return model.wb.tables.flatMap(t => (model.dataset(t.id)?.headers ?? []).map(column => ({ table: { id: t.id, name: t.name }, column })));
}

// Only repair a single edit or adjacent transposition in a word of at least four letters.
// In particular, an absent "Churn Rate" must not silently become "Churn Date".
function nearWord(a: string, b: string): boolean {
  if (a === b) return true;
  if (Math.min(a.length, b.length) < 4 || Math.abs(a.length - b.length) > 1) return false;
  if (a.length === b.length) {
    const diffs = [...a].flatMap((c, i) => c === b[i] ? [] : [i]);
    return diffs.length === 2 && diffs[1] === diffs[0] + 1 && a[diffs[0]] === b[diffs[1]] && a[diffs[1]] === b[diffs[0]];
  }
  const [short, long] = a.length < b.length ? [a, b] : [b, a];
  return [...long].some((_, i) => long.slice(0, i) + long.slice(i + 1) === short);
}

function findTargetColumns(asked: string, _q: string, model: Model): TargetColumn[] {
  const text = ` ${words(asked)} `;
  let columns = allColumns(model);
  const namedTables = model.wb.tables.filter(t => text.includes(` ${words(t.name)} `));
  if (namedTables.length === 1) columns = columns.filter(c => c.table.id === namedTables[0].id);
  const exact = columns.filter(c => text.includes(` ${words(c.column)} `));
  if (exact.length) {
    const longest = Math.max(...exact.map(c => words(c.column).length));
    return exact.filter(c => words(c.column).length === longest);
  }
  const tokens = words(asked).split(' ');
  return columns.filter(c => {
    const heading = words(c.column).split(' ');
    return tokens.some((_, i) => heading.every((w, j) => nearWord(tokens[i + j] ?? '', w)));
  });
}

function chooseColumn(columns: TargetColumn[], text = 'That field appears in more than one table. Which one should I check?'): Reply {
  return {
    text, points: ['I have not substituted another field or calculated a rate.'], confidence: 0.5,
    choices: columns.slice(0, 8).map(c => ({ label: `${c.table.name}.${c.column}`, ask: `Explain blank values in ${c.column} in table ${c.table.name}` })),
    followUps: [],
  };
}

function analyzeColumnBlanks(table: { id: string; name: string }, column: string, model: Model): BlankColStats | null {
  const ds = model.dataset(table.id);
  if (!ds) return null;
  const colIdx = ds.headers.findIndex(h => h.toLowerCase() === column.toLowerCase());
  if (colIdx < 0) return null;

  const colData = ds.cols[colIdx] ?? [];
  const totalRows = ds.rowCount;
  if (totalRows === 0) return null;

  let blankCount = 0;
  const blankRowIndices = new Set<number>();

  for (let r = 0; r < totalRows; r++) {
    const val = colData[r];
    if (val === null || val === undefined || (typeof val === 'string' && val.trim() === '')) {
      blankCount++;
      blankRowIndices.add(r);
    }
  }

  // Check how many blank rows are entirely empty across all columns
  let isEntireRowEmptyCount = 0;
  for (const r of blankRowIndices) {
    let allBlank = true;
    for (let c = 0; c < ds.headers.length; c++) {
      const v = ds.cols[c]?.[r];
      if (v !== null && v !== undefined && String(v).trim() !== '') {
        allBlank = false;
        break;
      }
    }
    if (allBlank) isEntireRowEmptyCount++;
  }

  // Cross-column correlation analysis
  const correlations: { otherCol: string; value: string; count: number; pctOfBlanks: number; pctOfAll?: number }[] = [];
  const checked: string[] = [];
  if (blankCount > 0 && blankCount < totalRows) {
    for (let c = 0; c < ds.headers.length; c++) {
      if (c === colIdx) continue;
      const otherHeader = ds.headers[c];
      const counts = new Map<string, number>();
      const all = new Map<string, number>();
      for (let r = 0; r < totalRows; r++) {
        const val = ds.cols[c]?.[r];
        if (val === null || val === undefined || String(val).trim() === '') continue;
        const s = String(val).trim();
        all.set(s, (all.get(s) ?? 0) + 1);
        if (blankRowIndices.has(r)) counts.set(s, (counts.get(s) ?? 0) + 1);
      }
      // a column of a few groups only (not an id or an amount)
      if (all.size < 2 || all.size > 30) continue;
      checked.push(otherHeader);
      // a group holds far more of the blanks than of the rows: the blanks follow it
      for (const [valStr, count] of counts.entries()) {
        const pct = Math.round((count / blankCount) * 100);
        const pctAll = Math.round(((all.get(valStr) ?? 0) / totalRows) * 100);
        if (pct >= 40 && count >= 2 && pct >= pctAll * 1.5) correlations.push({ otherCol: otherHeader, value: valStr, count, pctOfBlanks: pct, pctOfAll: pctAll });
      }
    }
  }

  // Sort correlations by how much more often the blanks fall in the group than the rows do
  correlations.sort((a, b) => b.pctOfBlanks / Math.max(1, b.pctOfAll ?? 1) - a.pctOfBlanks / Math.max(1, a.pctOfAll ?? 1));

  // the main number column where this one is blank and where it is filled ("grade 65 without a math_level, 77 with one")
  let compare: BlankColStats['compare'];
  const nums = ds.headers.map((h, c) => ({ h, c })).filter(x => x.c !== colIdx && ds.types[x.c] === 'number' && !/\b(?:id|code|row|zip|postal|year|date)\b|_id$|id$|date$/i.test(x.h));
  const pref = [/sales|revenue|amount/i, /profit/i, /grade|score|marks?|result/i, /income|salary|pay|cost|price/i];
  const main = nums.sort((a, b) => { const r = (h: string) => { const i = pref.findIndex(re => re.test(h)); return i < 0 ? pref.length : i; }; return r(a.h) - r(b.h); })[0];
  if (main && blankCount > 0 && blankCount < totalRows) {
    let bs = 0, bn = 0, fs = 0, fn = 0;
    for (let r = 0; r < totalRows; r++) {
      const v = ds.cols[main.c]?.[r];
      if (typeof v !== 'number' || !Number.isFinite(v)) continue;
      if (blankRowIndices.has(r)) { bs += v; bn++; } else { fs += v; fn++; }
    }
    if (bn && fn) compare = { column: main.h, blankAvg: bs / bn, filledAvg: fs / fn };
  }

  const statusEvidence: string[] = [];
  if (blankCount > 0 && /churn.*date|date.*churn|cancel.*date|date.*cancel|termination.*date|date.*leaving/i.test(column)) {
    for (let c = 0; c < ds.headers.length; c++) {
      if (c === colIdx || !/\bstatus\b/i.test(ds.headers[c].replace(/_/g, ' '))) continue;
      const counts = new Map<string, number>();
      for (const r of blankRowIndices) {
        const v = ds.cols[c]?.[r];
        const label = v == null || String(v).trim() === '' ? '(Blank)' : String(v).trim();
        counts.set(label, (counts.get(label) ?? 0) + 1);
      }
      if (counts.size <= 12) statusEvidence.push(`Among rows with no ${column}, ${ds.headers[c]} records: ${[...counts].map(([v, n]) => `${v}: ${n.toLocaleString('en-US')}`).join(', ')}.`);
    }
  }
  return {
    table,
    column: ds.headers[colIdx],
    totalRows,
    blankCount,
    filledCount: totalRows - blankCount,
    blankPct: Math.round((blankCount / totalRows) * 1000) / 10,
    type: ds.types[colIdx] ?? 'string',
    isEntireRowEmptyCount,
    correlations: correlations.slice(0, 3),
    compare,
    checked,
    statusEvidence,
  };
}

function findMostProminentBlanks(model: Model): BlankColStats | null {
  // Count once per column, then run the more expensive cross-column diagnosis only once.
  let target: TargetColumn | undefined;
  let most = 0;
  for (const table of model.wb.tables) {
    const ds = model.dataset(table.id);
    if (!ds) continue;
    ds.headers.forEach((column, c) => {
      let count = 0;
      for (let r = 0; r < ds.rowCount; r++) {
        const v = ds.cols[c]?.[r];
        if (v == null || (typeof v === 'string' && v.trim() === '')) count++;
      }
      if (count > most) { most = count; target = { table, column }; }
    });
  }
  return target ? analyzeColumnBlanks(target.table, target.column, model) : null;
}

function formatBlankDiagnosis(stats: BlankColStats, _model: Model): Reply {
  const { table, column, totalRows, blankCount, blankPct, type, isEntireRowEmptyCount, correlations } = stats;

  if (blankCount === 0) {
    return {
      text: `Column "${column}" in table "${table.name}" has no blank cells. All ${totalRows.toLocaleString()} rows are completely filled in.`,
      points: [
        `Checked every inspected row in ${table.name}.${column}.`,
        'Filled cells may still contain errors or invalid values; this check only tests for blanks.',
      ],
      followUps: [`overview of ${column}`, `distribution of ${column}`],
      confidence: 0.95,
    };
  }

  const headline = `In "${table.name}", column "${column}" has ${blankCount.toLocaleString()} blank cell${blankCount === 1 ? '' : 's'} (${blankPct}% of ${totalRows.toLocaleString()} total rows).`;
  const points: string[] = [...stats.statusEvidence];

  // 1. Entire empty rows detection
  if (isEntireRowEmptyCount > 0) {
    points.push(`${isEntireRowEmptyCount.toLocaleString()} of these blank cells are in completely empty rows. This often happens when blank trailing rows at the bottom of an Excel sheet or CSV were imported.`);
  }

  // 2. Correlation with other columns
  if (correlations.length > 0) {
    const primary = correlations[0];
    points.push(`Pattern detected: ${primary.pctOfBlanks}% of the blanks in "${column}" occur when "${primary.otherCol}" is "${primary.value}" (${primary.count.toLocaleString()} rows). This indicates that ${column} may be conditional on that status or category.`);
    if (correlations.length > 1) {
      const secondary = correlations[1];
      points.push(`Another correlation: ${secondary.pctOfBlanks}% of blanks coincide with "${secondary.otherCol}" = "${secondary.value}".`);
    }
  }

  else if (stats.checked.length) {
    points.push(`No concentration met the diagnostic threshold in ${stats.checked.slice(0, 4).join(', ')}. This does not establish that the blanks are random.`);
  }
  const f2 = (n: number) => (Math.abs(n) >= 100 ? Math.round(n).toLocaleString('en-US') : n.toFixed(1));
  if (stats.compare) {
    const { column: mc, blankAvg, filledAvg } = stats.compare;
    const diff = filledAvg ? (blankAvg - filledAvg) / Math.abs(filledAvg) : 0;
    points.push(`Rows with a blank ${column} average ${f2(blankAvg)} ${mc}, against ${f2(filledAvg)} where ${column} is filled${Math.abs(diff) >= 0.05 ? ` (${diff < 0 ? 'lower' : 'higher'} by ${Math.abs(diff * 100).toFixed(0)}%), an observed difference that does not establish why values are missing` : ', a similar average that does not prove the blanks are random'}.`);
  }
  if (type === 'number') points.push(`A blank is not a zero: averages and totals of ${column} count only the ${stats.filledCount.toLocaleString('en-US')} filled rows, and a visual shows the blank rows under (Blank).`);

  // 3. Domain & field semantics
  const colLower = column.toLowerCase();
  if (/churn.*date|date.*churn|cancel.*date|date.*cancel|termination.*date|date.*leaving/i.test(colLower)) {
    points.push('A blank means no event date is recorded. It may indicate an active subscription or an event whose date was not captured. The date alone cannot prove which interpretation is correct.');
    points.push('Check a separate status field and the source data definition before classifying these records as active or churned. A missing date is not a 0% churn rate.');
  } else if (/discount|promo|coupon|voucher|rebate|markdown/i.test(colLower)) {
    points.push('Domain context: Discount fields are commonly left blank when a transaction was sold at standard price with no promotional discount applied (but this must be confirmed before treating them as 0).');
  } else if (/phone|fax|email|address2|suite|apt|notes|comments|middle|secondary|extension/i.test(colLower)) {
    points.push('Possible explanation: contact or narrative details may be optional or may not have been captured. Check the source definition before treating this field as optional.');
  } else if (/postal|postcode|zip|zipcode/i.test(colLower)) {
    points.push('Possible explanation: postal codes may be missing from the source or may not apply to some regions. Check the actual country and address records; the column name alone cannot establish why.');
  } else if (/ship|delivery|shipped|delivered|return|returned|cancel|refund|completion|end\s*date/i.test(colLower)) {
    points.push('Possible explanation: a lifecycle event may be pending, not applicable, or recorded without its details. Confirm with a separate status field and the source definition.');
  } else if (/level|grade|score|test|rating|result|assess/i.test(colLower)) {
    points.push(`No ${column} was recorded for these rows. An assessment may not have occurred, or its result may not have been captured. Do not treat a blank as the lowest score or assume it means "not assessed" without confirmation.`);
  } else if (type === 'number') {
    points.push('If a blank stands for none (no discount, no units), replace it with 0; if it means not recorded, leave it blank so averages stay right.');
  } else if (type === 'date') {
    points.push('Data type note: In date columns, blank values signify uncompleted milestones, ongoing periods, or unrecorded dates.');
  } else {
    points.push('Data source reason: Blanks typically originate from null values in the database, optional columns in the source spreadsheet, or left joins where no matching record was found.');
  }

  // 4. Actionable solutions
  const actions: string[] = [
    `Inspect rows where "${column}" is blank and compare them with the source data and any status field.`,
    'Keep missing values separate from zero, false and not applicable. Only replace them when the data definition confirms the replacement.',
    `Use a filter on "${column} is not blank" only when excluding missing records is appropriate for the question.`,
  ];

  return {
    text: headline,
    points,
    actions,
    followUps: [
      `why is ${column} missing`,
      `show rows where ${column} is blank`,
      `count of non-blank ${column}`,
    ],
    caveats: ['Counts describe recorded cells. Possible explanations are hypotheses, not verified business rules.'],
    confidence: 0.85,
  };
}

