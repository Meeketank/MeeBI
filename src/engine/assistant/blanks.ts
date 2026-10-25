// Diagnostic assistant for questions about blank, empty, null or missing cells and columns.
// Analyzes why cells/columns are blank, evaluates missingness percentage, checks cross-column
// correlations (e.g. Discount is blank when Order Type is Standard), detects trailing empty rows,
// and explains domain-specific root causes with actionable fixes.

import type { Model } from '../model';
import type { Reply, AskContext } from './types';

const BLANK_WORDS = /\b(blank|empty|null|missing|unfilled|n\/a|unassigned|unrecorded|no\s+values?|values?\s+missing)\b/i;
const WHY_WORDS = /\b(why|explain|reason|reasons|cause[ds]?|causes|how\s+come|what\s+happened|check|tell\s+me\s+about|what('?s|\s+is)\s+with|indicates?|means?|meaning|signif(?:y|ies)|stands?\s+for|represents?)\b/i;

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
}

/** Check if question is asking why cell(s) or column(s) are blank/missing. */
export function isBlankQuestion(asked: string, q: string): boolean {
  const s = `${asked} ${q}`.toLowerCase();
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
  const matched = findTargetColumn(asked, q, model);
  const stats = matched ? analyzeColumnBlanks(matched.table, matched.column, model) : findMostProminentBlanks(model);

  if (!stats) {
    return {
      text: 'I checked your open tables and found no blank or missing cells. All columns are fully populated.',
      points: [
        'Checked all tables in this workbook for empty, null or blank entries.',
        'If you are looking at an unpopulated row at the bottom of a sheet, you can start typing to add new data.',
      ],
      followUps: ['summarise this data', 'overview of data quality'],
      confidence: 0.9,
    };
  }

  return formatBlankDiagnosis(stats, model);
}

function findTargetColumn(asked: string, q: string, model: Model): { table: { id: string; name: string }; column: string } | null {
  const text = `${asked} ${q}`.toLowerCase();

  // Check all tables and columns
  const candidates: { table: { id: string; name: string }; column: string; len: number }[] = [];
  for (const t of model.wb.tables) {
    const ds = model.dataset(t.id);
    if (!ds) continue;
    for (const h of ds.headers) {
      const hLower = h.toLowerCase().trim();
      if (hLower.length >= 2 && text.includes(hLower)) {
        candidates.push({ table: { id: t.id, name: t.name }, column: h, len: hLower.length });
      }
    }
  }

  if (candidates.length) {
    // Pick the longest matching column name (e.g. "Shipping Cost" over "Cost")
    candidates.sort((a, b) => b.len - a.len);
    return candidates[0];
  }

  return null;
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
  };
}

function findMostProminentBlanks(model: Model): BlankColStats | null {
  const allStats: BlankColStats[] = [];
  for (const t of model.wb.tables) {
    const ds = model.dataset(t.id);
    if (!ds) continue;
    for (const h of ds.headers) {
      const s = analyzeColumnBlanks({ id: t.id, name: t.name }, h, model);
      if (s && s.blankCount > 0) allStats.push(s);
    }
  }

  if (!allStats.length) return null;
  // Pick the one with the highest blank percentage (or highest count)
  allStats.sort((a, b) => b.blankCount - a.blankCount);
  return allStats[0];
}

function formatBlankDiagnosis(stats: BlankColStats, _model: Model): Reply {
  const { table, column, totalRows, blankCount, blankPct, type, isEntireRowEmptyCount, correlations } = stats;

  if (blankCount === 0) {
    return {
      text: `Column "${column}" in table "${table.name}" has no blank cells. All ${totalRows.toLocaleString()} rows are completely filled in.`,
      points: [
        `Checked every row in ${table.name}.${column}.`,
        'Every cell contains a valid value.',
      ],
      followUps: [`overview of ${column}`, `distribution of ${column}`],
      confidence: 0.95,
    };
  }

  const headline = `In "${table.name}", column "${column}" has ${blankCount.toLocaleString()} blank cell${blankCount === 1 ? '' : 's'} (${blankPct}% of ${totalRows.toLocaleString()} total rows).`;
  const points: string[] = [];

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
    points.push(`The blanks are not tied to one group: across ${stats.checked.slice(0, 4).join(', ')}, each group holds about the same share of the blanks as of the rows.`);
  }
  const f2 = (n: number) => (Math.abs(n) >= 100 ? Math.round(n).toLocaleString('en-US') : n.toFixed(1));
  if (stats.compare) {
    const { column: mc, blankAvg, filledAvg } = stats.compare;
    const diff = filledAvg ? (blankAvg - filledAvg) / Math.abs(filledAvg) : 0;
    points.push(`Rows with a blank ${column} average ${f2(blankAvg)} ${mc}, against ${f2(filledAvg)} where ${column} is filled${Math.abs(diff) >= 0.05 ? ` (${diff < 0 ? 'lower' : 'higher'} by ${Math.abs(diff * 100).toFixed(0)}%), so the blank rows are a different group, not random gaps` : ', so the blank rows look like the rest'}.`);
  }
  if (type === 'number') points.push(`A blank is not a zero: averages and totals of ${column} count only the ${stats.filledCount.toLocaleString('en-US')} filled rows, and a visual shows the blank rows under (Blank).`);

  // 3. Domain & field semantics
  const colLower = column.toLowerCase();
  if (/discount|promo|coupon|voucher|rebate|markdown/i.test(colLower)) {
    points.push('Domain context: Discount fields are commonly left blank when a transaction was sold at standard price with no promotional discount applied (equivalent to 0).');
  } else if (/phone|fax|email|address2|suite|apt|notes|comments|middle|secondary|extension/i.test(colLower)) {
    points.push('Domain context: This is an optional contact or narrative field. Form submitters and data entry clerks typically leave optional details unfilled.');
  } else if (/postal|postcode|zip|zipcode/i.test(colLower)) {
    points.push('Domain context: In international datasets (like Global Superstore), Postal Code is only recorded for specific regions (such as United States orders, ~80% blanks elsewhere), or left blank when local address standards do not require postal codes.');
  } else if (/ship|delivery|shipped|delivered|return|returned|cancel|refund|completion|end\s*date/i.test(colLower)) {
    points.push('Domain context: Lifecycle and milestone fields are only populated when the event occurs. In-flight, pending, or non-applicable transactions naturally have blank cells here.');
  } else if (/level|grade|score|test|rating|result|assess/i.test(colLower)) {
    points.push(`Most likely meaning: no ${column} was recorded for these rows, for example the test or assessment was not taken, so treat a blank as "not assessed", not as the lowest level.`);
  } else if (type === 'number') {
    points.push('If a blank stands for none (no discount, no units), replace it with 0; if it means not recorded, leave it blank so averages stay right.');
  } else if (type === 'date') {
    points.push('Data type note: In date columns, blank values signify uncompleted milestones, ongoing periods, or unrecorded dates.');
  } else {
    points.push('Data source reason: Blanks typically originate from null values in the database, optional columns in the source spreadsheet, or left joins where no matching record was found.');
  }

  // 4. Actionable solutions
  const actions: string[] = [
    `To fill these blanks: open Data Doctor from the Data view, or use transform to replace blanks in "${column}" with ${type === 'number' ? '0' : '"None" or "Standard"'}.`,
    `In DAX or Excel formulas: use COALESCE([${column}], ${type === 'number' ? '0' : '"None"'}) or IF(ISBLANK([@${column}]), ${type === 'number' ? '0' : '"None"'}, [@${column}]) to handle blanks gracefully.`,
    `In filters: apply a visual or page filter on "${column} is not blank" if your analysis only applies to filled records.`,
  ];

  return {
    text: headline,
    points,
    actions,
    followUps: [
      `fill blank values in ${column}`,
      `show rows where ${column} is blank`,
      `count of non-blank ${column}`,
    ],
    confidence: 0.95,
  };
}
