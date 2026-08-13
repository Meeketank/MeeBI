// ============================================================================
// metricEngine.ts
// ----------------------------------------------------------------------------
// A single, generic engine for turning "pick a column, aggregate it, combine
// it with other columns using math" into a number (for KPIs) or a series of
// numbers (for charts / waterfalls).
//
// This replaces all the hard-coded column-name guessing
// (`h.toLowerCase().includes('drawalsincurrent')` etc.) that made the old
// waterfall / KPI code brittle and "random looking". Every chart type now
// consumes the exact same MetricExpression shape, so anything possible for a
// KPI card is possible for a waterfall step or a chart series.
// ============================================================================

export type AggFunc = 'sum' | 'avg' | 'count' | 'min' | 'max';
export type MathOp = '+' | '-' | '*' | '/';
export type TermKind = 'column' | 'constant' | 'widgetRef';

/** One operand in an expression: either a column aggregate, a literal
 * number, or a reference to another KPI widget's computed value. */
export interface MetricTerm {
  id: string;
  kind: TermKind;
  column?: string;      // used when kind === 'column'
  aggFunc?: AggFunc;     // used when kind === 'column'
  constant?: number;     // used when kind === 'constant'
  refWidgetId?: string;  // used when kind === 'widgetRef'
}

/** terms[0] (operators[0]) terms[1] (operators[1]) terms[2] ...
 * Evaluated strictly left-to-right (no operator precedence) so it behaves
 * exactly like typing it into a calculator top to bottom. */
export interface MetricExpression {
  terms: MetricTerm[];
  operators: MathOp[];      // length === terms.length - 1
  scalePercent?: boolean;   // multiply final result by 100 (e.g. weighted-rate results)
}

export interface SeriesDef {
  id: string;
  label: string;
  expression: MetricExpression;
}

export interface WaterfallStepDef {
  id: string;
  label: string;
  /** 'total'  -> an absolute anchor point (e.g. Opening / Closing balance),
   *              resets the running total to this value.
   *  'delta'  -> a movement (e.g. Drawals +, Repayments -), added to the
   *              running total to produce a floating bar. */
  kind: 'total' | 'delta';
  expression: MetricExpression;
}

export interface WaterfallPoint {
  label: string;
  kind: 'total' | 'delta';
  value: number;
  rangeStart: number;
  rangeEnd: number;
  isIncrease: boolean;
}

export type WidgetValueResolver = (widgetId: string) => number;

// ---------------------------------------------------------------------------
// Numeric parsing — handles "7,66,70,235", "₹1,200", "8.4%", "(500)" etc.
// Deliberately does NOT guess or rescale magnitude; a column means whatever
// its raw values say.
// ---------------------------------------------------------------------------
export const jsDateToExcelSerial = (date: Date): number => {
  const returnDateTime = date.getTime();
  const excelEpoch = Date.UTC(1899, 11, 30);
  const msPerDay = 24 * 60 * 60 * 1000;
  return (returnDateTime - excelEpoch) / msPerDay;
};

const parseCustomDateString = (s: string): Date | null => {
  const clean = s.replace(/[^a-zA-Z0-9-]/g, '').trim();
  const months = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
  
  // Match DD-MMM-YYYY or D-MMM-YYYY
  const dmyMatch = clean.match(/^(\d{1,2})-([a-zA-Z]{3})-(\d{4})$/);
  if (dmyMatch) {
    const day = parseInt(dmyMatch[1], 10);
    const month = months.indexOf(dmyMatch[2].toLowerCase());
    const year = parseInt(dmyMatch[3], 10);
    if (month !== -1) return new Date(Date.UTC(year, month, day));
  }

  // Match MMM-YY (e.g. Jan-26)
  const myMatch = clean.match(/^([a-zA-Z]{3})-(\d{2})$/);
  if (myMatch) {
    const month = months.indexOf(myMatch[1].toLowerCase());
    let year = parseInt(myMatch[2], 10);
    year += year < 50 ? 2000 : 1900;
    if (month !== -1) return new Date(Date.UTC(year, month, 1));
  }

  // Match Q1-26 or Q1
  const qyMatch = clean.match(/^q([1-4])-?(\d{2})$/i);
  if (qyMatch) {
    const quarter = parseInt(qyMatch[1], 10);
    let year = parseInt(qyMatch[2], 10);
    year += year < 50 ? 2000 : 1900;
    const month = (quarter - 1) * 3;
    return new Date(Date.UTC(year, month, 1));
  }

  return null;
};

export const parseNumericValue = (val: any): number => {
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  if (val === null || val === undefined) return 0;
  if (val instanceof Date) return jsDateToExcelSerial(val);
  
  let s = String(val).trim();
  if (s === '') return 0;
  let negative = false;
  if (/^\(.*\)$/.test(s)) {
    negative = true;
    s = s.slice(1, -1);
  }
  s = s.replace(/[₹$,%\s]/g, '');
  const num = Number(s);
  if (!isNaN(num)) return negative ? -num : num;

  // Try parsing custom date string
  const dateMatch = parseCustomDateString(s);
  if (dateMatch) {
    return jsDateToExcelSerial(dateMatch);
  }

  // Fallback to standard Date parsing
  const parsedDate = Date.parse(s);
  if (!isNaN(parsedDate)) {
    return jsDateToExcelSerial(new Date(parsedDate));
  }

  return 0;
};

export const aggregate = (rows: Record<string, any>[], column: string, aggFunc: AggFunc): number => {
  if (aggFunc === 'count') return rows.length;
  if (!column) return 0;
  const values = rows.map(r => parseNumericValue(r[column]));
  if (values.length === 0) return 0;
  switch (aggFunc) {
    case 'sum': return values.reduce((a, b) => a + b, 0);
    case 'avg': return values.reduce((a, b) => a + b, 0) / values.length;
    case 'min': return Math.min(...values);
    case 'max': return Math.max(...values);
    default: return 0;
  }
};

const applyOp = (a: number, op: MathOp, b: number): number => {
  switch (op) {
    case '+': return a + b;
    case '-': return a - b;
    case '*': return a * b;
    case '/': return b !== 0 ? a / b : 0;
    default: return a;
  }
};

export const evaluateTerm = (
  rows: Record<string, any>[],
  term: MetricTerm,
  resolveWidget?: WidgetValueResolver
): number => {
  if (term.kind === 'constant') return term.constant ?? 0;
  if (term.kind === 'widgetRef') {
    if (!term.refWidgetId || !resolveWidget) return 0;
    return resolveWidget(term.refWidgetId);
  }
  return aggregate(rows, term.column || '', term.aggFunc || 'sum');
};

/** The core function: turn a filtered set of rows + an expression into a
 * single number. Used for KPI values, one chart-series value per group,
 * and one waterfall-step value. */
export const evaluateExpression = (
  rows: Record<string, any>[],
  expr: MetricExpression | undefined,
  resolveWidget?: WidgetValueResolver
): number => {
  if (!expr || expr.terms.length === 0) return 0;
  let result = evaluateTerm(rows, expr.terms[0], resolveWidget);
  for (let i = 0; i < expr.operators.length; i++) {
    const nextTerm = expr.terms[i + 1];
    if (!nextTerm) break;
    result = applyOp(result, expr.operators[i], evaluateTerm(rows, nextTerm, resolveWidget));
  }
  if (expr.scalePercent) result *= 100;
  return result;
};

export const describeExpression = (expr: MetricExpression | undefined): string => {
  if (!expr || expr.terms.length === 0) return '';
  const describeTerm = (t: MetricTerm) => {
    if (t.kind === 'constant') return String(t.constant ?? 0);
    if (t.kind === 'widgetRef') return `[Widget:${t.refWidgetId || '?'}]`;
    return `${(t.aggFunc || 'sum').toUpperCase()}(${t.column || '?'})`;
  };
  let str = describeTerm(expr.terms[0]);
  for (let i = 0; i < expr.operators.length; i++) {
    str += ` ${expr.operators[i]} ${expr.terms[i + 1] ? describeTerm(expr.terms[i + 1]) : ''}`;
  }
  if (expr.scalePercent) str = `(${str}) × 100`;
  return str;
};

// ---------------------------------------------------------------------------
// Constructors
// ---------------------------------------------------------------------------
export const newId = () => Math.random().toString(36).slice(2, 10);

export const newTerm = (column = '', aggFunc: AggFunc = 'sum'): MetricTerm => ({
  id: newId(),
  kind: 'column',
  column,
  aggFunc
});

export const newExpression = (column = ''): MetricExpression => ({
  terms: [newTerm(column)],
  operators: []
});

// ---------------------------------------------------------------------------
// Grouped series (bar / line / area / doughnut / pie / radar / scatter)
// Any number of series, each its own fully custom expression, evaluated
// independently within each group. This is what lets you build, e.g.,
// "Net Exposure = SUM(Outstanding) - SUM(Cash Collateral), grouped by Bank"
// as a single chart, or plot several such custom series side by side.
// ---------------------------------------------------------------------------
export const computeGroupedSeries = (
  rows: Record<string, any>[],
  groupByCol: string,
  series: SeriesDef[],
  resolveWidget?: WidgetValueResolver
): { labels: string[]; seriesData: Record<string, number[]> } => {
  const groups: Record<string, Record<string, any>[]> = {};
  rows.forEach(r => {
    const raw = groupByCol ? r[groupByCol] : undefined;
    const key = (raw === undefined || raw === null || String(raw).trim() === '') ? 'Unclassified' : String(raw).trim();
    if (!groups[key]) groups[key] = [];
    groups[key].push(r);
  });
  const labels = Object.keys(groups).sort();
  const seriesData: Record<string, number[]> = {};
  series.forEach(s => {
    seriesData[s.id] = labels.map(l => evaluateExpression(groups[l], s.expression, resolveWidget));
  });
  return { labels, seriesData };
};

// ---------------------------------------------------------------------------
// Waterfall — a fully custom, ordered list of steps. Each step is either an
// absolute anchor ("total") or a movement ("delta") built from ANY
// combination of columns via a MetricExpression. This is what lets you do
// "SUM(Drawals) - SUM(Fees)" as a single waterfall step, which the old
// hard-coded column-detection logic could never express.
// ---------------------------------------------------------------------------
export const computeWaterfall = (
  rows: Record<string, any>[],
  steps: WaterfallStepDef[],
  resolveWidget?: WidgetValueResolver
): WaterfallPoint[] => {
  let running = 0;
  const points: WaterfallPoint[] = [];
  steps.forEach(step => {
    const val = evaluateExpression(rows, step.expression, resolveWidget);
    if (step.kind === 'total') {
      points.push({ label: step.label, kind: 'total', value: val, rangeStart: 0, rangeEnd: val, isIncrease: val >= 0 });
      running = val;
    } else {
      const start = running;
      running += val;
      points.push({
        label: step.label,
        kind: 'delta',
        value: val,
        rangeStart: Math.min(start, running),
        rangeEnd: Math.max(start, running),
        isIncrease: val >= 0
      });
    }
  });
  return points;
};

// ---------------------------------------------------------------------------
// Row-level breakdown for a single evaluated group/step — powers tooltips
// and drill-down panels ("what rows made up this ₹42 Cr bar?").
// ---------------------------------------------------------------------------
export const breakdownRows = (
  rows: Record<string, any>[],
  expr: MetricExpression | undefined,
  labelCol: string,
  limit = 15
): { name: string; value: number }[] => {
  if (!expr || expr.terms.length === 0) return [];
  const primaryTerm = expr.terms.find(t => t.kind === 'column') || expr.terms[0];
  if (primaryTerm.kind !== 'column' || !primaryTerm.column) return [];
  const col = primaryTerm.column;
  const grouped: Record<string, number> = {};
  rows.forEach(r => {
    const name = String(r[labelCol] || 'Item').trim() || 'Item';
    grouped[name] = (grouped[name] || 0) + parseNumericValue(r[col]);
  });
  return Object.entries(grouped)
    .map(([name, value]) => ({ name, value }))
    .sort((a, b) => Math.abs(b.value) - Math.abs(a.value))
    .slice(0, limit);
};
