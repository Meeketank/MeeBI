import { TASK_LIMITS, type TaskPlan, type PlanProblem, type WorkbookContext } from './contracts';

const object = (v: unknown): v is Record<string, unknown> => !!v && typeof v === 'object' && !Array.isArray(v);
const string = (v: unknown): v is string => typeof v === 'string' && v.trim().length > 0 && v.length <= 24000;
const strings = (v: unknown): v is string[] => Array.isArray(v) && v.every(string);
const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();
const TYPES = ['date', 'datetime', 'decimal', 'whole', 'percent', 'currency', 'text', 'bool'];
const AGGS = ['sum', 'avg', 'count', 'countDistinct', 'min', 'max', 'median'];
const CHARTS = ['bar', 'column', 'line', 'pie', 'donut', 'table', 'matrix', 'card', 'scatter', 'area'];
const LEVELS = ['year', 'quarter', 'month', 'yearMonth', 'day', 'weekday'];
const OPS = ['eq', 'neq', 'gt', 'gte', 'lt', 'lte', 'contains', 'between', 'blank', 'notBlank', 'in'];
const FIELDS: Record<string, string[]> = {
  load: ['source'], rename: ['from', 'to'], types: ['columns', 'type', 'label'],
  summarize: ['columns', 'how'], table: ['name', 'dax'], measure: ['name', 'dax'], column: ['name', 'dax'],
  markDate: ['table', 'column'], relate: ['a', 'b'], sortBy: ['table', 'column', 'by'],
  hierarchy: ['levels', 'name'], text: ['columns', 'op'],
  remove: ['columns'], removeRows: ['what'], calendar: ['on', 'from', 'to'], countAs: ['noun', 'columns'], audit: ['mode', 'columns', 'expression', 'tolerance', 'keys'], check: ['check'],
};
/** Arguments a tool may leave out. */
const OPTIONAL: Record<string, string[]> = { rename: ['from'], hierarchy: ['name'], markDate: ['column'], sortBy: ['table'], calendar: ['on', 'from', 'to'], audit: ['columns', 'expression', 'tolerance', 'keys'] };

/** Reject incomplete output, unknown tools and ungrounded references before any workbook mutation. */
export function validateTaskPlan(value: unknown, context: WorkbookContext): { plan?: TaskPlan; problems: PlanProblem[] } {
  const problems: PlanProblem[] = [];
  const add = (message: string, step?: string) => problems.push({ message, step });
  if (!object(value) || value.version !== 1 || !string(value.summary) || !Array.isArray(value.clarifications) || !value.clarifications.every(string) || !Array.isArray(value.steps)) return { problems: [{ message: 'The model did not produce a complete version-1 task plan.' }] };
  if (Object.keys(value).some(k => !['version', 'summary', 'clarifications', 'steps'].includes(k))) add('Unknown plan properties.');
  if (value.steps.length > TASK_LIMITS.steps) add('Too many steps.');
  if (!value.steps.length && !value.clarifications.length) add('The plan contains neither work nor a clarification.');
  const tables = new Map(context.tables.map(t => [t.name, t.columns.map(c => c.name)]));
  const measures = new Set(context.measures.map(m => m.name));
  const done = new Set<string>();
  let subject: string | undefined;
  const table = (name: unknown, id: string) => {
    if (!string(name)) { add('A table name is required.', id); return undefined; }
    const hits = [...tables.keys()].filter(t => same(t, name));
    if (hits.length !== 1) { add(`Table "${name}" is missing or ambiguous.`, id); return undefined; }
    return hits[0];
  };
  const column = (name: unknown, t: string | undefined, id: string) => {
    if (!string(name) || !t) { add('A resolved table and column are required.', id); return; }
    const qualified = /^'?(.+?)'?\[([^\]]+)\]$/.exec(name);
    const target = qualified ? table(qualified[1], id) : t;
    const col = qualified ? qualified[2] : name;
    if (!target || tables.get(target)?.filter(c => same(c, col)).length !== 1) add(`Column "${name}" is missing or ambiguous in ${target ?? t}.`, id);
  };
  for (const raw of value.steps) {
    if (!object(raw) || !string(raw.id) || !strings(raw.dependsOn)) { add('A step needs an id and a dependency list.'); continue; }
    const id = raw.id;
    const allowed = raw.kind === 'prepare' ? ['id', 'dependsOn', 'kind', 'action', 'outputColumns'] : raw.kind === 'profile' ? ['id', 'dependsOn', 'kind', 'table', 'columns'] : raw.kind === 'verify' ? ['id', 'dependsOn', 'kind', 'table', 'actual', 'expected', 'tolerance'] : ['id', 'dependsOn', 'kind', 'query', 'chartType', 'title'];
    if (Object.keys(raw).some(k => !allowed.includes(k))) add('Unknown step arguments.', id);
    if (done.has(id)) add('Duplicate step id.', id);
    if (raw.dependsOn.some(d => !done.has(d))) add('Dependencies must reference earlier steps.', id);
    done.add(id);
    if (raw.kind === 'prepare') {
      const a = raw.action;
      if (!object(a) || !string(a.kind) || !FIELDS[a.kind]) { add('Unsupported preparation tool.', id); continue; }
      const fields = FIELDS[a.kind];
      if (Object.keys(a).some(k => k !== 'kind' && !fields.includes(k))) add('Unknown preparation arguments.', id);
      for (const field of fields) {
        if (a[field] === undefined && OPTIONAL[a.kind]?.includes(field)) continue;
        if (a.kind === 'check' || (a.kind === 'audit' && field !== 'mode') || field === 'tolerance') continue;
        const array = (field === 'columns' && a.kind !== 'types') || field === 'levels';
        if (a.kind === 'removeRows' && !['duplicate', 'blank'].includes(String(a.what))) { add('Invalid what argument.', id); continue; }
        if (array ? !strings(a[field]) || !(a[field] as string[]).length : !string(a[field])) add(`Invalid ${field} argument.`, id);
      }
      const kind = a.kind;
      if (kind === 'load' && string(a.source)) {
        const found = [...tables.keys()].find(t => same(t, a.source as string));
        if (found) subject = found;
        else if (context.sheets.some(s => same(s, a.source as string))) {
          const sheet = context.sheets.find(s => same(s, a.source as string))!;
          const cols = context.sheetColumns?.[sheet];
          if (!cols?.length) add('Load the sheet as a table using Data before task planning, so its schema is available.', id);
          else { tables.set(sheet, cols); subject = sheet; }
        }
        else add(`Unknown source "${a.source}".`, id);
      } else if (kind === 'rename') {
        const old = table(a.from, id);
        if (old && string(a.to)) {
          if ([...tables.keys()].some(t => same(t, a.to as string) && t !== old)) add('The new table name already exists.', id);
          tables.set(a.to, tables.get(old)!); tables.delete(old); if (subject === old) subject = a.to;
        }
      } else if (kind === 'table') {
        if (!strings(raw.outputColumns) || !raw.outputColumns.length) add('Calculated tables must declare their output columns.', id);
        if (string(a.name)) {
          if ([...tables.keys()].some(t => same(t, a.name as string))) add('A calculated table must have a new name.', id);
          tables.set(a.name, strings(raw.outputColumns) ? raw.outputColumns : []);
        }
      } else if (kind === 'markDate' || kind === 'sortBy') {
        const t = table(a.table ?? subject, id); if (a.column !== undefined || kind === 'sortBy') column(a.column, t, id); if (kind === 'sortBy') column(a.by, t, id);
      } else if (kind === 'relate') {
        for (const side of ['a', 'b']) {
          const m = string(a[side]) ? /^'?(.+?)'?\[([^\]]+)\]$/.exec(a[side]) : null;
          if (!m) add('Relationships require Table[Column] references.', id); else column(m[2], table(m[1], id), id);
        }
      } else {
        if (!subject && !['calendar', 'check', 'countAs'].includes(kind)) add('Load an explicit table before a contextual preparation action.', id);
        if (kind === 'calendar' && string(a.on)) column(a.on, subject, id);
        if (kind === 'calendar' && !subject && string(a.on)) add('Load an explicit table before building a calendar on one of its dates.', id);
        if (kind === 'measure' && string(a.name)) measures.add(a.name);
        if (kind === 'column' && subject && string(a.name)) tables.get(subject)?.push(a.name);
        if (kind === 'types') {
          if (!TYPES.includes(String(a.type))) add('Unsupported data type.', id);
          if (string(a.columns)) a.columns.split(/\s*,\s*|\s+and\s+/i).forEach(c => column(c, subject, id));
        }
        if (Array.isArray(a.columns) && kind !== 'countAs') a.columns.forEach(c => column(c, subject, id));
        if (Array.isArray(a.levels)) a.levels.forEach(c => column(c, subject, id));
        if (kind === 'audit' && !['grain', 'blanks', 'identity'].includes(String(a.mode))) add('Unsupported check.', id);
        if (kind === 'summarize' && !['none', 'sum', 'average', 'count', 'distinctCount', 'min', 'max'].includes(String(a.how))) add('Unsupported summarization.', id);
        if (kind === 'text' && !['trim', 'clean', 'upper', 'lower', 'proper'].includes(String(a.op))) add('Unsupported text transform.', id);
      }
    } else if (raw.kind === 'verify') {
      const t = table(raw.table, id); column(raw.actual, t, id);
      if (typeof raw.tolerance !== 'number' || !Number.isFinite(raw.tolerance) || raw.tolerance < 0) add('Verification tolerance must be a finite nonnegative number.', id);
      const expression = (v: unknown, depth: number): void => {
        if (!object(v) || depth > 12) { add('Invalid arithmetic expression.', id); return; }
        if (Object.keys(v).length === 1 && string(v.column)) column(v.column, t, id);
        else if (Object.keys(v).length === 1 && typeof v.number === 'number' && Number.isFinite(v.number)) return;
        else if (Object.keys(v).length === 3 && ['add', 'subtract', 'multiply', 'divide'].includes(String(v.op))) { expression(v.left, depth + 1); expression(v.right, depth + 1); }
        else add('Unsupported arithmetic expression.', id);
      };
      expression(raw.expected, 0);
    } else if (raw.kind === 'profile') {
      const t = table(raw.table, id);
      if (!strings(raw.columns)) add('Profile columns must be a list.', id); else raw.columns.forEach(c => column(c, t, id));
    } else if (raw.kind === 'query' || raw.kind === 'chart') {
      const q = raw.query;
      if (!object(q) || !strings(q.groupBy) || !Array.isArray(q.metrics) || !q.metrics.length || !Array.isArray(q.filters)) { add('Invalid query structure.', id); continue; }
      if (Object.keys(q).some(k => !['table', 'groupBy', 'metrics', 'filters', 'topN', 'levels', 'sort'].includes(k))) add('Unknown query arguments.', id);
      if (q.sort !== undefined && q.sort !== 'asc' && q.sort !== 'desc') add('Sort must be asc or desc.', id);
      if (q.levels !== undefined && (!object(q.levels) || Object.entries(q.levels).some(([k, v]) => !(q.groupBy as string[]).includes(k) || !LEVELS.includes(String(v))))) add('Time grains must name grouped columns and a supported level.', id);
      if (q.metrics.length > 20 || q.groupBy.length > 8 || q.filters.length > 30) add('Query exceeds field/filter limits.', id);
      const t = table(q.table, id);
      q.groupBy.forEach(c => column(c, t, id));
      for (const m of q.metrics) {
        if (!object(m)) { add('Invalid metric.', id); continue; }
        if (Object.keys(m).some(k => !['measure', 'column', 'aggregation', 'rows'].includes(k)) || (m.measure !== undefined && (m.column !== undefined || m.aggregation !== undefined))) add('Ambiguous or unknown metric arguments.', id);
        if (m.rows !== undefined) { if (m.rows !== true || m.column !== undefined || m.measure !== undefined || (m.aggregation !== undefined && m.aggregation !== 'count')) add('A row count takes no column.', id); }
        else if (string(m.measure)) { if (![...measures].some(n => same(n, m.measure as string))) add(`Unknown measure ${m.measure}.`, id); }
        else {
          column(m.column, t, id);
          if (!AGGS.includes(String(m.aggregation))) add('A supported aggregation is required.', id);
          if (m.aggregation === 'sum' && string(m.column) && /(?:^|[ _])id$/i.test(m.column)) add('Summing identifiers is unsafe. Use an explicit counting measure.', id);
        }
      }
      for (const f of q.filters) {
        if (!object(f) || !OPS.includes(String(f.op))) { add('Invalid filter.', id); continue; }
        if (Object.keys(f).some(k => !['column', 'op', 'value', 'value2', 'values'].includes(k))) add('Unknown filter arguments.', id);
        column(f.column, t, id);
        if (f.op === 'in') { if (!strings(f.values) || !f.values.length) add('An in filter needs values.', id); }
        else if (!['blank', 'notBlank'].includes(String(f.op)) && typeof f.value !== 'string') add('Filter value is required.', id);
        if (f.op === 'between' && typeof f.value2 !== 'string') add('Between requires two bounds.', id);
      }
      if (q.topN !== undefined && (!Number.isInteger(q.topN) || Number(q.topN) < 1 || Number(q.topN) > 1000)) add('Top N must be an integer between 1 and 1000.', id);
      if (raw.kind === 'chart' && (!CHARTS.includes(String(raw.chartType)) || !string(raw.title))) add('A supported chart type and title are required.', id);
    } else add('Unknown task kind.', id);
  }
  return problems.length ? { problems } : { plan: value as unknown as TaskPlan, problems };
}
