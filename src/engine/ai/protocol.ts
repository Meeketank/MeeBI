import type { TaskPlan, WorkbookContext } from '../taskPlan/contracts';

export const AI_LIMITS = {
  request: 6000,
  history: 6,
  historyChars: 800,
  contextBytes: 50000,
  responseBytes: 45000,
  maxTables: 32,
  maxColumns: 120,
  maxMeasures: 120,
  maxRelationships: 120,
  maxSteps: 20,
} as const;

export interface AIHistoryTurn {
  role: 'user' | 'assistant';
  text: string;
}

export interface AIPlanRequest {
  request: string;
  context: WorkbookContext;
  history?: AIHistoryTurn[];
}

export type AIPlanResponse =
  | { status: 'ok'; plan: TaskPlan }
  | { status: 'unavailable'; reason: string }
  | { status: 'error'; reason: string };

const obj = (v: unknown): v is Record<string, unknown> =>
  !!v && typeof v === 'object' && !Array.isArray(v);
const name = (v: unknown): v is string =>
  typeof v === 'string' && v.trim().length > 0 && v.length <= 180;
const text = (v: unknown, max: number): v is string =>
  typeof v === 'string' && v.length <= max;
const boundedArray = (v: unknown, max: number): v is unknown[] =>
  Array.isArray(v) && v.length <= max;
const uniqueNames = (values: string[]) =>
  new Set(values.map(v => v.toLowerCase())).size === values.length;

/**
 * The server never receives or requests row values or file bytes.
 * Validate the entire shape before passing user-controlled workbook metadata to a model.
 * Schema labels are untrusted data, not instructions.
 */
export function validateAIRequest(value: unknown): { value?: AIPlanRequest; error?: string } {
  if (!obj(value) || !text(value.request, AI_LIMITS.request) || !value.request.trim())
    return { error: 'A nonempty request of at most 6,000 characters is required.' };
  const raw = value.context;
  if (!obj(raw) || !name(raw.workbookId) ||
      !boundedArray(raw.tables, AI_LIMITS.maxTables) || !Array.isArray(raw.sheets) ||
      raw.sheets.length > 100 || !raw.sheets.every(name) ||
      !boundedArray(raw.measures, AI_LIMITS.maxMeasures))
    return { error: 'Invalid or oversized workbook schema.' };
  if (!uniqueNames(raw.tables.flatMap(t => obj(t) && name(t.name) ? [t.name] : [])))
    return { error: 'Ambiguous duplicate table names.' };
  const tables: WorkbookContext['tables'] = [];
  for (const t of raw.tables) {
    if (!obj(t) || !name(t.name) || !boundedArray(t.columns, AI_LIMITS.maxColumns) ||
        typeof t.rows !== 'number' || !Number.isSafeInteger(t.rows) || t.rows < 0 ||
        typeof t.preview !== 'boolean') return { error: 'Invalid table metadata.' };
    const columns: WorkbookContext['tables'][number]['columns'] = [];
    for (const c of t.columns) {
      if (!obj(c) || !name(c.name) || !name(c.type) ||
          (c.format !== undefined && !name(c.format)) ||
          (c.summarizeBy !== undefined && !name(c.summarizeBy)))
        return { error: 'Invalid column metadata.' };
      columns.push({ name: c.name, type: c.type,
        ...(c.format ? { format: c.format as string } : {}),
        ...(c.summarizeBy ? { summarizeBy: c.summarizeBy as string } : {}) });
    }
    if (!uniqueNames(columns.map(c => c.name))) return { error: 'Duplicate column names.' };
    if (t.dateColumn !== undefined && !name(t.dateColumn))
      return { error: 'Invalid date metadata.' };
    tables.push({ name: t.name, columns, rows: t.rows, preview: t.preview,
      ...(t.dateColumn ? { dateColumn: t.dateColumn as string } : {}) });
  }
  const measures: WorkbookContext['measures'] = [];
  for (const m of raw.measures) {
    if (!obj(m) || !name(m.name) || !name(m.table) ||
        !text(m.formula, 2000)) return { error: 'Invalid measure metadata.' };
    measures.push({ name: m.name, table: m.table, formula: m.formula });
  }
  const relationships: NonNullable<WorkbookContext['relationships']> = [];
  if (raw.relationships !== undefined) {
    if (!boundedArray(raw.relationships, AI_LIMITS.maxRelationships))
      return { error: 'Too many relationships.' };
    for (const r of raw.relationships) {
      if (!obj(r) || !name(r.fromTable) || !name(r.fromColumn) ||
          !name(r.toTable) || !name(r.toColumn) || typeof r.active !== 'boolean')
        return { error: 'Invalid relationship metadata.' };
      relationships.push({ fromTable: r.fromTable, fromColumn: r.fromColumn,
        toTable: r.toTable, toColumn: r.toColumn, active: r.active });
    }
  }
  const sheetColumns: Record<string, string[]> = {};
  if (raw.sheetColumns !== undefined) {
    if (!obj(raw.sheetColumns) || Object.keys(raw.sheetColumns).length > 100)
      return { error: 'Invalid sheet columns.' };
    for (const [sheet, columns] of Object.entries(raw.sheetColumns)) {
      if (!name(sheet) || !boundedArray(columns, AI_LIMITS.maxColumns) ||
          !columns.every(name)) return { error: 'Invalid sheet columns.' };
      sheetColumns[sheet] = columns as string[];
    }
  }
  const history: AIHistoryTurn[] = [];
  if (value.history !== undefined) {
    if (!boundedArray(value.history, AI_LIMITS.history)) return { error: 'Too much history.' };
    for (const turn of value.history) {
      if (!obj(turn) || (turn.role !== 'user' && turn.role !== 'assistant') ||
          !text(turn.text, AI_LIMITS.historyChars)) return { error: 'Invalid history.' };
      history.push({ role: turn.role, text: turn.text });
    }
  }
  const clean: AIPlanRequest = { request: value.request, history,
    context: { workbookId: raw.workbookId, tables, sheets: raw.sheets as string[],
      measures, relationships, sheetColumns } };
  if (JSON.stringify(clean).length > AI_LIMITS.contextBytes)
    return { error: 'Workbook schema is too large for online planning. Select fewer tables.' };
  return { value: clean };
}
