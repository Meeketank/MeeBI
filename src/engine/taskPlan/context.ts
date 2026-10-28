import type { Model } from '../model';
import { TASK_LIMITS, type WorkbookContext } from './contracts';

/** Metadata only: cell contents never enter the task prompt. Keep names exact, including punctuation. */
export function workbookContext(model: Model): WorkbookContext {
  const tables = model.wb.tables;
  if (tables.length > TASK_LIMITS.tables) throw new Error('This workbook has too many tables for the task context. Select a smaller workbook.');
  const out = tables.map(t => {
    const ds = model.dataset(t.id);
    const columns = t.big ? t.big.columns.map(c => ({ name: c.name, type: c.type })) : (ds?.headers ?? []).map((name, i) => ({ name, type: ds!.types[i], format: ds!.formats[i], summarizeBy: t.summarizeBy?.[name] }));
    if (columns.length > TASK_LIMITS.columns) throw new Error(`Table ${t.name} has too many columns for the task context.`);
    return { name: t.name, columns, dateColumn: t.dateTable?.column, rows: t.big?.rows ?? ds?.rowCount ?? 0, preview: !!t.big };
  });
  return {
    workbookId: model.wb.id, tables: out, relationships: model.wb.relationships.map(r => ({ fromTable: tables.find(t => t.id === r.fromTable)?.name ?? r.fromTable, fromColumn: r.fromColumn, toTable: tables.find(t => t.id === r.toTable)?.name ?? r.toTable, toColumn: r.toColumn, active: r.active })), sheets: model.wb.sheets.map(s => s.name),
    sheetColumns: Object.fromEntries(model.wb.sheets.filter(s => !tables.some(t => t.sheetId === s.id)).map(s => [s.name, (s.rows[0] ?? []).filter((v): v is string => typeof v === 'string' && v.trim().length > 0).map(v => v.trim())]).filter(([, c]) => (c as string[]).length)),
    measures: model.wb.measures.map(m => ({ name: m.name, table: tables.find(t => t.id === m.tableId)?.name ?? '', formula: m.formula })),
  };
}
