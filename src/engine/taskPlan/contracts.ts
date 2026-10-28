import type { PrepAction } from '../prepBrief';
import type { Agg, DateLevel } from '../types';

export interface SchemaTable { name: string; columns: { name: string; type: string; format?: string; summarizeBy?: string }[]; aliases?: string[]; dateColumn?: string; rows: number; preview: boolean }
export interface WorkbookContext { workbookId: string; tables: SchemaTable[]; sheets: string[]; /** header rows of sheets not yet loaded as tables, so a plan can load them */ sheetColumns?: Record<string, string[]>; measures: { name: string; table: string; formula: string }[]; relationships?: { fromTable: string; fromColumn: string; toTable: string; toColumn: string; active: boolean }[] }
export interface Metric { column?: string; measure?: string; aggregation?: Agg; /** count every row */ rows?: true }
export interface TaskQuery { table: string; groupBy: string[]; metrics: Metric[]; filters: { column: string; op: 'eq' | 'neq' | 'gt' | 'gte' | 'lt' | 'lte' | 'contains' | 'between' | 'blank' | 'notBlank' | 'in'; value?: string; value2?: string; values?: string[] }[]; topN?: number; /** time grain for date columns in groupBy */ levels?: Record<string, DateLevel>; sort?: 'asc' | 'desc' }
export type Arithmetic = { column: string } | { number: number } | { op: 'add' | 'subtract' | 'multiply' | 'divide'; left: Arithmetic; right: Arithmetic };
export type TaskStep =
  | { id: string; dependsOn: string[]; kind: 'prepare'; action: PrepAction; outputColumns?: string[] }
  | { id: string; dependsOn: string[]; kind: 'query' | 'chart'; query: TaskQuery; chartType?: 'bar' | 'column' | 'line' | 'pie' | 'donut' | 'table' | 'matrix' | 'card' | 'scatter' | 'area'; title?: string }
  | { id: string; dependsOn: string[]; kind: 'profile'; table: string; columns: string[] }
  | { id: string; dependsOn: string[]; kind: 'verify'; table: string; actual: string; expected: Arithmetic; tolerance: number };
export interface TaskPlan { version: 1; summary: string; clarifications: string[]; steps: TaskStep[] }
export interface PlanProblem { step?: string; message: string }
export interface StepOutcome { id: string; status: 'done' | 'failed' | 'blocked'; detail: string; evidence?: string[] }
export interface TaskRun { outcomes: StepOutcome[]; changed: boolean }
export const TASK_LIMITS = { input: 24000, response: 100000, steps: 80, tables: 80, columns: 1000, history: 6 };
