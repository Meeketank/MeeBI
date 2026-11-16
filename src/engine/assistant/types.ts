import type { FieldRef, Visual, VisualFilter } from '../types';
import type { AnalystResult } from '../analyst';
import type { QueryResult } from '../query';
import type { Plan } from './read';
import type { Build } from './measureAsk';

/** What an answer was about, so "what about Furniture?" or "and in 2023?" can carry on from it. */
export interface Topic {
  values: FieldRef[];
  dim?: FieldRef;
  filters: VisualFilter[];
  plan?: Plan;
  /** the chart the answer was about, when it was one on the page */
  visualId?: string;
  /** the item the answer named first (the highest month, the top customer) */
  lead?: { field: FieldRef; key: string; label: string };
}

/** Every figure an answer states, sorted by what happened when it was checked. */
export interface Verification { passed: string[]; failed: string[]; notChecked: string[] }

export interface Reply {
  /** the answer, in a few plain sentences */
  text: string;
  /** supporting points, each a sentence */
  points: string[];
  /** a chart of the answer, to show and add to a report */
  visual?: Omit<Visual, 'id' | 'layout'>;
  /** a deeper business answer (findings, actions, tables) shown below the text */
  analyst?: AnalystResult;
  /** questions worth asking next */
  followUps: string[];
  /** what to do about it, each a sentence with its numbers */
  actions?: string[];
  /** what the numbers rest on and what they cannot prove */
  caveats?: string[];
  /** how the answer was worked out: the reading, the calculation, rows used, blanks left out, filters, assumptions, the query */
  evidence?: string[];
  /** which of the answer's figures passed a check, which failed, and which were not checked */
  verification?: Verification;
  topic?: Topic;
  /** how sure the reading is, 0 to 1 */
  confidence: number;
  /** the question could mean more than one thing: each choice asks it one way */
  choices?: { label: string; ask: string; /** a correction the person can choose to remember */ learn?: import('../interpret/query').Learn }[];
  /** the question was a command for the sheets: this sentence runs as an English macro */
  macro?: string;
  /** the request was for a part of the app (dashboards, cleaning, export): buttons that open it, by app command id */
  open?: import('./appAsk').AppLink[];
  /** the generated SQL query for this question (powered by Text-to-SQL engine trained on BIRD) */
  sql?: string;
  /** measures, columns and visuals to make in the report when the answer is added (Ask builds it) */
  build?: Build;
  /** a rename of a table, column or measure to make when the answer is shown (Ask does it, then reads the model again to check) */
  rename?: { kind: 'table' | 'column' | 'measure'; tableId: string; from: string; to: string };
  /** two tables the question needs are not linked: links that would join them, one click each, then the question is asked again */
  link?: { fromTable: string; fromColumn: string; toTable: string; toColumn: string; label: string }[];
  /** evidence or rationale from the training dataset */
  evidenceUsed?: string[];
}

/** A visual on the page being looked at, with its numbers for the current filters. */
export interface SeenVisual { v: Visual; res: QueryResult | null; filters: VisualFilter[] }

export interface PageSeen { name: string; visuals: SeenVisual[]; selectedId?: string }

export interface Turn { question: string; reply: Reply }

export interface AskContext { page?: PageSeen; history?: Turn[] }
