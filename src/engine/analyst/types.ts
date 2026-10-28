// What a business answer looks like: plain-English findings, the tables behind
// them, what to do about it, and what could be built from it (only when asked).

export type Cell = string | number | null;

export interface ResultTable {
  /** short title, also the name of the sheet it would go to */
  title: string;
  headers: string[];
  rows: Cell[][];
  /** number format per column for the sheet ('0.0%', '#,##0', …) */
  formats?: (string | undefined)[];
  /**
   * column drawn as a bar next to the value, and the column that labels it, for charts; `also` adds more value columns side by side.
   * stacked: the value columns are shares of each row that add to 100%; heatmap: the value columns are a grid coloured by size;
   * scatter: one dot per row, `value` across and `also[0]` up; diverging: bars left of zero for below and right for above.
   */
  chart?: { label: number; value: number; type?: ChartKind; also?: number[]; why?: string };
  note?: string;
}

export type ChartKind = 'bar' | 'column' | 'line' | 'stacked' | 'heatmap' | 'scatter' | 'diverging';

/** One thing checked behind an answer: a number recomputed, a sum rechecked, or a test of chance. */
export interface ProofCheck {
  kind: 'claim' | 'recheck' | 'recompute' | 'test' | 'coverage';
  /** what is being checked, in words */
  claim: string;
  /** how it was checked, with the numbers */
  how: string;
  /** true: it holds; false: it did not match; null: a test result to read, not a pass or fail */
  ok: boolean | null;
}

/** The proof behind an answer: each number checked again from the raw rows, and whether the differences could be chance. */
export interface Proof {
  verdict: string; checks: ProofCheck[]; passed: number; failed: number;
  /** sentences of the answer whose figures no check covered */
  notChecked?: string[];
}

export interface Analysis {
  intent: string;
  /** e.g. "Attrition risk" */
  title: string;
  question: string;
  table: string;
  /** one or two sentences answering the question */
  headline: string;
  findings: string[];
  actions: string[];
  tables: ResultTable[];
  used: { concept: string; column: string }[];
  /** things the data lacks, said plainly */
  gaps: string[];
  /** assumptions the numbers rest on */
  assumptions: string[];
  /** every number checked again, and the tests of chance (added after the answer is worked out) */
  proof?: Proof;
  /** questions to offer next, each already known to have an answer */
  asks?: string[];
}

export interface Lacking { intent: string; title: string; table?: string; need: string[]; have: string[] }
