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
  /** column drawn as a bar next to the value, and the column that labels it, for charts; `also` adds more value columns side by side */
  chart?: { label: number; value: number; type?: 'bar' | 'column' | 'line'; also?: number[] };
  note?: string;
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
}

export interface Lacking { intent: string; title: string; table?: string; need: string[]; have: string[] }
