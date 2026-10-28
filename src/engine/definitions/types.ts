// Business definitions: what the data means, said once and saved with the workbook, so the same
// request gives the same answer in Ask, the task tab, briefs and English macros.
//
// Everything here is written by a person (or accepted by one). MeeBI may *suggest* a grain, a key or
// an aggregation from the data (see infer.ts), but a suggestion is never stored or used as a fact
// until someone confirms it.

/** What a number measures. */
export type Unit = 'money' | 'percent' | 'ratio' | 'hours' | 'minutes' | 'days' | 'count' | 'quantity' | 'score' | 'other';
/** What a date records. "reporting" is the date periods are counted on. */
export type DateRole = 'event' | 'reporting' | 'signup' | 'invoice' | 'observation' | 'cancellation' | 'start' | 'end' | 'due' | 'other';
/** What a blank cell means. Only "zero" lets a blank be counted as 0. */
export type BlankMeaning = 'unknown' | 'unavailable' | 'notApplicable' | 'notYetOccurred' | 'zero';
/**
 * How a column may be summarised. "last" is a level (a balance, MRR, headcount): adding it across
 * dates counts it again for every date. "none" is never summarised (a code, a rate already worked out).
 */
export type AggregationRule = 'sum' | 'avg' | 'weightedAvg' | 'last' | 'none';
/** Which way is good for a score or an amount. "neither" means MeeBI never calls a value best or worst. */
export type Direction = 'higher' | 'lower' | 'neither';

export interface CurrencyDefinition {
  /** ISO code of the values as stored, e.g. "INR" */
  code: string;
  /** the currency the values were converted from, when they were */
  convertedFrom?: string;
  /** the date of the rate used (ISO), and where the rate came from */
  rateDate?: string;
  rateSource?: string;
  /** decimals kept when rounding */
  decimals?: number;
}

export interface ColumnDefinition {
  description?: string;
  unit?: Unit;
  /** the unit as people say it ("kg", "USD", "points out of 10") */
  unitLabel?: string;
  currency?: CurrencyDefinition;
  dateRole?: DateRole;
  blanks?: BlankMeaning;
  aggregation?: AggregationRule;
  /** for a weighted average: the column each value is weighted by */
  weightBy?: string;
  direction?: Direction;
  /** where this column (or its definition) came from */
  source?: string;
}

export interface TableDefinition {
  /** what one row represents, in words ("one account in one billing month") */
  grain?: string;
  /** the columns that together identify one row */
  key?: string[];
  /** the date periods ("last quarter", "2024") are read from unless the request names another */
  reportingDate?: string;
  /** where the data came from (file, system, export date) */
  source?: string;
  columns?: Record<string, ColumnDefinition>;
}

export interface MetricFilter {
  column: string;
  op: 'eq' | 'neq' | 'in' | 'notIn' | 'blank' | 'notBlank' | 'gt' | 'gte' | 'lt' | 'lte';
  value?: string;
  values?: string[];
}

/** One side of a metric: what is counted or added up, and over which rows. */
export interface MetricPart {
  agg: 'rows' | 'countDistinct' | 'sum' | 'avg' | 'min' | 'max';
  column?: string;
  filters?: MetricFilter[];
}

/**
 * A named business metric: numerator, optional denominator, the filters both share and the date it
 * is counted on. Saved metrics become measures, so every tool computes them the same way.
 */
export interface MetricDefinition {
  name: string;
  /** other names people use for it ("logo churn", "attrition rate") */
  aliases?: string[];
  /** the table it is computed on, by name */
  table: string;
  numerator: MetricPart;
  denominator?: MetricPart;
  /** applied to numerator and denominator */
  filters?: MetricFilter[];
  /** the date periods are read from for this metric */
  timeBasis?: string;
  /** a ratio shown as a percentage */
  percent?: boolean;
  /** a fixed multiplier (12 for ARR from MRR) */
  multiplier?: number;
  description?: string;
  source?: string;
}

/** A word of the workbook's own vocabulary: "bookings" means Billed, "active" means Status Active. */
export interface TermDefinition {
  phrase: string;
  /** what to read instead, in words the interpreter understands (a column, a measure, a value) */
  means: string;
  /** typed by a person, or saved from a correction the person approved */
  source?: 'person' | 'correction';
  note?: string;
}

export interface BusinessDefinitions {
  /** by table id, so a renamed table keeps its definition */
  tables?: Record<string, TableDefinition>;
  metrics?: MetricDefinition[];
  terms?: TermDefinition[];
  /** ISO time of the last change */
  updated?: string;
}
