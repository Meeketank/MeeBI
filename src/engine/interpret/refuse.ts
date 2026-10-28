// Requests MeeBI cannot work out safely, said plainly instead of forcing a familiar calculation onto
// them. Each rule names what is missing; nothing runs. A rule stands down when the data has a column
// that answers to the words ("Inflation Adjusted Sales", "Population").

import type { Schema } from './schema';
import type { Clarification } from './query';

const RULES: { re: RegExp; why: string; column?: RegExp; dateOnly?: true }[] = [
  { re: /\b(?:business|working|work)\s+days?\b|\bexcluding\s+(?:weekends|holidays)\b|\bweekdays?\s+only\b/i, why: 'there is no working-day calendar (weekends and holidays) in the workbook, so business days cannot be counted', column: /business\s*day|working\s*day|holiday/i },
  { re: /\b(?:pacific|eastern|central|mountain|indian|india|london|european)\s+(?:standard\s+|daylight\s+)?time\b|\btime\s*zones?\b|\btimezone\b|\b(?:utc|gmt|pst|pdt|est|edt|cet|cest|bst)\b|\bby\s+(?:the\s+)?hour\b|\bhourly\b|\bper\s+hour\b/i, why: 'the dates have no time of day or time zone, so they cannot be moved between time zones or split by hour', column: /time|timestamp|datetime|hour/i, dateOnly: true },
  { re: /\b(?:adjusted\s+for\s+inflation|inflation[\s-]+adjusted|real\s+terms|constant\s+(?:prices|dollars|rupees)|cpi[\s-]+adjusted|deflated)\b/i, why: 'there is no price index in the workbook to adjust by', column: /inflation|cpi|deflator|real/i },
  { re: /\bseasonally[\s-]+adjusted|\bdeseasonali[sz]ed?\b|\bseasonal\s+adjustment\b/i, why: 'a seasonal adjustment needs a model of the seasons that the request does not give', column: /seasonal/i },
  { re: /\bper\s+capita\b|\bper\s+(?:head\s+of\s+)?population\b|\bper\s+person\s+living\b/i, why: 'there is no population figure to divide by', column: /population|people|residents|inhabitants/i },
  { re: /\bnet\s+of\s+([a-z]+(?:\s+[a-z]+)?)/i, why: 'there is nothing in the data called "$1" to take off' },
  { re: /\b(?:similar\s+to|lookalikes?\s+(?:of|for)|resembling)\s+[a-z0-9]/i, why: 'which rows count as "similar" needs a rule (which columns, how close) that the request does not give' },
  { re: /\b(?:excluding|without|remove|removing|drop|dropping|ignore|ignoring|no)\s+(?:the\s+)?outliers?\b/i, why: 'an outlier needs a rule (for example, more than three times the median) that the request does not give' },
  { re: /\b(?:cagr|compound(?:ed)?\s+(?:annual\s+)?growth(?:\s+rate)?)\b/i, why: 'compound growth needs a start and an end period and a rule for incomplete years, which the request does not give', column: /cagr|growth/i },
  { re: /\b(?:normali[sz]ed|adjusted|corrected)\s+(?:for|by)\s+([a-z ]+?)(?=[?.!,]|$)/i, why: 'there is nothing in the data to adjust by for "$1"' },
];

/** A reason the request cannot be read safely, as a question back (no choices), or null. */
export function cannotReadSafely(text: string, schema: Schema): Clarification | null {
  for (const r of RULES) {
    const m = r.re.exec(text);
    if (!m) continue;
    if (r.column && schema.fields.some(f => r.column!.test(f.name) && (r.dateOnly ? f.isDate : f.isNumber || f.kind === 'measure'))) continue;
    // "net of refunds" is fine when there is a Refunds column to take off
    if (m[1] && schema.link(m[1], { min: 0.85 }).length) continue;
    const why = r.why.replace('$1', (m[1] ?? '').trim());
    return { question: `I cannot interpret "${m[0].trim()}" safely: ${why}. I have not run anything. Say it another way, or add the missing data or definition first.`, choices: [] };
  }
  return null;
}
