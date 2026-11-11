// Requests to use a part of MeeBI, not questions about the numbers: "build a dashboard", "autopilot",
// "clean my data", "export to Excel", "make a pivot table". Each is answered with what that part does
// and a button that opens it, instead of a query read from the words (which picked random columns).

import type { Model } from '../model';
import type { Reply } from './types';

/** A button under an answer: `command` is the id of an app command (the same ones as the command palette). */
export interface AppLink { label: string; command: string }

const LEAD = String.raw`^(?:please\s+|can\s+you\s+|could\s+you\s+|i\s+want\s+(?:to\s+)?|i\s+need\s+(?:to\s+)?|help\s+me\s+|let'?s\s+)*`;
const MAKE = String.raw`(?:auto[\s-]?(?:build|make|create|generate)|build|make|create|generate|design|give\s+me|show\s+me|set\s+up|prepare)`;
const THE = String.raw`(?:an?\s+|the\s+|some\s+|my\s+|a\s+few\s+|full\s+|complete\s+|whole\s+|quick\s+|nice\s+|good\s+|interactive\s+|automatic\s+|auto[\s-]?)*`;
const ON = String.raw`(?:\s+(?:for|of|from|on|with|using)\s+(?:this|the|my|all\s+(?:the|my)?)?\s*(?:data|sheet|table|workbook|file|dataset|numbers)s?)?(?:\s+(?:automatically|for\s+me|please|now))*\s*[.!?]*$`;

const DASHBOARD = new RegExp(`${LEAD}(?:${MAKE}\\s+)?${THE}(?:dash\\s*boards?|kpi\\s*(?:cards?|dashboards?|tiles?)|scorecards?|analytics\\s+pages?)${ON}`, 'i');
const AUTOPILOT = new RegExp(`${LEAD}(?:run\\s+|start\\s+|use\\s+)?(?:the\\s+)?(?:auto[\\s-]?pilot|auto[\\s-]?build(?:\\s+(?:dashboards?|everything|it|all))?|do\\s+everything\\s+(?:for\\s+me|automatically))${ON}`, 'i');
const REPORT = new RegExp(`${LEAD}${MAKE}\\s+${THE}(?:(?:full|summary|business|management|executive|pdf|printable|consolidated)\\s+)?reports?${ON}`, 'i');
const CLEAN = new RegExp(`${LEAD}(?:clean|cleanse|fix|tidy|scrub|sanitise|sanitize|check)(?:\\s+up)?\\s+${THE}(?:messy\\s+|dirty\\s+|raw\\s+)?(?:data|table|dataset|file|columns?|values)(?:\\s+(?:quality|problems|issues|errors))?${ON}|${LEAD}(?:data\\s+(?:cleaning|quality|cleanup|clean[\\s-]?up))(?:\\s+check)?\\s*[.!?]*$`, 'i');
const EXPORT = new RegExp(`${LEAD}(?:export|download|save|convert)\\s+(?:(?:this|it|everything|all|the\\s+(?:data|workbook|file|sheet|report|dashboard))\\s+)?(?:to|as|in|into)\\s+(?:an?\\s+)?(excel|xlsx|xls|open\\s*document|ods|libre\\s*office|power\\s*bi|pbit|pbix|pdf|meebi)(?:\\s+(?:file|format|workbook|sheet))?\\s*[.!?]*$`, 'i');
const PIVOT = new RegExp(`${LEAD}(?:${MAKE}|insert|add|open)\\s+${THE}pivot(?:\\s*tables?|s)?${ON}`, 'i');
const INSIGHTS = new RegExp(`${LEAD}(?:${MAKE}\\s+|find\\s+|show\\s+|get\\s+|any\\s+)?${THE}(?:auto(?:matic)?\\s+)?(?:insights?|key\\s+findings)${ON}`, 'i');

function hasData(model: Model): boolean {
  return model.wb.tables.some(t => !t.dateTable && !t.calcTable && Math.max(0, t.endRow - t.headerRow) > 0);
}

/** An answer for a request to use part of the app, or null when the words are a question about the data. */
export function appAnswer(asked: string, model: Model): Reply | null {
  const q = asked.trim().replace(/\s+/g, ' ');
  if (!q || q.length > 120) return null;
  const data = hasData(model);
  const reply = (text: string, open: AppLink[], points: string[] = []): Reply => ({ text, points, open, followUps: [], confidence: 0.95 });
  const ex = EXPORT.exec(q);
  if (ex) {
    const f = ex[1].toLowerCase().replace(/\s+/g, '');
    if (f === 'pdf') return reply('To make a PDF, print to "Save as PDF": the sheet prints as cells, or the consolidated report prints every visual with its analysis.', [{ label: 'Print this sheet', command: 'print:sheet' }, { label: 'Consolidated report', command: 'print:consolidated' }]);
    if (/^(?:powerbi|pbit|pbix)$/.test(f)) return reply('The dashboard exports as a Power BI Desktop template (.pbit), with the tables, measures, relationships and report pages.', [{ label: 'Export to Power BI', command: 'export:pbi' }]);
    if (/^(?:opendocument|ods|libreoffice)$/.test(f)) return reply('The workbook exports as an OpenDocument spreadsheet (.ods) for LibreOffice and other office apps.', [{ label: 'Export to .ods', command: 'export:ods' }]);
    if (f === 'meebi') return reply('Save as .meebi keeps everything: sheets, formulas, the data model, pivots and report pages. You can also save a copy with a password.', [{ label: 'Save as .meebi', command: 'save' }, { label: 'Save with a password', command: 'save-encrypted' }]);
    return reply('The workbook exports to Excel (.xlsx) with its sheets, formulas, formats, tables and pivots.', [{ label: 'Export to Excel', command: 'export' }]);
  }
  if (!data) return null;
  if (AUTOPILOT.test(q)) return reply('Autopilot cleans the data, builds dashboard pages and shows the main insights in one go. Recommended dashboards lets you pick the pages first.', [{ label: 'Run Autopilot', command: 'autopilot' }, { label: 'Pick from recommended dashboards', command: 'recommend' }]);
  if (DASHBOARD.test(q)) return reply('I can build complete dashboards from this data: KPI cards, trends, breakdowns and slicers that filter each other. Pick from the recommended dashboards, or let Autopilot build them all.', [{ label: 'Recommended dashboards', command: 'recommend' }, { label: 'Autopilot: build everything', command: 'autopilot' }], ['To build one chart, ask for it by name, for example "chart of sales by region".']);
  if (REPORT.test(q)) return reply('There are three kinds of report: dashboard pages you click through, the consolidated report (every visual with its analysis, ready to print), and a paginated report that prints a table as pages.', [{ label: 'Recommended dashboards', command: 'recommend' }, { label: 'Consolidated report', command: 'print:consolidated' }, { label: 'Paginated report', command: 'paginated' }]);
  if (CLEAN.test(q)) return reply('Data Doctor checks every column for problems (extra spaces, numbers stored as text, mixed dates, duplicates, blanks) and fixes the ones you tick. Data Fixer does the same on a selected range.', [{ label: 'Open Data Doctor', command: 'doctor' }, { label: 'Data Fixer', command: 'dataFixer' }]);
  if (PIVOT.test(q)) return reply('Pivot tables summarise the rows by any fields, with subtotals and % of total. Name the fields to get one straight away, for example "pivot sales by region and category".', [{ label: 'Open pivot tables', command: 'view:pivot' }]);
  if (INSIGHTS.test(q)) return reply('Insights scans the data for trends, spikes, top contributors and changes; the anomaly scan adds outliers, shifts and seasonality.', [{ label: 'Show insights', command: 'insights' }, { label: 'Scan for anomalies', command: 'anomalies' }]);
  return null;
}
