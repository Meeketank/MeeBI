// Ask can start the Excel tools from a plain request: "clean this data", "summarise this sheet",
// "convert to JSON", "compare with another file", "read this screenshot". Returns the tool to open.

import type { ToolId } from '../tools/ToolsHub';

const RULES: { tool: ToolId; re: RegExp; reply: string }[] = [
  { tool: 'image', re: /\b(?:screenshot|image|photo|picture|camera|scan(?:ned)?|ocr)\b.*\b(?:excel|sheet|table|spreadsheet|data|convert|extract|read)\b|\b(?:convert|extract|read|turn)\b.*\b(?:screenshot|image|photo|picture)\b/i, reply: 'Opening Image to Excel. Choose a picture, paste a screenshot or use the camera.' },
  { tool: 'reconcile', re: /\b(?:reconcile|reconciliation)\b|\b(?:compare|match)\b.*\b(?:columns?|lists?|names|files?|sheets?)\b.*\b(?:missing|duplicates?|mismatch|against|with)\b|\bwhat(?:'s| is)? missing (?:from|in)\b|\bfind (?:the )?(?:missing|duplicate)\b.*\b(?:between|across|in)\b/i, reply: 'Opening Reconciliation. Add the files, pick what to compare in each, and choose with or without sequence.' },
  { tool: 'fixer', re: /\b(?:clean|fix|tidy|repair)\b.*\b(?:data|sheet|table|spreadsheet|mess|errors?|duplicates?)\b|\b(?:remove|delete|find)\b.*\bduplicates?\b|\bdata fixer\b/i, reply: 'Opening the Data Fixer. It lists every change before you keep it.' },
  { tool: 'debug', re: /\b(?:debug|check|find|fix)\b.*\bformulas?\b|\bformulas?\b.*\b(?:wrong|errors?|broken|not working|#ref|#n\/a|#value)\b/i, reply: 'Opening the Formula Debugger. It scans this sheet for formula errors.' },
  { tool: 'format', re: /\b(?:auto(?:matically)?\s*)?format\b.*\b(?:sheet|table|spreadsheet|workbook)\b|\borgani[sz]e (?:this|the) (?:sheet|spreadsheet)\b/i, reply: 'Opening Automatic Formatting.' },
  { tool: 'english', re: /\b(?:write|make|give me|create|build)\b.*\bformula\b|\bformula (?:to|for|that)\b|\bhow (?:do i|to)\b.*\bin excel\b/i, reply: 'Opening English to Formula. Say what you want and it writes the formula with your column names.' },
  { tool: 'analyze', re: /\b(?:summari[sz]e|summary of|describe|analy[sz]e|overview of)\b.*\b(?:sheet|spreadsheet|file|workbook|table)\b|\bwhat(?:'s| is)? in (?:this|the) (?:sheet|file|spreadsheet)\b/i, reply: 'Opening the Data Analyzer for a plain-English summary.' },
  { tool: 'versions', re: /\b(?:compare|diff|what changed)\b.*\b(?:versions?|workbooks?|two files|old|new)\b/i, reply: 'Opening Version Comparison. Choose the two versions.' },
  { tool: 'translate', re: /\b(?:convert|translate|export|change)\b.*\b(?:to|into|as)\b\s*(?:a\s+)?(?:csv|tsv|json|xml|html|markdown|sql|yaml)\b/i, reply: 'Opening the Format Translator.' },
  { tool: 'paste', re: /\b(?:paste|pasted|copied)\b.*\b(?:wrong|broken|messy|one (?:cell|column)|single column|not working)\b/i, reply: 'Opening Smart Paste Repair.' },
];

export function toolRequest(text: string): { tool: ToolId; reply: string } | null {
  const t = text.trim();
  if (t.length < 6 || t.length > 240) return null;
  for (const r of RULES) if (r.re.test(t)) return { tool: r.tool, reply: r.reply };
  return null;
}
