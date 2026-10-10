// Intelligent paste parser for MeeBI
// Converts unformatted or semi-structured text pasted from emails, web pages,
// spreadsheets, or documents into a clean, structured table ready for analysis.

import type { Raw, Workbook } from '../engine/types';
import { createWorkbook, createTable, addSheet, sanitizeSheetName, sanitizeTableName, DEFAULT_ROWS, DEFAULT_COLS } from '../engine/workbook';
import { autoFormatSheet } from '../engine/autoformat';

export interface ParsedTableData {
  title: string;
  sheetName: string;
  tableName: string;
  headers: string[];
  rows: Raw[][];
  detectedFormat: string;
  rowCount: number;
  colCount: number;
  samplePreview: Raw[][];
}

/**
 * Main parser entry point: transforms raw pasted text into structured table data.
 */
export function parsePastedData(rawInput: string): ParsedTableData {
  const cleanInput = normalizePastedText(rawInput);
  if (!cleanInput) {
    return emptyResult();
  }

  // 1. Check for HTML Table markup (e.g. copied rich text containing <table>)
  if (/<table\b[^>]*>/i.test(cleanInput) && /<\/table>/i.test(cleanInput)) {
    const htmlRes = parseHtmlTable(cleanInput);
    if (htmlRes && htmlRes.rows.length > 0) return buildResult(htmlRes);
  }

  // 2. Check for Markdown Table (| col1 | col2 |)
  const allLines = cleanInput.split('\n').map(l => l.trim());
  const pipeLines = allLines.filter(l => l.startsWith('|') && l.endsWith('|'));
  if (pipeLines.length >= 2) {
    const mdRes = parseMarkdownTable(pipeLines);
    if (mdRes && mdRes.rows.length > 0) return buildResult(mdRes);
  }

  // 3. Check for Tab-separated text (standard copy from Excel, Google Sheets, or web tables)
  const tabLines = cleanInput.split('\n').filter(l => l.trim().length > 0);
  const tabCounts = tabLines.map(l => (l.match(/\t/g) || []).length);
  const maxTabs = Math.max(...tabCounts, 0);
  if (maxTabs > 0 && tabCounts.filter(c => c > 0).length >= tabLines.length * 0.6) {
    const tsvRes = parseDelimited(tabLines, '\t', 'Tab-separated Table (from Excel/web)');
    if (tsvRes && tsvRes.rows.length > 0) return buildResult(tsvRes);
  }

  // Clean email intros/greetings and trailing sign-offs on non-empty lines
  const nonBlankLines = allLines.filter(l => l.length > 0);
  const { lines, detectedTitle } = extractEmailContent(nonBlankLines);
  if (lines.length === 0) {
    return emptyResult();
  }

  // 3b. A table copied from a web page or PDF that arrived one cell per line: headings first, then each row's cells
  const stacked = parseStackedCells(lines, detectedTitle);
  if (stacked) {
    return buildResult(stacked);
  }

  // 4. Check for Interleaved Email Data with repeated headers (User's Example 1)
  const emailInterleaved = parseEmailInterleaved(lines, detectedTitle);
  if (emailInterleaved) {
    return buildResult(emailInterleaved);
  }

  // 5. Check for Key-Value Records (e.g. "Name: Aashish\nRole: Analytics")
  const kv = parseKeyValueRecords(lines, detectedTitle);
  if (kv) {
    return buildResult(kv);
  }

  // 6. Check for Inline Delimited rows (e.g. "Name - Role" or "Name : Role" or "Name | Role")
  const inline = parseInlineDelimited(lines, detectedTitle);
  if (inline) {
    return buildResult(inline);
  }

  // 7. Check for Sectioned Shortlists (User's Example 2: e.g. "Profile 1 - Online Assessment Shortlist")
  const sectioned = parseSectionedShortlist(lines, detectedTitle);
  if (sectioned) {
    return buildResult(sectioned);
  }

  // 8. Check for CSV / Comma-separated or Semicolon-separated
  const commaCounts = lines.map(l => (l.match(/,/g) || []).length);
  const maxCommas = Math.max(...commaCounts, 0);
  if (maxCommas > 0 && commaCounts.filter(c => c === maxCommas).length >= lines.length * 0.7) {
    const csvRes = parseDelimited(lines, ',', 'Comma-separated (CSV)');
    if (csvRes && csvRes.rows.length > 0) return buildResult(csvRes);
  }

  // 9. Check for Fixed-width / multi-space aligned columns
  const spaceAligned = parseSpaceAligned(lines, detectedTitle);
  if (spaceAligned) {
    return buildResult(spaceAligned);
  }

  // 10. Fallback: Single-column list of items/names
  const singleCol = parseSingleColumn(lines, detectedTitle);
  return buildResult(singleCol);
}

// ---------------------------------------------------------------------------
// Helpers and Specific Parsers
// ---------------------------------------------------------------------------

function normalizePastedText(raw: string): string {
  if (!raw) return '';
  return raw
    .replace(/\uFEFF/g, '') // BOM
    .replace(/\u00A0/g, ' ') // Non-breaking space
    .replace(/[\u200B-\u200D\uFEFF]/g, '') // Zero-width spaces
    .replace(/\r\n/g, '\n')
    .replace(/\r/g, '\n')
    .trim();
}

interface RawParseOutcome {
  title: string;
  sheetName?: string;
  tableName?: string;
  headers: string[];
  rows: Raw[][];
  detectedFormat: string;
}

function emptyResult(): ParsedTableData {
  return {
    title: 'Pasted Data',
    sheetName: 'Sheet1',
    tableName: 'Table1',
    headers: ['Column 1'],
    rows: [],
    detectedFormat: 'Empty text',
    rowCount: 0,
    colCount: 1,
    samplePreview: []
  };
}

function buildResult(outcome: RawParseOutcome): ParsedTableData {
  // Clean and deduplicate headers
  const headers = cleanHeaders(outcome.headers);
  const rawRows = outcome.rows.map(r => {
    // ensure row has correct length and cast numbers
    const cleanRow: Raw[] = [];
    for (let i = 0; i < headers.length; i++) {
      const v = r[i];
      if (v === undefined || v === null || v === '') {
        cleanRow.push(null);
      } else if (typeof v === 'string') {
        const trimmed = v.trim();
        // check if numeric
        if (/^-?\d+(\.\d+)?$/.test(trimmed) && !/^0\d+/.test(trimmed) && trimmed.length <= 15) {
          cleanRow.push(Number(trimmed));
        } else {
          cleanRow.push(trimmed);
        }
      } else {
        cleanRow.push(v);
      }
    }
    return cleanRow;
  });

  const baseName = outcome.sheetName || outcome.title || 'Shortlist';
  const cleanSheetName = sanitizeSheetName(baseName.replace(/[-:]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 31)) || 'Data';
  const cleanTableName = sanitizeTableName(outcome.tableName || baseName.replace(/[^a-zA-Z0-9_]/g, '') || 'Shortlist');

  return {
    title: outcome.title || 'Shortlist Data',
    sheetName: cleanSheetName,
    tableName: cleanTableName,
    headers,
    rows: rawRows,
    detectedFormat: outcome.detectedFormat,
    rowCount: rawRows.length,
    colCount: headers.length,
    samplePreview: rawRows.slice(0, 5)
  };
}

function cleanHeaders(headers: string[]): string[] {
  if (!headers || headers.length === 0) return ['Column 1'];
  const seen = new Map<string, number>();
  return headers.map((h, i) => {
    let clean = (h || `Column ${i + 1}`).trim().replace(/\s+/g, ' ');
    if (!clean) clean = `Column ${i + 1}`;
    const lower = clean.toLowerCase();
    const count = seen.get(lower) || 0;
    seen.set(lower, count + 1);
    if (count > 0) clean = `${clean}_${count + 1}`;
    return clean;
  });
}

/**
 * Strips email envelopes like "Dear Candidates,", "Please find below the shortlist",
 * and signatures like "Thanks & Regards, Placement Committee".
 */
function extractEmailContent(allLines: string[]): { lines: string[]; detectedTitle?: string } {
  const isGreetingOrIntro = (s: string) => {
    const l = s.trim().toLowerCase();
    return /^(dear\b|hi\b|hello\b|greetings|good\s+(morning|afternoon|evening)|pfa\b|please\s+find|fyi\b|subject:|from:|to:|date:|sent:)/i.test(l) ||
      /^pfa\s+(the\s+)?(list|shortlist|sheet|file|details)/i.test(l) ||
      /^the\s+following\s+candidates/i.test(l) ||
      /^following\s+is\s+the\s+list/i.test(l) ||
      /^candidates\s+shortlisted\s+for/i.test(l) ||
      /^list\s+of\s+shortlisted/i.test(l) ||
      /^shortlist(ed)?\s+for/i.test(l);
  };

  const isSignOffOrFooter = (s: string) => {
    const l = s.trim().toLowerCase();
    return /^(thanks\b|regards\b|warm\s+regards|best\s+regards|kind\s+regards|thanks\s*(&|and)\s*regards|cheers|sincerely|yours\s+truly)/i.test(l) ||
      /^(campus\s+placement|placement\s+cell|placement\s+committee|hr\s+team|recruitment\s+team|training\s+(&|and)\s+placement)/i.test(l) ||
      /^(sent\s+from\s+my|sent\s+from\s+outlook|sent\s+from\s+mail)/i.test(l) ||
      /^(disclaimer\b|this\s+email\s+and\s+any\s+attachments|confidential\b)/i.test(l) ||
      /^all\s+the\s+best/i.test(l);
  };

  const isDataOrHeader = (s: string) => {
    const l = s.toLowerCase();
    return /candidate|applicant|student|name\s+of|roll\s*applied|role\s*applied|preference/i.test(l) ||
      /^f\s+the\s+candidate/i.test(l) ||
      /associate\s+consultant|consultant|analyst|engineer|developer/i.test(l);
  };

  let start = 0;
  let detectedTitle: string | undefined;

  // Check top lines for greetings or title
  while (start < allLines.length && start < 10) {
    const line = allLines[start];
    if (isGreetingOrIntro(line)) {
      if (/shortlist|candidates/i.test(line) && !detectedTitle) {
        detectedTitle = line.replace(/^(please\s+find\s+(below\s+)?(the\s+)?|pfa\s+(the\s+)?)/i, '').replace(/[:.]\s*$/, '').trim();
      }
      start++;
    } else if (isDataOrHeader(line)) {
      break;
    } else {
      break;
    }
  }

  let end = allLines.length;
  for (let i = allLines.length - 1; i >= Math.max(start, allLines.length - 8); i--) {
    if (isSignOffOrFooter(allLines[i])) {
      end = i;
    } else {
      break;
    }
  }

  const lines = allLines.slice(start, end).filter(l => l.length > 0);
  return { lines, detectedTitle };
}

/**
 * Handles User Example 1:
 * Email copies with repeated headers at top and alternating candidate names & roles.
 */
function parseEmailInterleaved(lines: string[], detectedTitle?: string): RawParseOutcome | null {
  const isHeaderLine = (s: string) => {
    const l = s.toLowerCase();
    return /candidate|applicant|student|name\s+of\s+the|roll\s*applied|role\s*applied|preference|status|cgpa|branch|department|qualification|gender|location|email|phone/i.test(l) ||
      /^f\s+the\s+candidate/i.test(l) || // truncated selection "Name o"
      /^preference\s*\d+/i.test(l) ||
      /^roll\s*applied/i.test(l) ||
      /^role\s*applied/i.test(l);
  };

  // Find where header repetition ends
  let headerEndIdx = 0;
  while (headerEndIdx < lines.length && headerEndIdx < 40 && isHeaderLine(lines[headerEndIdx])) {
    headerEndIdx++;
  }

  let detectedHeaders: string[] = [];
  if (headerEndIdx >= 2) {
    const headerBlock = lines.slice(0, headerEndIdx);
    const seen = new Set<string>();
    for (let i = 0; i < headerBlock.length; i++) {
      let h = headerBlock[i].replace(/^f\s+the\s+candidate/i, 'Candidate Name').replace(/^name\s+of\s+(the\s+)?candidate/i, 'Candidate Name').trim();
      // Combine "Roll Applied..." + "Preference 1" into single header "Role Applied / Preference"
      if (/roll|role/i.test(h) && i + 1 < headerBlock.length && /preference/i.test(headerBlock[i + 1])) {
        h = 'Role Applied (Preference 1)';
        i++;
      }
      const norm = h.toLowerCase().replace(/[^a-z0-9]/g, '');
      if (!seen.has(norm)) {
        seen.add(norm);
        detectedHeaders.push(h);
      }
    }
  }

  const dataLines = lines.slice(headerEndIdx);
  if (dataLines.length < 2) return null;

  // Indicators that a line is a job role / designation
  const isRoleLike = (s: string) => {
    return /associate|consultant|analyst|engineer|developer|manager|lead|intern|specialist|officer|risk|tech|fsrm|cyber|digital|analytics|audit|assurance|tax|advisory|sap|sales|marketing/i.test(s) ||
      /\b(fsrm|sap|cyber|ai|ml|it|hr)\b/i.test(s) ||
      /\([a-z\s-]+\)/i.test(s) ||
      /\s-\s/.test(s);
  };

  // Check alternating stride 2: even = name, odd = role
  let roleCountOdd = 0;
  let roleCountEven = 0;
  const sampleCount = Math.min(dataLines.length, 40);
  for (let i = 0; i < sampleCount; i++) {
    if (isRoleLike(dataLines[i])) {
      if (i % 2 === 1) roleCountOdd++;
      else roleCountEven++;
    }
  }

  const isStride2 = (roleCountOdd >= 2 && roleCountOdd >= sampleCount * 0.3 && roleCountEven <= 2) ||
                    (detectedHeaders.length === 2 && dataLines.length >= 4);

  if (isStride2) {
    const col1 = detectedHeaders[0] || 'Candidate Name';
    const col2 = detectedHeaders[1] || 'Role Applied';
    const rows: Raw[][] = [];
    for (let i = 0; i < dataLines.length; i += 2) {
      const name = dataLines[i];
      const role = dataLines[i + 1] || '';
      if (name) rows.push([name, role]);
    }
    return {
      title: detectedTitle || 'Shortlisted Candidates',
      sheetName: 'Shortlist',
      tableName: 'Shortlist',
      headers: [col1, col2],
      rows,
      detectedFormat: 'Email Shortlist (Candidate & Role)'
    };
  }

  // Check stride 3: e.g. Name, Roll No, Role/Department
  if (dataLines.length >= 6 && detectedHeaders.length === 3 && dataLines.length % 3 === 0) {
    const rows: Raw[][] = [];
    for (let i = 0; i < dataLines.length; i += 3) {
      rows.push([dataLines[i], dataLines[i + 1], dataLines[i + 2]]);
    }
    return {
      title: detectedTitle || 'Candidate List',
      sheetName: 'Candidates',
      tableName: 'Candidates',
      headers: detectedHeaders,
      rows,
      detectedFormat: 'Email 3-Column List'
    };
  }

  return null;
}

/**
 * Handles User Example 2:
 * Sections like "Profile 1 - Online Assessment Shortlist", followed by names.
 */
function parseSectionedShortlist(lines: string[], detectedTitle?: string): RawParseOutcome | null {
  const isSectionHeader = (s: string) => {
    if (/^[A-Za-z0-9 _-]{2,20}:\s+\S+/.test(s) && !/^(profile|round|batch)\s*\d+:/i.test(s)) return false;
    return /^(profile|round|batch|group|category|section|list|shortlist|track|slot|stream)\s*[\d\w\-:]+/i.test(s) ||
      /\b(online assessment shortlist|interview shortlist|assessment shortlist|selected candidates|final shortlist)\b/i.test(s);
  };

  const sections: { title: string; items: string[] }[] = [];
  let currentSection: string | null = null;
  let currentItems: string[] = [];

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    // Check if line is a section header, OR if line 0 is a prominent title
    const isFirstLineTitle = i === 0 && lines.length > 2 && line.length < 80 && (
      isSectionHeader(line) || /shortlist|assessment|candidates|selected/i.test(line)
    );

    if (isSectionHeader(line) || isFirstLineTitle) {
      if (currentSection || currentItems.length > 0) {
        sections.push({ title: currentSection || 'Shortlist', items: currentItems });
      }
      currentSection = line;
      currentItems = [];
    } else {
      currentItems.push(line);
    }
  }

  if (currentSection || currentItems.length > 0) {
    sections.push({ title: currentSection || 'Shortlist', items: currentItems });
  }

  if (sections.length === 1 && sections[0].items.length > 0) {
    const title = sections[0].title || detectedTitle || 'Candidate Shortlist';
    const rows = sections[0].items.map(name => [name]);
    return {
      title,
      sheetName: title.slice(0, 31),
      tableName: 'Shortlist',
      headers: ['Candidate Name'],
      rows,
      detectedFormat: 'Profile Shortlist'
    };
  }

  if (sections.length > 1) {
    const rows: Raw[][] = [];
    for (const sec of sections) {
      for (const item of sec.items) {
        rows.push([item, sec.title]);
      }
    }
    return {
      title: detectedTitle || 'Combined Assessment Shortlist',
      sheetName: 'All Shortlists',
      tableName: 'Shortlists',
      headers: ['Candidate Name', 'Profile / Category'],
      rows,
      detectedFormat: 'Multi-Profile Shortlist'
    };
  }

  return null;
}

/**
 * Handles Key-Value pairs like:
 * Name: Aashish Desai
 * Role: Analytics
 */
function parseKeyValueRecords(lines: string[], detectedTitle?: string): RawParseOutcome | null {
  const kvRegex = /^([A-Za-z0-9 _-]{2,30})\s*[:=]\s*(.*)$/;
  let kvCount = 0;
  for (const l of lines.slice(0, 15)) {
    if (kvRegex.test(l)) kvCount++;
  }
  if (kvCount < 2) return null;

  const records: Record<string, string>[] = [];
  let current: Record<string, string> = {};
  const allKeys = new Set<string>();

  for (const l of lines) {
    const m = l.match(kvRegex);
    if (m) {
      const key = m[1].trim();
      const val = m[2].trim();
      if (current[key] !== undefined) {
        records.push(current);
        current = {};
      }
      current[key] = val;
      allKeys.add(key);
    } else if (Object.keys(current).length > 0) {
      records.push(current);
      current = {};
    }
  }
  if (Object.keys(current).length > 0) records.push(current);
  if (records.length === 0) return null;

  const headers = Array.from(allKeys);
  const rows = records.map(rec => headers.map(h => rec[h] || ''));
  return {
    title: detectedTitle || 'Records',
    sheetName: 'Records',
    tableName: 'Records',
    headers,
    rows,
    detectedFormat: 'Key-Value Records'
  };
}

/**
 * Handles inline separated rows like:
 * "Aashish Desai - Associate Consultant - Analytics"
 * "1. Divanshi Jain : FSRM"
 */
function parseInlineDelimited(lines: string[], detectedTitle?: string): RawParseOutcome | null {
  const seps = [' - ', ' : ', ' | '];
  for (const sep of seps) {
    const count = lines.filter(l => l.includes(sep)).length;
    if (count >= lines.length * 0.7 && lines.length >= 2) {
      const cleanLines = lines.map(l => l.replace(/^\d+[\.\)]\s*/, ''));
      const rows = cleanLines.map(l => {
        const parts = l.split(sep).map(p => p.trim());
        if (parts.length > 2 && sep === ' - ') {
          return [parts[0], parts.slice(1).join(' - ')];
        }
        return parts;
      });
      const colCount = Math.max(...rows.map(r => r.length));
      const headers = ['Candidate Name', 'Role / Details', 'Column 3', 'Column 4'].slice(0, colCount);
      return {
        title: detectedTitle || 'Pasted List',
        sheetName: 'Shortlist',
        tableName: 'Shortlist',
        headers,
        rows,
        detectedFormat: `Separated by "${sep.trim()}"`
      };
    }
  }
  return null;
}

/**
 * Handles multi-space aligned columns (fixed-width/tabular text).
 */
function parseSpaceAligned(lines: string[], detectedTitle?: string): RawParseOutcome | null {
  const multiSpaceCount = lines.filter(l => /\s{2,}/.test(l)).length;
  if (multiSpaceCount >= lines.length * 0.7 && lines.length >= 2) {
    const rows = lines.map(l => l.split(/\s{2,}/).map(c => c.trim()).filter(Boolean));
    const maxC = Math.max(...rows.map(r => r.length));
    if (maxC > 1) {
      const headers = rows[0];
      const dataRows = rows.slice(1);
      return {
        title: detectedTitle || 'Table Data',
        sheetName: 'Data',
        tableName: 'Data',
        headers: headers.map((h, i) => h || `Column ${i + 1}`),
        rows: dataRows,
        detectedFormat: 'Space-aligned Columns'
      };
    }
  }
  return null;
}

/**
 * Fallback: Single column list (stripping numbering, bullets).
 */
/** The shape of a cell, for telling columns apart: a whole number, a number, a date, or text. */
function cellShape(v: string): 'int' | 'num' | 'date' | 'text' {
  const t = v.replace(/[,\s]/g, '');
  if (/^[-+]?\d+$/.test(t)) return 'int';
  if (/^[-+]?(?:[$€£₹]|rs\.?)?\d*\.?\d+%?$/i.test(t)) return 'num';
  if (/^\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}$/.test(t) || /^\d{1,2}\s+[a-z]{3,9},?\s+\d{2,4}$/i.test(v.trim())) return 'date';
  return 'text';
}

/**
 * Cells pasted one per line ("Sr. No.", "Program", "Current Sem", "1", "MBA (Tech)", "Sem IX", "2", ...).
 * Tries each column count: the first lines are headings (words, not numbers), the rest fill rows of that
 * many cells, and every column keeps one shape all the way down. A column of numbers under a word heading,
 * or a running 1, 2, 3, is what shows the count is right; a plain list of names never has one.
 */
function parseStackedCells(lines: string[], detectedTitle?: string): RawParseOutcome | null {
  const n = lines.length;
  let best: { k: number; score: number } | null = null;
  for (let k = 2; k <= Math.min(20, Math.floor(n / 2)); k++) {
    const body = n - k;
    if (body < k || body % k !== 0) continue;
    const head = lines.slice(0, k);
    if (head.some(h => cellShape(h) !== 'text' || h.length > 60)) continue;
    if (new Set(head.map(h => h.toLowerCase())).size < k) continue;
    const rows = body / k;
    let consistent = 0, telling = 0;
    for (let j = 0; j < k; j++) {
      const col = Array.from({ length: rows }, (_, r) => lines[k + r * k + j]);
      const shapes = col.map(cellShape);
      const top = (['int', 'num', 'date', 'text'] as const).map(sh => shapes.filter(x => x === sh).length).sort((a, b) => b - a)[0];
      if (top / rows >= 0.8) consistent++;
      const numeric = shapes.every(x => x !== 'text');
      const running = shapes.every(x => x === 'int') && col.every((v, i) => i === 0 || +v.replace(/\D/g, '') === +col[i - 1].replace(/\D/g, '') + 1);
      // a heading-like word sitting in a data cell means this count lines the rows up wrongly
      if (running) telling += 2; else if (numeric) telling += 1;
    }
    if (consistent < k || !telling) continue;
    // a column count that is a multiple of the real one puts two records on one row; its headings would hold data
    const score = telling / k + (lines.slice(k).some(v => head.includes(v)) ? -1 : 0);
    if (!best || score > best.score + 1e-9) best = { k, score };
  }
  if (!best) return null;
  const k = best.k;
  const headers = cleanHeaders(lines.slice(0, k));
  const rows: Raw[][] = [];
  for (let i = k; i + k <= n; i += k) rows.push(lines.slice(i, i + k).map(v => { const t = v.replace(/,/g, ''); return /^[-+]?\d+(?:\.\d+)?$/.test(t) ? Number(t) : v; }));
  const title = detectedTitle || 'Pasted Table';
  return { title, sheetName: title.slice(0, 31), tableName: 'Table', headers, rows, detectedFormat: 'Table pasted one cell per line' };
}

function parseSingleColumn(lines: string[], detectedTitle?: string): RawParseOutcome {
  const cleanItems = lines
    .map(l => l.replace(/^[\d+*•\-\)]+\.?\s*/, '').trim())
    .filter(Boolean);

  const title = detectedTitle || 'Pasted List';
  return {
    title,
    sheetName: title.slice(0, 31),
    tableName: 'Items',
    headers: ['Candidate Name'],
    rows: cleanItems.map(it => [it]),
    detectedFormat: 'Single-column List'
  };
}

/**
 * HTML table parser.
 */
function parseHtmlTable(html: string): RawParseOutcome | null {
  const rows: string[][] = [];
  const trMatches = html.match(/<tr\b[^>]*>[\s\S]*?<\/tr>/gi) || [];
  for (const tr of trMatches) {
    const cells: string[] = [];
    const cellMatches = tr.match(/<(th|td)\b[^>]*>[\s\S]*?<\/\1>/gi) || [];
    for (const cell of cellMatches) {
      const clean = cell
        .replace(/<[^>]+>/g, ' ')
        .replace(/&nbsp;/gi, ' ')
        .replace(/&amp;/gi, '&')
        .replace(/&lt;/gi, '<')
        .replace(/&gt;/gi, '>')
        .replace(/\s+/g, ' ')
        .trim();
      cells.push(clean);
    }
    if (cells.length > 0) rows.push(cells);
  }
  if (rows.length === 0) return null;

  const headers = rows[0].map((h, i) => h || `Column ${i + 1}`);
  const dataRows = rows.slice(1);
  return {
    title: 'Pasted Table',
    sheetName: 'Table',
    tableName: 'Table',
    headers,
    rows: dataRows,
    detectedFormat: 'HTML Table'
  };
}

/**
 * Markdown table parser.
 */
function parseMarkdownTable(lines: string[]): RawParseOutcome | null {
  const grid = lines
    .map(l => l.replace(/^\|/, '').replace(/\|$/, '').split('|').map(c => c.trim()))
    .filter(row => !row.every(c => /^[-:\s]+$/.test(c)));

  if (grid.length < 1) return null;
  const headers = grid[0].map((h, i) => h || `Column ${i + 1}`);
  const dataRows = grid.slice(1);
  return {
    title: 'Markdown Table',
    sheetName: 'Data',
    tableName: 'Data',
    headers,
    rows: dataRows,
    detectedFormat: 'Markdown Table'
  };
}

/**
 * Generic delimiter parser (CSV, TSV).
 */
function parseDelimited(lines: string[], delim: string, formatName: string): RawParseOutcome | null {
  if (lines.length === 0) return null;
  const grid = lines.map(l => l.split(delim).map(c => c.trim()));
  const headers = grid[0].map((h, i) => h || `Column ${i + 1}`);
  const dataRows = grid.slice(1);
  return {
    title: 'Imported Data',
    sheetName: 'Data',
    tableName: 'Data',
    headers,
    rows: dataRows,
    detectedFormat: formatName
  };
}

// ---------------------------------------------------------------------------
// Workbook & Sheet creation helpers
// ---------------------------------------------------------------------------

/**
 * Creates a brand new Workbook populated with the parsed table.
 */
export function createWorkbookFromPastedData(parsed: ParsedTableData): Workbook {
  const wb = createWorkbook(parsed.title || parsed.sheetName || 'Pasted Data');
  const sheet = wb.sheets[0];
  sheet.name = sanitizeSheetName(parsed.sheetName || 'Data');

  const gridRows: Raw[][] = [
    parsed.headers,
    ...parsed.rows
  ];
  sheet.rows = gridRows;
  sheet.rowCount = Math.max(DEFAULT_ROWS, gridRows.length + 50);
  sheet.colCount = Math.max(DEFAULT_COLS, parsed.headers.length + 5);

  const range = { r1: 0, c1: 0, r2: gridRows.length - 1, c2: parsed.headers.length - 1 };
  const { wb: wbWithTable } = createTable(wb, sheet.id, range, parsed.tableName || parsed.sheetName);
  const { wb: formattedWb } = autoFormatSheet(wbWithTable, sheet.id, (_sid, r, c) => sheet.rows[r]?.[c] ?? null);

  return formattedWb;
}

/**
 * Adds a new sheet into an existing Workbook populated with the parsed table.
 */
export function addSheetFromPastedData(wb: Workbook, parsed: ParsedTableData): { wb: Workbook; sheetId: string } {
  const gridRows: Raw[][] = [
    parsed.headers,
    ...parsed.rows
  ];

  const { wb: wb2, sheet } = addSheet(wb, parsed.sheetName || 'Data', gridRows);
  const range = { r1: 0, c1: 0, r2: gridRows.length - 1, c2: parsed.headers.length - 1 };
  const { wb: wbWithTable } = createTable(wb2, sheet.id, range, parsed.tableName || parsed.sheetName);
  const { wb: formattedWb } = autoFormatSheet(wbWithTable, sheet.id, (_sid, r, c) => sheet.rows[r]?.[c] ?? null);

  return { wb: formattedWb, sheetId: sheet.id };
}
