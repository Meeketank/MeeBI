// Intelligent paste parser for MeeBI
// Converts unformatted or semi-structured text pasted from emails, web pages,
// spreadsheets, or documents into a clean, structured table ready for analysis.

import type { Raw, Workbook } from '../engine/types';
import { createWorkbook, createTable, addSheet, sanitizeSheetName, sanitizeTableName, DEFAULT_ROWS, DEFAULT_COLS } from '../engine/workbook';
import { autoFormatSheet } from '../engine/autoformat';
import { cellKey } from '../engine/address';
import { stackedLayouts, headerish, shapeOf, type StackedLayout } from './stackedTable';
import { htmlTableGrid } from './htmlTable';
import { pickHeader } from './tableHeader';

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
  /** Lines that sat above the table (a title, a date); written above it on the sheet. */
  preamble?: string[];
  /** Set when the text could be read more than one way: what to ask the person. */
  question?: string;
  /** The readings to choose from, best guess first. */
  choices?: PasteChoice[];
}

/** One way to read pasted text, offered when it isn't clear (which row holds the column names, say). */
export interface PasteChoice { label: string; detail: string; result: ParsedTableData }

/**
 * Main parser entry point: transforms raw pasted text into structured table data.
 */
export function parsePastedData(rawInput: string, html?: string): ParsedTableData {
  // 0. The clipboard's HTML, when it holds a table, keeps every cell in place (merged cells and line breaks too)
  if (html && /<table\b/i.test(html)) {
    const fromHtml = gridResult(html);
    if (fromHtml && fromHtml.rowCount > 0) return fromHtml;
  }
  const cleanInput = normalizePastedText(rawInput);
  if (!cleanInput) {
    return emptyResult();
  }

  // 1. Check for HTML Table markup (e.g. copied rich text containing <table>)
  if (/<table\b[^>]*>/i.test(cleanInput) && /<\/table>/i.test(cleanInput)) {
    const fromHtml = gridResult(cleanInput);
    if (fromHtml && fromHtml.rowCount > 0) return fromHtml;
    const htmlRes = parseHtmlTable(cleanInput);
    if (htmlRes && htmlRes.rows.length > 0) return buildResult(htmlRes);
  }

  // 1b. JSON copied from an API or a developer tool: a list of records becomes a table
  const fromJson = jsonTable(cleanInput);
  if (fromJson) return buildResult(fromJson);

  // 2. Notes with several topics ("Fruits" / "Vegetables:" / "## Team A" / "PENDING TASKS"), each heading over
  // its own items: one column per topic (or a table per topic, side by side). Runs before the delimiter sniff,
  // so a topic whose items are a small tab or comma table is not read as one ragged table.
  const topics = detectTopicSections(cleanInput);
  if (topics) return buildResult(topicOutcome(topics));

  // 2b. Check for Markdown Table (| col1 | col2 |)
  const allLines = cleanInput.split('\n').map(l => l.trim());
  const pipeLines = allLines.filter(l => l.startsWith('|') && l.endsWith('|'));
  if (pipeLines.length >= 2) {
    const mdRes = parseMarkdownTable(pipeLines);
    if (mdRes && mdRes.rows.length > 0) return withHeaderQuestion(mdRes);
  }

  // 3. Tab, comma, semicolon or pipe separated text (a copy from Excel, Google Sheets, a CSV file or a web table)
  // (inside an email, only the lines between the greeting and the sign-off; otherwise the text as
  // pasted, so empty first cells and line breaks inside quotes survive)
  const nonBlankLines = allLines.filter(l => l.length > 0);
  const { lines, detectedTitle } = extractEmailContent(nonBlankLines);
  const sniffed = lines.length < nonBlankLines.length ? sniffDelimited(lines.join('\n'), detectedTitle) : sniffDelimited(cleanInput);
  if (sniffed) return withHeaderQuestion(sniffed);

  // Clean email intros/greetings and trailing sign-offs on non-empty lines
  if (lines.length === 0) {
    return emptyResult();
  }

  // 3b. A table copied from a web page or PDF that arrived one cell per line: headings first, then each row's cells
  const stacked = stackedResult(lines, detectedTitle);
  if (stacked) return stacked;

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

  // 9. Check for Fixed-width / multi-space aligned columns
  const spaceAligned = parseSpaceAligned(lines, detectedTitle);
  if (spaceAligned) {
    return withHeaderQuestion(spaceAligned);
  }

  // 9b. Single spaces only ("Alice Smith 100 New York"): the numbers split each row into its columns
  const byNumbers = parseSpacedByNumbers(lines, detectedTitle);
  if (byNumbers) return withHeaderQuestion(byNumbers);

  // 10. Fallback: Single-column list of items/names
  const singleCol = buildResult(parseSingleColumn(lines, detectedTitle));
  // a few heading-like lines on top of an even run of lines may be a table of words; ask rather than guess
  const maybe = wordTableGuesses(lines);
  if (maybe.length) {
    return {
      ...singleCol,
      question: 'Is this a list, or a table with one cell per line?',
      choices: [{ label: 'One list', detail: `${singleCol.rowCount} items in one column`, result: singleCol }, ...maybe],
    };
  }
  return singleCol;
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
  preamble?: string[];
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
        const n = pastedNumber(trimmed);
        cleanRow.push(n ?? trimmed);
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
    ...(outcome.preamble?.length ? { preamble: outcome.preamble } : {}),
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
function extractEmailContent(allLines: string[]): { lines: string[]; detectedTitle?: string; start: number; end: number } {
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

  // the sign-off and anything short under it (the sender's name, team or phone)
  let end = allLines.length;
  for (let i = allLines.length - 1; i >= Math.max(start, allLines.length - 8); i--) {
    if (isSignOffOrFooter(allLines[i])) end = i;
    else if (allLines[i].length > 60) break;
  }

  const lines = allLines.slice(start, end).filter(l => l.length > 0);
  return { lines, detectedTitle, start, end };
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
/** "Profile 1 - Online Assessment Shortlist", "Round 2", "Final shortlist": a heading in a placement email. */
function isShortlistHeader(s: string): boolean {
  if (/^[A-Za-z0-9 _-]{2,20}:\s+\S+/.test(s) && !/^(profile|round|batch)\s*\d+:/i.test(s)) return false;
  return /^(profile|round|batch|group|category|section|list|shortlist|track|slot|stream)\s*[\d\w\-:]+/i.test(s) ||
    /\b(online assessment shortlist|interview shortlist|assessment shortlist|selected candidates|final shortlist)\b/i.test(s);
}

function parseSectionedShortlist(lines: string[], detectedTitle?: string): RawParseOutcome | null {
  const isSectionHeader = isShortlistHeader;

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

  if (sections.length === 1 && sections[0].items.length > 0 && currentSection) {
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

// ---------------------------------------------------------------------------
// Topics: notes with several headed sections, one column (or table) per topic
// ---------------------------------------------------------------------------

/** One topic of pasted notes: its heading and the items under it, or a small table when `header` is set. */
export interface TopicSection {
  heading: string;
  header?: string[];
  rows: string[][];
}

export interface TopicSections {
  /** a single line above the first heading ("Weekly notes") */
  title?: string;
  sections: TopicSection[];
}

/** A bullet or list number in front of an item: "-", "*", "•", "1.", "2)", "a)", "[ ]". */
const TOPIC_BULLET = /^(?:[-*•+▪◦–·]|\d{1,3}[.)]|[a-z][.)]|[A-Z]\)|\[[ xX]?\])\s+/;

const stripBullet = (s: string) => s.replace(TOPIC_BULLET, '').replace(/^(\*\*|__)(.+)\1$/, '$2').trim();

/** "Fruits:" / "**Fruits**" / "## Fruits" with the marks taken off. */
const cleanHeading = (s: string) => stripBullet(s.replace(/^#{1,6}\s+/, '').replace(/\s+#+$/, '')).replace(/\s*:$/, '').replace(/^(\*\*|__)(.+)\1$/, '$2').trim();

/** Short enough, and shaped like a name for a group rather than a sentence, a number or a row of a table. */
function plausibleHeading(s: string): boolean {
  return s.length > 0 && s.length <= 50 && s.split(/\s+/).length <= 6 && !/[\t,;|]/.test(s) && !/[.!?,;]$/.test(s) &&
    cellShape(s) === 'text' && !/^[^:]{1,30}:\s*\S/.test(s);
}

/**
 * Finds the topics in pasted notes and the items under each:
 *
 *   Fruits          ## Team A        PENDING TASKS     1. North
 *   Apple           - Ravi           Call vendor          a) Pune
 *   Banana          - Asha                                b) Nashik
 *                                    DONE              2. South
 *   Vegetables:     ## Team B        Book hall            a) Chennai
 *   Carrot          - Kiran
 *
 * A heading is a line ending in ":", a markdown "#" heading, a **bold** line, a short ALL-CAPS line among
 * mixed-case text, a short line followed by bulleted, numbered or indented items, or the first line of a
 * block that a blank line starts. The last kind alone is weak (a list of names split by a blank line looks
 * the same), so when no heading has a stronger mark each block needs two items and must not be a list of
 * names under a name. Two topics at least, each with an item; otherwise null and the other readers decide.
 * `stripEmail` drops a greeting and sign-off around the notes, as the Paste Data dialog does.
 */
export function detectTopicSections(text: string, opts: { stripEmail?: boolean } = {}): TopicSections | null {
  let raw = normalizePastedText(text).split('\n');
  if (opts.stripEmail !== false) {
    const nonBlank = raw.map((l, i) => ({ l: l.trim(), i })).filter(x => x.l);
    if (nonBlank.length === 0) return null;
    const env = extractEmailContent(nonBlank.map(x => x.l));
    if (env.lines.length === 0) return null;
    raw = raw.slice(nonBlank[env.start].i, nonBlank[env.end - 1].i + 1);
  }
  const entries: { text: string; indent: number; afterBlank: boolean; bullet: boolean }[] = [];
  let blank = false;
  for (const l of raw) {
    const text = l.trim();
    if (!text) { blank = true; continue; }
    const indent = (/^[ \t]*/.exec(l)?.[0] ?? '').replace(/\t/g, '    ').length;
    entries.push({ text, indent, afterBlank: blank, bullet: TOPIC_BULLET.test(text) });
    blank = false;
  }
  if (entries.length < 3) return null;
  const mixedCase = entries.some(e => /[a-z]/.test(e.text));

  // a heading with a mark of its own, wherever it sits
  const markedHeading = (e: typeof entries[number], i: number): string | null => {
    if (e.text.includes('\t')) return null;
    if (/^#{1,6}\s+\S/.test(e.text) || /^(\*\*|__)[^*_]+\1:?$/.test(e.text)) return cleanHeading(e.text) || null;
    if (e.bullet) return null;
    if (/:$/.test(e.text) && e.text.length <= 60 && e.text.split(/\s+/).length <= 8 && !/[.!?]\s*:$/.test(e.text)) return cleanHeading(e.text) || null;
    // "TEAM B", "PENDING TASKS": a lone capitalised word mid-list ("IBM") is an item, so it must open a block or have a space
    const letters = e.text.replace(/[^A-Za-z]/g, '');
    if (mixedCase && !/[a-z]/.test(e.text) && letters.length >= 3 && e.text.length <= 40 && e.text.split(/\s+/).length <= 5 &&
      cellShape(e.text) === 'text' && (i === 0 || e.afterBlank || /\s/.test(e.text))) return cleanHeading(e.text) || null;
    return null;
  };

  type Kind = 'marked' | 'lead' | 'indent' | 'block';
  const sections: { heading: string; kind: Kind; indent: number; items: string[]; loose?: boolean }[] = [];
  const preamble: string[] = [];
  for (let i = 0; i < entries.length; i++) {
    const e = entries[i], next = entries[i + 1];
    const follows = !!next && !next.afterBlank;
    let heading = markedHeading(e, i);
    let kind: Kind = 'marked';
    if (!heading && follows && next.indent > e.indent && plausibleHeading(stripBullet(e.text))) { heading = stripBullet(e.text); kind = 'indent'; }
    else if (!heading && follows && next.bullet && !e.bullet && plausibleHeading(e.text)) { heading = e.text; kind = 'lead'; }
    else if (!heading && (i === 0 || e.afterBlank) && follows && !e.bullet && !/^[a-z]/.test(e.text) && plausibleHeading(e.text)) { heading = e.text; kind = 'block'; }
    const cur = sections[sections.length - 1];
    if (heading) {
      sections.push({ heading, kind, indent: e.indent, items: [] });
    } else if (!cur) {
      preamble.push(stripBullet(e.text));
    } else {
      // an outline whose next line steps back out to the heading's level is a nested list, not topics
      if (cur.kind === 'indent' && e.indent <= cur.indent) return null;
      cur.items.push(e.text);
      if (e.afterBlank) cur.loose = true;
    }
  }

  if (sections.length < 2 || sections.some(s => s.items.length === 0)) return null;
  // "Profile 1 - Online Assessment Shortlist" sections are read as one long list with a profile column
  if (sections.every(s => isShortlistHeader(s.heading))) return null;
  if (sections.every(s => s.kind === 'block')) {
    // every blank-line block must open with its own heading, and no heading may repeat ("Name", "Role", "Name", ...)
    if (sections.some(s => s.items.length < 2 || s.loose)) return null;
    if (new Set(sections.map(s => s.heading.toLowerCase())).size < sections.length) return null;
    const items = sections.flatMap(s => s.items.map(stripBullet));
    const lower = new Set(items.map(x => x.toLowerCase()));
    if (sections.some(s => lower.has(s.heading.toLowerCase()))) return null;
    // a list of people split into groups: the "heading" is just the first name of each group
    if (sections.every(s => looksLikePersonName(s.heading)) && items.filter(looksLikePersonName).length >= items.length * 0.8) return null;
  }
  let title: string | undefined;
  if (preamble.length === 1 && preamble[0].length <= 80) title = preamble[0];
  else if (preamble.length > 1) {
    // loose lines before the first topic only become a topic of their own when the headings are clearly marked
    if (sections.some(s => s.kind === 'block')) return null;
    sections.unshift({ heading: 'Notes', kind: 'marked', indent: 0, items: preamble });
  }
  return { title, sections: sections.map(s => topicSection(s.heading, s.items)) };
}

/**
 * The items under one topic, as a table when they plainly are one: tab or pipe separated, "Key: value"
 * lines, or comma/semicolon rows of one width with a number or date under word headings. Otherwise a list,
 * bullets and numbering taken off.
 */
function topicSection(heading: string, lines: string[]): TopicSection {
  const list = (): TopicSection => ({ heading, rows: lines.map(l => [stripBullet(l)]).filter(r => r[0]) });
  if (lines.length < 2) return list();
  if (lines.every(l => l.startsWith('|') && l.endsWith('|'))) {
    const md = parseMarkdownTable(lines);
    if (md && md.rows.length) return { heading, header: md.headers, rows: md.rows.map(r => r.map(c => String(c ?? ''))) };
  }
  for (const delim of ['\t', '|', ',', ';']) {
    if (!lines.every(l => l.includes(delim))) continue;
    const grid = splitDelimited(lines.join('\n'), delim).map(r => r.map(c => c.trim()));
    const width = grid[0].length;
    if (width < 2 || grid.length < 2) continue;
    if (delim !== '\t' && grid.some(r => r.length !== width)) continue;
    // "Ravi, Asha" lines are a list of names; a comma table shows itself with numbers or dates under word headings
    if ((delim === ',' || delim === ';') && !(grid[0].every(h => cellShape(h) === 'text') && grid.slice(1).some(r => r.some(c => c && cellShape(c) !== 'text')))) continue;
    return { heading, header: grid[0], rows: grid.slice(1) };
  }
  const items = lines.map(stripBullet);
  if (items.every(l => /^[A-Za-z0-9 _-]{2,30}\s*[:=]\s*\S/.test(l))) {
    const kv = parseKeyValueRecords(items);
    if (kv) return { heading, header: kv.headers, rows: kv.rows.map(r => r.map(c => String(c ?? ''))) };
  }
  return list();
}

/**
 * Topics laid out on a sheet: each topic's heading in the top row with its items under it, one column per
 * topic. When a topic is a table, the topics sit side by side with an empty column between them, and each
 * table's own column headings go in the row under the topic heading.
 */
export function topicGrid(t: TopicSections): string[][] {
  const gap = t.sections.some(s => s.header) ? 1 : 0;
  const blocks = t.sections.map(s => s.header
    ? [[s.heading, ...s.header.slice(1).map(() => '')], s.header, ...s.rows]
    : [[s.heading], ...s.rows]);
  const widths = t.sections.map(s => s.header ? s.header.length : 1);
  const height = Math.max(...blocks.map(b => b.length));
  const grid: string[][] = [];
  for (let r = 0; r < height; r++) {
    const row: string[] = [];
    blocks.forEach((b, i) => {
      if (i > 0) for (let g = 0; g < gap; g++) row.push('');
      for (let c = 0; c < widths[i]; c++) row.push(b[r]?.[c] ?? '');
    });
    grid.push(row);
  }
  return t.title ? [[t.title], ...grid] : grid;
}

/**
 * Topics as one table for the Paste Data dialog: a column per topic headed by its heading; a topic that is
 * a table gives a column per field, headed "Topic - Field". No spacer columns, since this becomes one table.
 */
function topicOutcome(t: TopicSections): RawParseOutcome {
  const headers: string[] = [];
  const cols: string[][] = [];
  for (const s of t.sections) {
    if (s.header) s.header.forEach((h, j) => { headers.push(`${s.heading} - ${h || `Column ${j + 1}`}`); cols.push(s.rows.map(r => r[j] ?? '')); });
    else { headers.push(s.heading); cols.push(s.rows.map(r => r[0])); }
  }
  const height = Math.max(...cols.map(c => c.length));
  const rows: Raw[][] = Array.from({ length: height }, (_, r) => cols.map(c => c[r] ?? ''));
  const title = t.title || 'Pasted Topics';
  return { title, sheetName: title.slice(0, 31), tableName: 'Topics', headers, rows, detectedFormat: t.sections.some(s => s.header) ? 'Topics side by side (tables)' : 'Topics as Columns' };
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
      // headings from what the columns hold: a list of people is a shortlist; anything else gets plain names
      const people = rows.filter(r => looksLikePersonName(r[0] ?? '')).length >= rows.length * 0.8;
      const numberAt = (c: number) => rows.every(r => r[c] === undefined || r[c] === '' || pastedNumber(r[c]) !== null);
      const headers = Array.from({ length: colCount }, (_, c) => (people ? ['Candidate Name', 'Role / Details'][c] : undefined) ?? (c === 0 ? 'Item' : numberAt(c) ? (c === 1 ? 'Value' : `Value ${c}`) : `Column ${c + 1}`));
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

/** Rows of text as a sheet's values: numbers as numbers, blanks as empty. */
function toRaw(rows: string[][]): Raw[][] {
  return rows.map(r => r.map(v => v));
}

function stackedOutcome(l: StackedLayout, detectedTitle?: string): RawParseOutcome {
  const pre = l.preamble.filter(Boolean);
  const title = detectedTitle || pre.find(x => shapeOf(x) === 'text') || 'Pasted Table';
  return {
    title, preamble: pre, sheetName: title.slice(0, 31), tableName: 'Table', headers: l.headers, rows: toRaw(l.rows),
    detectedFormat: l.repaired ? `Table pasted one cell per line (${l.repaired} row${l.repaired > 1 ? 's' : ''} with empty or wrapped cells put back)` : 'Table pasted one cell per line',
  };
}

function describeLayout(l: StackedLayout): string {
  return `${l.headers.length} columns: ${l.headers.slice(0, 5).join(', ')}${l.headers.length > 5 ? ', …' : ''}${l.preamble.length ? ` (above it: ${l.preamble.join(' · ').slice(0, 50)})` : ''}`;
}

/**
 * Cells pasted one per line ("Sr. No.", "Program", "1", "MBA Tech", "2", ...), maybe under a title and a
 * date. Tries every count of lines above the table and every column count, and keeps the layout that
 * fits best (see stackedTable.ts). When two layouts fit about as well, both are offered to the person.
 */
function stackedResult(lines: string[], detectedTitle?: string): ParsedTableData | null {
  const all = stackedLayouts(lines);
  if (!all.length) return null;
  const best = all[0];
  const result = buildResult(stackedOutcome(best, detectedTitle));
  // other layouts that fit nearly as well and read differently (another column count or header line)
  const rivals = all.slice(1).filter(l => best.score - l.score < 0.12 && (l.headers.length !== best.headers.length || l.preamble.length !== best.preamble.length)).slice(0, 2);
  if (!rivals.length) return result;
  return {
    ...result,
    question: 'Which line starts the column names?',
    choices: [best, ...rivals].map(l => ({ label: `Start at "${l.headers[0]}"`, detail: describeLayout(l), result: buildResult(stackedOutcome(l, detectedTitle)) })),
  };
}

/** Text-only tables one cell per line that the shape of the cells can't settle: one guess per column count. */
function wordTableGuesses(lines: string[]): PasteChoice[] {
  const out: PasteChoice[] = [];
  for (let k = 2; k <= 8 && out.length < 3; k++) {
    if (lines.length < k * 3 || lines.length % k !== 0) continue;
    const head = lines.slice(0, k);
    if (head.filter(headerish).length < Math.max(2, k - 1)) continue;
    if (new Set(head.map(h => h.toLowerCase())).size < k) continue;
    const rows: Raw[][] = [];
    for (let i = k; i < lines.length; i += k) rows.push(lines.slice(i, i + k));
    const result = buildResult({ title: 'Pasted Table', sheetName: 'Table', tableName: 'Table', headers: head, rows, detectedFormat: 'Table pasted one cell per line' });
    out.push({ label: `A table with ${k} columns`, detail: head.join(', '), result });
  }
  return out;
}

/** A table read from a grid of cells (an HTML table): title rows set apart, the header row found, merged headings joined. */
function gridResult(html: string): ParsedTableData | null {
  const g = htmlTableGrid(html);
  if (!g || !g.cells.length) return null;
  const cells = g.cells;
  let pick = pickHeader(cells);
  // <th> cells (or a <thead>) say which row holds the names
  const th = g.headRows.find(h => h >= pick.preamble.length);
  if (th !== undefined && g.headRows[0] === th) pick = { ...pick, header: th, sure: true };
  const make = (header: number): ParsedTableData => {
    const preamble = cells.slice(0, Math.max(0, header < 0 ? pick.preamble.length : header)).map(r => r.filter(Boolean).join(' · ')).filter(Boolean);
    let headers: string[];
    let bodyStart: number;
    if (header < 0) { headers = cells[0].map((_, i) => `Column ${i + 1}`); bodyStart = pick.preamble.length; }
    else {
      headers = cells[header].slice();
      bodyStart = header + 1;
      // a heading spread over several columns, with the names under it on the next row: "Marks - Maths"
      const spans = g.spans[header];
      const next = cells[header + 1];
      if (spans.size && next && (g.headRows.includes(header + 1) || next.every(c => !c || shapeOf(c) === 'text'))) {
        let parent = '', left = 0;
        headers = headers.map((h, c) => {
          if (spans.has(c)) { parent = h; left = spans.get(c)!; }
          const under = next[c];
          const inSpan = left > 0;
          if (left > 0) left--;
          if (inSpan && parent && under && under !== parent) return `${parent} - ${under}`;
          return h || under || '';
        });
        bodyStart = header + 2;
      }
    }
    const title = preamble[0] || 'Pasted Table';
    return buildResult({ title, preamble, sheetName: title.slice(0, 31), tableName: 'Table', headers, rows: cells.slice(bodyStart).filter(r => r.some(Boolean)), detectedFormat: 'Table copied from a web page or document' });
  };
  const best = make(pick.header);
  if (pick.sure) return best;
  return { ...best, question: 'Which row holds the column names?', choices: headerChoices(pick.header, pick.options, cells, make) };
}

function headerChoices(guess: number, options: number[], cells: unknown[][], make: (h: number) => ParsedTableData): PasteChoice[] {
  const order = [guess, ...options.filter(o => o !== guess), -1].filter((v, i, a) => a.indexOf(v) === i);
  return order.map(h => ({
    label: h < 0 ? 'No header row' : `Row ${h + 1} is the header`,
    detail: h < 0 ? 'Every row is data; columns are named Column 1, Column 2, …' : (cells[h] as unknown[]).map(c => String(c ?? '')).filter(Boolean).slice(0, 6).join(', '),
    result: make(h),
  }));
}

/** A table read from text (CSV, tabs, Markdown, aligned columns): asks about the header row when the rows don't make it clear. */
function withHeaderQuestion(o: RawParseOutcome): ParsedTableData {
  const best = buildResult(o);
  // cells that were empty came out as "Column N"; they are not names
  const blank = (c: unknown) => (/^Column \d+$/.test(String(c ?? '')) ? '' : c);
  const grid: unknown[][] = [o.headers.map(blank), ...o.rows];
  const pick = pickHeader(grid);
  if (pick.sure && pick.header === 0 && !pick.preamble.length) return best;
  const make = (h: number): ParsedTableData => {
    if (h === 0) return best;
    const width = Math.max(...grid.map(r => r.length));
    const preamble = grid.slice(0, Math.max(0, h < 0 ? pick.preamble.length : h)).map(r => r.map(c => String(c ?? '').trim()).filter(Boolean).join(' · ')).filter(Boolean);
    const start = h < 0 ? pick.preamble.length : h + 1;
    const headers = h < 0 ? Array.from({ length: width }, (_, i) => `Column ${i + 1}`) : (grid[h] as unknown[]).map(c => String(c ?? ''));
    return buildResult({ ...o, preamble, title: preamble[0] || o.title, headers, rows: grid.slice(start) as Raw[][] });
  };
  if (pick.sure) return make(pick.header);
  const guess = pick.header;
  const res = make(guess);
  return { ...res, question: 'Which row holds the column names?', choices: headerChoices(guess, [0, ...pick.options], grid, make) };
}

function parseSingleColumn(lines: string[], detectedTitle?: string): RawParseOutcome {
  const cleanItems = lines
    .map(l => l.replace(/^(?:\d{1,3}[.)]|[*•\-+])\s+/, '').trim())
    .filter(Boolean);

  const title = detectedTitle || 'Pasted List';
  return {
    title,
    sheetName: title.slice(0, 31),
    tableName: 'Items',
    // a list of people's names ("Aashish Desai") is a list of candidates; anything else is a list of items
    headers: [cleanItems.length && cleanItems.filter(looksLikePersonName).length >= cleanItems.length * 0.8 ? 'Candidate Name' : 'Item'],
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
    .filter(row => !row.every(c => /^(?:-|:|\s)+$/.test(c)));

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

/** Two or three capitalised words, as a person's name is written ("Aashish Desai", "Krish R. Pajwani"). */
/** A JSON list of records (or one record holding such a list) as a table; null for anything else. */
function jsonTable(text: string): RawParseOutcome | null {
  const t = text.trim();
  if (!/^[[{]/.test(t) || !/[\]}]$/.test(t)) return null;
  let data: unknown;
  try { data = JSON.parse(t); } catch { return null; }
  if (data && !Array.isArray(data) && typeof data === 'object') {
    const list = Object.values(data as Record<string, unknown>).find(v => Array.isArray(v) && v.length && v.every(x => x && typeof x === 'object'));
    data = list ?? [data];
  }
  if (!Array.isArray(data) || !data.length) return null;
  const records = data.every(x => x && typeof x === 'object' && !Array.isArray(x));
  const cell = (v: unknown): string => (v === null || v === undefined ? '' : typeof v === 'object' ? JSON.stringify(v) : String(v));
  if (!records) {
    // a list of lists: the first is the heading row when it is all text
    if (!data.every(Array.isArray)) return { title: 'Pasted JSON', sheetName: 'Data', tableName: 'Data', headers: ['Value'], rows: data.map(v => [cell(v)]), detectedFormat: 'JSON list' };
    const grid = (data as unknown[][]).map(r => r.map(cell));
    const head = (data as unknown[][])[0].every(v => typeof v === 'string');
    const w = Math.max(...grid.map(r => r.length));
    return { title: 'Pasted JSON', sheetName: 'Data', tableName: 'Data', headers: head ? grid[0] : Array.from({ length: w }, (_, i) => `Column ${i + 1}`), rows: head ? grid.slice(1) : grid, detectedFormat: 'JSON table' };
  }
  const keys: string[] = [];
  for (const r of data as Record<string, unknown>[]) for (const k of Object.keys(r)) if (!keys.includes(k)) keys.push(k);
  return { title: 'Pasted JSON', sheetName: 'Data', tableName: 'Data', headers: keys, rows: (data as Record<string, unknown>[]).map(r => keys.map(k => cell(r[k]))), detectedFormat: 'JSON records' };
}

/**
 * Rows separated by single spaces, where each row has numbers in the same places: the numbers split
 * the words around them into cells ("Alice Smith 100 New York" → Alice Smith | 100 | New York).
 * The first line is the heading row when it has one word per cell and no numbers.
 */
function parseSpacedByNumbers(lines: string[], detectedTitle?: string): RawParseOutcome | null {
  if (lines.length < 3 || lines.some(l => /\t|\s{2,}/.test(l))) return null;
  const isNum = (w: string) => pastedNumber(w) !== null && /\d/.test(w);
  const cells = (l: string) => {
    const out: string[] = [];
    let words: string[] = [];
    for (const w of l.split(' ')) {
      if (isNum(w)) { if (words.length) out.push(words.join(' ')); out.push(w); words = []; } else words.push(w);
    }
    if (words.length) out.push(words.join(' '));
    return out;
  };
  const shape = (l: string) => cells(l).map(c => (isNum(c) ? 'n' : 't')).join('');
  const head = lines[0].split(' ');
  const body = lines.slice(1);
  if (head.some(isNum) || !body.every(l => l.split(' ').some(isNum))) return null;
  const s0 = shape(body[0]);
  if (!body.every(l => shape(l) === s0)) return null;
  const rows = body.map(cells);
  const w = rows[0].length;
  if (w < 2) return null;
  const headers = head.length === w ? head : Array.from({ length: w }, (_, i) => `Column ${i + 1}`);
  return { title: detectedTitle || 'Table Data', sheetName: 'Data', tableName: 'Data', headers, rows: head.length === w ? rows : [[lines[0]], ...rows], detectedFormat: 'Columns split by their numbers' };
}

function looksLikePersonName(s: string): boolean {
  return /^[A-Z][a-z'’-]+(?:\s+(?:[A-Z]\.|[A-Z][a-z'’-]+)){1,3}$/.test(s.trim());
}

/** Split text into records and fields on `delim`, the way Excel reads CSV: "quoted, cells" and "" inside quotes, line breaks inside quotes kept. */
export function splitDelimited(text: string, delim: string): string[][] {
  const out: string[][] = [];
  let row: string[] = [], cell = '', quoted = false, startOfCell = true;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch === '"') {
        if (text[i + 1] === '"') { cell += '"'; i++; } else quoted = false;
      } else cell += ch;
      continue;
    }
    if (ch === '"' && startOfCell) { quoted = true; startOfCell = false; continue; }
    if (ch === delim) { row.push(cell); cell = ''; startOfCell = true; continue; }
    if (ch === '\n') { row.push(cell); out.push(row); row = []; cell = ''; startOfCell = true; continue; }
    cell += ch;
    if (ch !== ' ') startOfCell = false;
  }
  if (cell || row.length) { row.push(cell); out.push(row); }
  return out.filter(r => r.some(c => c.trim()));
}

const DELIMITERS: [string, string][] = [['\t', 'Tab-separated Table (from Excel/web)'], [',', 'Comma-separated (CSV)'], [';', 'Semicolon-separated (CSV)'], ['|', 'Pipe-separated']];

/**
 * Text whose lines split into the same number of cells (two or more) on a tab, comma, semicolon or
 * pipe. Sentences with a comma or two vary from line to line, so an email is not mistaken for a CSV.
 */
function sniffDelimited(text: string, detectedTitle?: string): RawParseOutcome | null {
  let best: { delim: string; name: string; grid: string[][]; score: number } | null = null;
  for (const [delim, name] of DELIMITERS) {
    if (!text.includes(delim)) continue;
    const grid = splitDelimited(text, delim);
    if (grid.length < 2) continue;
    const counts = new Map<number, number>();
    for (const r of grid) counts.set(r.length, (counts.get(r.length) ?? 0) + 1);
    const [width, rows] = [...counts].sort((a, b) => b[1] - a[1] || b[0] - a[0])[0];
    if (width < 2) continue;
    const share = rows / grid.length;
    // a tab only comes from a copied table, so it may be ragged; the other marks need lines that agree
    // (a ragged CSV still counts when every line has at least two cells)
    if (share < (delim === '\t' || grid.every(r => r.length >= 2) ? 0.6 : 0.8)) continue;
    // prose with commas: long cells full of words
    if (delim === ',' && grid.flat().filter(c => c.trim().split(/\s+/).length > 6).length > grid.length) continue;
    const score = share * Math.min(width, 12);
    if (!best || score > best.score) best = { delim, name, grid, score };
  }
  if (!best) return null;
  const width = Math.max(...best.grid.map(r => r.length));
  const headers = best.grid[0].map(c => c.trim());
  while (headers.length < width) headers.push(`Column ${headers.length + 1}`);
  const europe = best.delim === ';';
  const rows: Raw[][] = best.grid.slice(1).map(r => r.map(c => {
    const t = c.trim();
    // "1.200,50" in a semicolon file is twelve hundred and a half
    if (europe && /^-?\d{1,3}(?:\.\d{3})*(?:,\d+)?$|^-?\d+,\d+$/.test(t)) return t.replace(/\./g, '').replace(',', '.');
    return t;
  }));
  return { title: detectedTitle || 'Imported Data', sheetName: 'Data', tableName: 'Data', headers: headers.map((h, i) => h || `Column ${i + 1}`), rows, detectedFormat: best.name };
}

/**
 * A number as it is often typed or copied: "1,200", "1,20,000", "₹ 45.50", "$1,234", "(1,234)" for a
 * negative, "-5". Codes with a leading zero ("007") and long digit strings (phone numbers) stay text.
 */
export function pastedNumber(v: string): number | null {
  let t = v.trim();
  if (!t || t.length > 24) return null;
  let neg = false;
  const paren = /^\((.*)\)$/.exec(t);
  if (paren) { neg = true; t = paren[1].trim(); }
  if (t.startsWith('-')) { neg = !neg; t = t.slice(1).trim(); } else if (t.startsWith('+')) t = t.slice(1).trim();
  t = t.replace(/^(?:[$€£₹¥]|rs\.?|inr|usd)\s*/i, '');
  if (/^0\d/.test(t)) return null;
  // grouped thousands, Western (1,234,567) or Indian (12,34,567)
  if (/^\d{1,3}(?:,\d{3})+(?:\.\d+)?$/.test(t) || /^\d{1,2}(?:,\d{2})*,\d{3}(?:\.\d+)?$/.test(t)) t = t.replace(/,/g, '');
  if (!/^\d+(?:\.\d+)?$|^\.\d+$/.test(t) || t.replace(/\D/g, '').length > 15) return null;
  const n = Number(t);
  return Number.isFinite(n) ? (neg ? -n : n) : null;
}

/**
 * For pasting straight into a sheet: when text arrived one cell per line, the rebuilt table as rows of text
 * (title lines, a blank row, the headings, the data); null for anything else, so ordinary pastes are untouched.
 */
export function repairedPasteGrid(text: string): string[][] | null {
  if (text.includes('\t') || text.split('\n').filter(l => l.trim()).length < 8) return null;
  const p = parsePastedData(text);
  if (!p.detectedFormat.startsWith('Table pasted one cell per line') || p.question || p.rowCount < 2) return null;
  const pre = (p.preamble ?? []).map(x => [x]);
  return [...pre, ...(pre.length ? [[]] : []), p.headers, ...p.rows.map(r => r.map(c => (c === null || c === undefined ? '' : String(c))))] as string[][];
}

// ---------------------------------------------------------------------------
// Workbook & Sheet creation helpers
// ---------------------------------------------------------------------------

/**
 * Creates a brand new Workbook populated with the parsed table.
 */
export function createWorkbookFromPastedData(parsed: ParsedTableData, opts: { table?: boolean } = {}): Workbook {
  const wb = createWorkbook(parsed.title || parsed.sheetName || 'Pasted Data');
  const sheet = wb.sheets[0];
  sheet.name = sanitizeSheetName(parsed.sheetName || 'Data');

  const { gridRows, top } = sheetRows(parsed);
  sheet.rows = gridRows;
  sheet.rowCount = Math.max(DEFAULT_ROWS, gridRows.length + 50);
  sheet.colCount = Math.max(DEFAULT_COLS, parsed.headers.length + 5);

  const range = { r1: top, c1: 0, r2: gridRows.length - 1, c2: parsed.headers.length - 1 };
  // a plain range when the person unticks "Create formatted table"
  const wbWithTable = opts.table === false ? wb : createTable(wb, sheet.id, range, parsed.tableName || parsed.sheetName).wb;
  const { wb: formattedWb } = autoFormatSheet(wbWithTable, sheet.id, (_sid, r, c) => sheet.rows[r]?.[c] ?? null);

  return boldPreamble(formattedWb, sheet.id, top);
}

/** The sheet's rows: any title lines, a blank row, then the column names and the data. `top` is the header row. */
function sheetRows(parsed: ParsedTableData): { gridRows: Raw[][]; top: number } {
  const pre = (parsed.preamble ?? []).filter(Boolean);
  const head: Raw[][] = pre.length ? [...pre.map(p => [p] as Raw[]), []] : [];
  return { gridRows: [...head, parsed.headers, ...parsed.rows], top: head.length };
}

/** The title lines above a pasted table, in bold. */
function boldPreamble(wb: Workbook, sheetId: string, top: number): Workbook {
  if (!top) return wb;
  return {
    ...wb,
    sheets: wb.sheets.map(sh => {
      if (sh.id !== sheetId) return sh;
      const styles = { ...sh.styles };
      for (let r = 0; r < top - 1; r++) styles[cellKey(r, 0)] = { ...(styles[cellKey(r, 0)] ?? {}), b: true, wrap: false, ha: 'left', ...(r === 0 ? { fs: 15 } : {}) };
      const rowHeights = { ...sh.rowHeights };
      for (let r = 0; r < top - 1; r++) delete rowHeights[r];
      return { ...sh, styles, rowHeights };
    }),
  };
}

/**
 * Adds a new sheet into an existing Workbook populated with the parsed table.
 */
export function addSheetFromPastedData(wb: Workbook, parsed: ParsedTableData, opts: { table?: boolean } = {}): { wb: Workbook; sheetId: string } {
  const { gridRows, top } = sheetRows(parsed);

  const { wb: wb2, sheet } = addSheet(wb, parsed.sheetName || 'Data', gridRows);
  const range = { r1: top, c1: 0, r2: gridRows.length - 1, c2: parsed.headers.length - 1 };
  const wbWithTable = opts.table === false ? wb2 : createTable(wb2, sheet.id, range, parsed.tableName || parsed.sheetName).wb;
  const { wb: formattedWb } = autoFormatSheet(wbWithTable, sheet.id, (_sid, r, c) => sheet.rows[r]?.[c] ?? null);

  return { wb: boldPreamble(formattedWb, sheet.id, top), sheetId: sheet.id };
}
