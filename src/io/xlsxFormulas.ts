// Formulas as Excel stores them in a file. Functions added after Excel 2007
// carry an _xlfn. prefix (FILTER and SORT also _xlws.), LET and LAMBDA
// names carry _xlpm., and arguments are separated by commas. Without the
// prefixes Excel shows #NAME? until the formula is typed again. Formulas
// that spill are written as dynamic arrays (with the cell metadata Excel
// uses to know they spill) so they keep spilling in Excel.

import { tokenize, type Token } from '../engine/formula/parser';

/** Functions Excel writes with _xlfn. (everything newer than Excel 2007). */
export const XLFN = new Set(`ACOT ACOTH AGGREGATE ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW
CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COPILOT COT COTH COVARIANCE.P COVARIANCE.S CSC CSCH
DAYS DECIMAL DETECTLANGUAGE DROP ECMA.CEILING ENCODEURL ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FIELDVALUE FILTER FILTERXML FLOOR.MATH FLOOR.PRECISE
FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS GROUPBY HSTACK HYPGEOM.DIST
IFNA IFS IMAGE IMCOSH IMCOT IMCSC IMCSCH IMPORTCSV IMPORTTEXT IMSEC IMSECH IMSINH IMTAN ISFORMULA ISO.CEILING ISOMITTED ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS
MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NETWORKDAYS.INTL NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC PERCENTOF PERCENTRANK.EXC PERCENTRANK.INC
PERMUTATIONA PHI PIVOTBY POISSON.DIST PY QUARTILE.EXC QUARTILE.INC RANDARRAY RANK.AVG RANK.EQ REDUCE REGEXEXTRACT REGEXREPLACE REGEXTEST RRI SCAN SEC SECH SEQUENCE SHEET SHEETS SINGLE SKEW.P SORT SORTBY
STDEV.P STDEV.S STOCKHISTORY SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW TRANSLATE TRIMRANGE UNICHAR UNICODE UNIQUE VALUETOTEXT
VAR.P VAR.S VSTACK WEBSERVICE WEIBULL.DIST WORKDAY.INTL WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST ANCHORARRAY`.split(/\s+/));
/** Those that also carry _xlws. (worksheet-only functions). */
const XLWS = new Set(['FILTER', 'SORT', 'PY']);

/** Functions Excel lets a formula pass by name to GROUPBY, PIVOTBY, BYROW, MAP and the like. */
const ETA = new Set(['SUM', 'AVERAGE', 'COUNT', 'COUNTA', 'MAX', 'MIN', 'PRODUCT', 'MEDIAN', 'STDEV.S', 'STDEV.P', 'VAR.S', 'VAR.P', 'MODE.SNGL', 'PERCENTOF', 'ARRAYTOTEXT', 'CONCAT']);

/** A formula body (no "=") as Excel writes it into the file. */
export function toFileFormula(body: string): string {
  let toks: Token[];
  try { toks = tokenize(body); } catch { return body; }
  // @( … ) around a whole formula marks one read from an older file: a plain formula in the file
  // already means implicit intersection, so it goes back without the wrapper
  if (toks[0]?.t === 'op' && toks[0].v === '@' && toks[1]?.t === '(' && closing(toks, 1) === toks.length - 1) return toFileFormula(body.slice(toks[0].s.length + toks[1].s.length, body.length - toks[toks.length - 1].s.length));
  // LET and LAMBDA names: every argument but the last of LAMBDA, every other argument of LET
  const params = new Set<string>();
  const stack: { fn: string; arg: number; firstTok: boolean }[] = [];
  let braces = 0;
  toks.forEach((t, i) => {
    if (t.t === 'func') { stack.push({ fn: t.v.toUpperCase(), arg: 0, firstTok: true }); return; }
    if (t.t === '(') { stack.push({ fn: '', arg: 0, firstTok: true }); return; }
    if (t.t === ')') { stack.pop(); return; }
    if (t.t === '{') braces++;
    if (t.t === '}') braces--;
    const top = stack[stack.length - 1];
    if (!top) return;
    if ((t.t === ',' || (t.t === ';' && braces === 0))) { top.arg++; top.firstTok = true; return; }
    if (t.t === 'ws') return;
    if (t.t === 'name' && top.firstTok) {
      // a parameter when it is the whole argument (followed by a separator)
      let j = i + 1; while (toks[j]?.t === 'ws') j++;
      const next = toks[j]?.t;
      if (next === ',' || next === ';') {
        if (top.fn === 'LAMBDA' || (top.fn === 'LET' && top.arg % 2 === 0)) params.add(t.v.toUpperCase());
      }
    }
    top.firstTok = false;
  });
  braces = 0;
  const parts = toks.map(t => {
    if (t.t === '{') braces++;
    if (t.t === '}') braces--;
    if (t.t === ';' && braces === 0) return ',';
    if (t.t === 'func') {
      const name = t.v.toUpperCase();
      if (/^_xl(fn|ws|pm)\./i.test(t.s)) return t.s;
      if (XLFN.has(name)) return (XLWS.has(name) ? '_xlfn._xlws.' : '_xlfn.') + t.s.trimStart();
      return t.s;
    }
    if (t.t === 'name' && params.has(t.v.toUpperCase()) && !/^_xlpm\./i.test(t.s)) return '_xlpm.' + t.s;
    // a function passed by name (GROUPBY(..., SUM)) is an "eta lambda": Excel stores it as _xleta.SUM
    if (t.t === 'name' && ETA.has(t.v.toUpperCase()) && !/^_xleta\./i.test(t.s)) return '_xleta.' + t.s;
    return t.s;
  });
  // the @ operator is written _xlfn.SINGLE( … ) in a file
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i];
    if (t.t !== 'op' || t.v !== '@') continue;
    let j = i + 1; while (toks[j]?.t === 'ws') j++;
    const n = toks[j]; if (!n) continue;
    const end = n.t === 'func' ? closing(toks, j) : n.t === '(' ? closing(toks, j) : j;
    if (end < 0) continue;
    parts[i] = '_xlfn.SINGLE(';
    if (n.t === '(') { parts[j] = ''; parts[end] = ')'; } else parts[end] += ')';
  }
  return parts.join('');
}

/** Index of the ")" that closes the "(" or function opened at toks[i], or -1. */
function closing(toks: Token[], i: number): number {
  let depth = 0;
  for (let k = i; k < toks.length; k++) {
    const t = toks[k].t;
    if (t === '(' || t === 'func') depth++;
    else if (t === ')') { depth--; if (depth === 0) return k; }
  }
  return -1;
}

/**
 * Functions Excel does not have: MeeBI's own (FUZZYLOOKUP, SPELLNUMBER, CAGR…) and Google Sheets'
 * (QUERY, SPLIT…). A formula using one is written the way Google Sheets writes its own functions,
 * =IFERROR(__xludf.DUMMYFUNCTION("FORMULA"), value), so Excel shows the value MeeBI worked out
 * instead of #NAME?, and opening the file in MeeBI again brings the live formula back.
 */
export const NOT_IN_EXCEL = new Set(`FUZZYLOOKUP FUZZYMATCH SIMILARITY LEVENSHTEIN MEDIANIFS STDEVIFS PERCENTILEIFS COUNTUNIQUEIFS CORRELIFS ZSCORE ISOUTLIER OUTLIERS
RUNNINGTOTAL MOVINGAVG PERCENTOFTOTAL GROWTHSERIES SPELLNUMBER WORDCOUNT INITIALS EXTRACTNUMBER EXTRACTNUMBERS EXTRACTEMAIL ISEMAIL SLUG NORMALIZETEXT
QUARTER MONTHSTART WEEKSTART AGE DATEDIFF BREAKEVEN PAYBACK VARIANCEPCT CAGR PCTCHANGE GROWTH_RATE MARGIN MARKUP SAFEDIV SAFE_DIVIDE WAVG WEIGHTEDAVG WEIGHTED.AVERAGE
COALESCE CURRENCYCONVERT CURRENCYRATE FXCONVERT FXRATE FXDATE FXUPDATED EXCHANGERATE
QUERY SPLIT JOIN COUNTUNIQUE REGEXMATCH ARRAYFORMULA SPARKLINE GOOGLEFINANCE GOOGLETRANSLATE IMPORTRANGE IMPORTHTML IMPORTXML IMPORTFEED IMPORTDATA`.split(/\s+/));

/** Whether a formula body (no "=") calls a function Excel does not have. */
export function usesNonExcel(body: string): boolean {
  let toks: Token[];
  try { toks = tokenize(body); } catch { return false; }
  return toks.some(t => t.t === 'func' && NOT_IN_EXCEL.has(t.v.toUpperCase()));
}

/** A value as a formula literal. */
function literal(v: unknown): string {
  if (typeof v === 'number') return Number.isFinite(v) ? String(v) : '#NUM!';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (v && typeof v === 'object' && 'code' in v) return String((v as { code: string }).code);
  if (v === null || v === undefined) return '""';
  return '"' + String(v).replace(/"/g, '""') + '"';
}

/** The placeholder formula (no "=") that keeps a MeeBI-only formula and shows its value in Excel. */
export function placeholderFormula(body: string, value: unknown): string {
  return `IFERROR(__xludf.DUMMYFUNCTION("${body.replace(/"/g, '""')}"),${literal(value)})`;
}
/** A spilled cell of such a formula. */
export const computedPlaceholder = (value: unknown) => `IFERROR(__xludf.DUMMYFUNCTION("""COMPUTED_VALUE"""),${literal(value)})`;

/** A formula read from a file, without the storage prefixes. */
export const fromFileFormula = (f: string) => f.replace(/_xlfn\.|_xlws\.|_xlpm\.|_xleta\./gi, '');

// Google Sheets saves its own functions (QUERY, SPLIT, ARRAYFORMULA, …) as
// =IFERROR(__xludf.DUMMYFUNCTION("QUERY(…)"), cached value), and each other
// cell of a spilled result as a COMPUTED_VALUE placeholder. Excel
// shows the cached values; MeeBI can work the real formula out instead.
const GOOGLE_RE = /^=\s*IFERROR\(\s*__xludf\.DUMMYFUNCTION\(\s*"((?:[^"]|"")*)"\s*\)\s*,[\s\S]*\)\s*$/i;

/** The formula inside a Google Sheets placeholder, or null when the cell is not one. */
export function googleFormula(raw: unknown): string | null {
  if (typeof raw !== 'string') return null;
  const m = GOOGLE_RE.exec(raw);
  return m ? m[1].replace(/""/g, '"') : null;
}

/**
 * Turn Google Sheets placeholders back into live formulas, in place. Only
 * formulas whose functions all work here (`works(name)`) are brought back;
 * the cells their results spilled into are emptied so they can spill again.
 * The rest keep showing the values Google saved.
 */
export function unwrapGoogleFormulas(rows: unknown[][], works: (fn: string) => boolean) {
  const COMPUTED = '"COMPUTED_VALUE"';
  const live = new Set<string>();
  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];
    if (!row) continue;
    for (let c = 0; c < row.length; c++) {
      const body = googleFormula(row[c]);
      if (body === null || body === COMPUTED) continue;
      let toks: Token[];
      try { toks = tokenize(body); } catch { continue; }
      if (!toks.every(t => t.t !== 'func' || works(t.v.toUpperCase()))) continue;
      row[c] = '=' + body;
      live.add(`${r},${c}`);
    }
  }
  if (!live.size) return;
  const computed = (r: number, c: number) => googleFormula(rows[r]?.[c]) === COMPUTED;
  const clear: [number, number][] = [];
  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];
    if (!row) continue;
    for (let c = 0; c < row.length; c++) {
      if (!computed(r, c)) continue;
      // the formula sits to the left on this row, or above the first spilled cell of the row
      let cl = c;
      while (cl > 0 && computed(r, cl - 1)) cl--;
      let owner = cl > 0 ? `${r},${cl - 1}` : '';
      if (!live.has(owner)) {
        let ru = r;
        while (ru > 0 && computed(ru - 1, cl)) ru--;
        owner = ru > 0 ? `${ru - 1},${cl}` : '';
      }
      if (live.has(owner)) clear.push([r, c]);
    }
  }
  for (const [r, c] of clear) rows[r][c] = null;
}

/** Cell metadata that marks formulas as dynamic arrays (they spill rather than being old-style array formulas). */
export const DYNAMIC_ARRAY_METADATA = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
  + '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'
  + '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>'
  + '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>'
  + '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>';

type Zip = import('jszip');

/** Mark the given cells (by sheet number, A1 address) as dynamic array formulas. */
export async function markDynamicArrays(zip: Zip, cells: Map<number, Set<string>>) {
  if (![...cells.values()].some(s => s.size)) return;
  for (const [si, addrs] of cells) {
    const path = `xl/worksheets/sheet${si + 1}.xml`;
    const f = zip.file(path);
    if (!f || !addrs.size) continue;
    const xml = await f.async('string');
    zip.file(path, xml.replace(/<c r="([A-Z]+\d+)"([^>]*)>(?=<f t="array")/g, (m, a: string, rest: string) => (addrs.has(a) && !/\bcm=/.test(rest) ? `<c r="${a}"${rest} cm="1">` : m)));
  }
  zip.file('xl/metadata.xml', DYNAMIC_ARRAY_METADATA);
  const ct = await zip.file('[Content_Types].xml')!.async('string');
  if (!ct.includes('/xl/metadata.xml')) zip.file('[Content_Types].xml', ct.replace('</Types>', '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/></Types>'));
  const relsPath = 'xl/_rels/workbook.xml.rels';
  const rels = await zip.file(relsPath)!.async('string');
  if (!rels.includes('metadata.xml')) zip.file(relsPath, rels.replace('</Relationships>', '<Relationship Id="rIdMeta1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/></Relationships>'));
}

const escXml = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** Defined names ExcelJS cannot write (constants, formulas, named LAMBDAs) go straight into workbook.xml. */
export async function addDefinedNames(zip: Zip, names: { name: string; body: string; comment?: string }[]) {
  if (!names.length) return;
  let xml = await zip.file('xl/workbook.xml')!.async('string');
  const els = names.map(n => `<definedName name="${escXml(n.name)}"${n.comment ? ` comment="${escXml(n.comment).replace(/"/g, '&quot;')}"` : ''}>${escXml(toFileFormula(n.body))}</definedName>`).join('');
  if (/<definedNames>/.test(xml)) xml = xml.replace('</definedNames>', els + '</definedNames>');
  else if (/<definedNames\/>/.test(xml)) xml = xml.replace('<definedNames/>', `<definedNames>${els}</definedNames>`);
  else {
    let at = -1;
    for (const tag of ['<calcPr', '<oleSize', '<customWorkbookViews', '<pivotCaches', '<smartTagPr', '<smartTagTypes', '<webPublishing', '<fileRecoveryPr', '<webPublishObjects', '<extLst']) { const i = xml.indexOf(tag); if (i >= 0 && (at < 0 || i < at)) at = i; }
    if (at < 0) at = xml.lastIndexOf('</workbook>');
    xml = xml.slice(0, at) + `<definedNames>${els}</definedNames>` + xml.slice(at);
  }
  zip.file('xl/workbook.xml', xml);
}
