// Saved queries ("Get data") written as Power Query M, the language Power BI
// and Excel use for the same job. The source (a folder of files, a web API,
// a database, a big file or another table) becomes the first steps and every
// applied step becomes one M step, named the way Power Query names them, so
// the query refreshes in Power BI exactly as it does in MeeBI.

import type { Agg } from './types';
import type { QueryStep, FilterOp, ColType } from './pipeline';
import { describeQueryStep, DATE_PART_LABEL } from './pipeline';
import type { SavedQuery, QuerySource } from './queries';
import { parseM } from './mLang';
import { describeM } from './mSteps';

/** M text literal. */
export const mText = (s: string) => `"${s.replace(/"/g, '""').replace(/\r?\n/g, '#(lf)')}"`;
/** A step or query name: #"Kept columns". */
export const mName = (s: string) => (/^[A-Za-z_][A-Za-z0-9_]*$/.test(s) && !M_KEYWORDS.has(s) ? s : `#${mText(s)}`);
/** A field inside [ ]: plain when it is a generalised identifier, quoted otherwise. */
export const mField = (s: string) => (/^[A-Za-z_][A-Za-z0-9_ ]*[A-Za-z0-9_]$|^[A-Za-z_]$/.test(s) && !M_KEYWORDS.has(s) ? s : `#${mText(s)}`);
const M_KEYWORDS = new Set(['and', 'as', 'each', 'else', 'error', 'false', 'if', 'in', 'is', 'let', 'meta', 'not', 'null', 'or', 'otherwise', 'section', 'shared', 'then', 'true', 'try', 'type']);
const mList = (xs: string[]) => `{${xs.map(mText).join(', ')}}`;

export const M_TYPE: Record<ColType, string> = { number: 'type number', text: 'type text', date: 'type date', boolean: 'type logical' };

export interface MContext {
  /** the M name of another table or query, e.g. #"Customers" (null when there is none) */
  tableRef(name: string): string | null;
  /** M expression for the folder holding big files (a parameter) */
  dataFolder?: string;
}

export interface MStep { name: string; english: string; m: string }
export interface MQuery { expression: string; steps: MStep[]; problems: string[]; refreshable: boolean }

const AGG_M: Record<Exclude<Agg, 'none'>, (col: string) => string> = {
  sum: c => `List.Sum([${mField(c)}])`, avg: c => `List.Average([${mField(c)}])`, count: c => `List.NonNullCount([${mField(c)}])`,
  countDistinct: c => `List.Count(List.Distinct([${mField(c)}]))`, min: c => `List.Min([${mField(c)}])`, max: c => `List.Max([${mField(c)}])`,
  median: c => `List.Median([${mField(c)}])`, first: c => `List.First([${mField(c)}])`, last: c => `List.Last([${mField(c)}])`,
  stdev: c => `List.StandardDeviation([${mField(c)}])`, var: c => `Number.Power(List.StandardDeviation([${mField(c)}]), 2)`,
};
const AGG_LIST: Record<Exclude<Agg, 'none'>, string> = { sum: 'List.Sum', avg: 'List.Average', count: 'List.NonNullCount', countDistinct: 'each List.Count(List.Distinct(_))', min: 'List.Min', max: 'List.Max', median: 'List.Median', first: 'List.First', last: 'List.Last', stdev: 'List.StandardDeviation', var: 'each Number.Power(List.StandardDeviation(_), 2)' };
const aggName = (agg: Agg, col: string) => `${{ sum: 'Sum', avg: 'Average', count: 'Count', countDistinct: 'Distinct count', min: 'Min', max: 'Max', median: 'Median', stdev: 'Standard deviation', var: 'Variance', first: 'First', last: 'Last', none: '' }[agg]} of ${col}`;

/** A value typed in a step: a number stays a number, anything else is text. */
const mValue = (v: string | undefined) => (v !== undefined && /^-?\d+(\.\d+)?$/.test(v.trim()) ? v.trim() : mText(v ?? ''));

/** The row test of a filter step, as the body of an `each`. */
export function mCondition(column: string, op: FilterOp, value?: string): string {
  const f = `[${mField(column)}]`;
  const t = `Text.From(${f})`;
  const ci = 'Comparer.OrdinalIgnoreCase';
  const numeric = value !== undefined && /^-?\d+(\.\d+)?$/.test(value.trim());
  switch (op) {
    case 'blank': return `${f} = null or Text.Trim(${t}) = ""`;
    case 'notBlank': return `${f} <> null and Text.Trim(${t}) <> ""`;
    case 'contains': return `Text.Contains(${t}, ${mText(value ?? '')}, ${ci})`;
    case 'notContains': return `not Text.Contains(${t}, ${mText(value ?? '')}, ${ci})`;
    case 'startsWith': return `Text.StartsWith(${t}, ${mText(value ?? '')}, ${ci})`;
    case 'endsWith': return `Text.EndsWith(${t}, ${mText(value ?? '')}, ${ci})`;
    case 'eq': return numeric ? `${f} = ${value!.trim()}` : `Text.Lower(Text.Trim(${t})) = ${mText((value ?? '').trim().toLowerCase())}`;
    case 'ne': return numeric ? `${f} <> ${value!.trim()}` : `Text.Lower(Text.Trim(${t})) <> ${mText((value ?? '').trim().toLowerCase())}`;
  }
  const sym = { gt: '>', ge: '>=', lt: '<', le: '<=' }[op];
  return `${f} <> null and ${f} ${sym} ${mValue(value)}`;
}

/** A custom column formula ([Price] * [Quantity]) as an M expression. */
export function mExpression(src: string): string {
  const toks = src.match(/\[[^\]]*\]|"(?:[^"]|"")*"|\d+(?:\.\d+)?|\.\d+|<>|<=|>=|[-+*/^&=<>()]|\S/g) ?? [];
  let p = 0;
  const peek = () => toks[p];
  const bin = (next: () => string, ops: string[], join: (op: string, a: string, b: string) => string) => (): string => {
    let left = next();
    while (ops.includes(peek())) { const op = toks[p++]; left = join(op, left, next()); }
    return left;
  };
  const primary = (): string => {
    const t = toks[p++] ?? '';
    if (t.startsWith('[')) return `[${mField(t.slice(1, -1))}]`;
    if (t.startsWith('"')) return t;
    if (t === '(') { const e = compare(); p++; return `(${e})`; }
    if (t === '-') return `-${power()}`;
    return t;
  };
  const power = bin(primary, ['^'], (_o, a, b) => `Number.Power(${a}, ${b})`);
  const mul = bin(power, ['*', '/'], (o, a, b) => `${a} ${o} ${b}`);
  const add = bin(mul, ['+', '-'], (o, a, b) => `${a} ${o} ${b}`);
  const concat = bin(add, ['&'], (_o, a, b) => `${/^Text\.From\(|^"/.test(a) || a.includes(' & ') ? a : `Text.From(${a})`} & ${/^"/.test(b) ? b : `Text.From(${b})`}`);
  const compare = bin(concat, ['=', '<>', '<', '>', '<=', '>='], (o, a, b) => `${a} ${o} ${b}`);
  return compare();
}

/** One applied step as M, given the name of the step before it. */
export function mStep(s: QueryStep, prev: string, ctx: MContext, problems: string[] = []): string {
  const P = mName(prev);
  switch (s.kind) {
    case 'keepColumns': return `Table.SelectColumns(${P}, ${mList(s.columns)})`;
    case 'removeColumns': return `Table.RemoveColumns(${P}, ${mList(s.columns)})`;
    case 'renameColumn': return `Table.RenameColumns(${P}, {{${mText(s.from)}, ${mText(s.to)}}})`;
    case 'changeType': return `Table.TransformColumnTypes(${P}, {{${mText(s.column)}, ${M_TYPE[s.to]}}})`;
    case 'filterRows': return `Table.SelectRows(${P}, each ${mCondition(s.column, s.op, s.value)})`;
    case 'sort': return `Table.Sort(${P}, {{${mText(s.column)}, Order.${s.dir === 'desc' ? 'Descending' : 'Ascending'}}})`;
    case 'keepTop': return `Table.FirstN(${P}, ${s.n})`;
    case 'removeTop': return `Table.Skip(${P}, ${s.n})`;
    case 'promoteHeaders': return `Table.PromoteHeaders(${P}, [PromoteAllScalars = true])`;
    case 'removeDuplicates': return s.columns?.length ? `Table.Distinct(${P}, ${mList(s.columns)})` : `Table.Distinct(${P})`;
    case 'removeBlankRows': return `Table.SelectRows(${P}, each not List.IsEmpty(List.RemoveMatchingItems(Record.FieldValues(_), {"", null})))`;
    case 'fillDown': return `Table.FillDown(${P}, ${mList(s.columns)})`;
    case 'fillUp': return `Table.FillUp(${P}, ${mList(s.columns)})`;
    case 'replaceValues': return `Table.ReplaceValue(${P}, ${mValue(s.find)}, ${mValue(s.replace)}, ${s.wholeCell ? 'Replacer.ReplaceValue' : 'Replacer.ReplaceText'}, {${mText(s.column)}})`;
    case 'textOp': return `Table.TransformColumns(${P}, {{${mText(s.column)}, each ${{ trim: 'Text.Trim', clean: 'Text.Clean', upper: 'Text.Upper', lower: 'Text.Lower', proper: 'Text.Proper' }[s.op]}(Text.From(_)), type text}})`;
    case 'splitColumn': {
      if (s.into === 'rows') {
        const sp = s.by === 'length' ? `Splitter.SplitTextByRepeatedLengths(${Math.max(1, s.length ?? 1)})` : `Splitter.SplitTextByDelimiter(${mText(s.delimiter ?? ',')}, QuoteStyle.None)`;
        return `Table.ExpandListColumn(Table.TransformColumns(${P}, {{${mText(s.column)}, each ${sp}(Text.From(_))}}), ${mText(s.column)})`;
      }
      const splitter = s.by === 'length' ? `Splitter.SplitTextByRepeatedLengths(${Math.max(1, s.length ?? 1)})`
        : s.at === 'first' ? `Splitter.SplitTextByEachDelimiter({${mText(s.delimiter ?? ',')}}, QuoteStyle.None, false)`
        : s.at === 'last' ? `Splitter.SplitTextByEachDelimiter({${mText(s.delimiter ?? ',')}}, QuoteStyle.None, true)`
        : `Splitter.SplitTextByDelimiter(${mText(s.delimiter ?? ',')}, QuoteStyle.None)`;
      return `Table.SplitColumn(Table.TransformColumnTypes(${P}, {{${mText(s.column)}, type text}}), ${mText(s.column)}, ${splitter})`;
    }
    case 'mergeColumns': return `Table.CombineColumns(Table.TransformColumnTypes(${P}, {${s.columns.map(c => `{${mText(c)}, type text}`).join(', ')}}), ${mList(s.columns)}, Combiner.CombineTextByDelimiter(${mText(s.separator)}, QuoteStyle.None), ${mText(s.name || 'Merged')})`;
    case 'unpivot': return `Table.Unpivot(${P}, ${mList(s.columns)}, ${mText(s.attribute || 'Attribute')}, ${mText(s.value || 'Value')})`;
    case 'unpivotOthers': return `Table.UnpivotOtherColumns(${P}, ${mList(s.keep)}, ${mText(s.attribute || 'Attribute')}, ${mText(s.value || 'Value')})`;
    case 'pivot': {
      const fn = s.agg === 'none' ? 'List.First' : AGG_LIST[s.agg];
      return `Table.Pivot(Table.TransformColumnTypes(${P}, {{${mText(s.column)}, type text}}), List.Distinct(Table.TransformColumnTypes(${P}, {{${mText(s.column)}, type text}})[${mField(s.column)}]), ${mText(s.column)}, ${mText(s.values)}, ${fn})`;
    }
    case 'groupBy': {
      const aggs = s.aggs.map(a => `{${mText(a.as?.trim() || aggName(a.agg, a.column))}, each ${a.agg === 'none' ? AGG_M.first(a.column) : AGG_M[a.agg](a.column)}${a.agg === 'count' || a.agg === 'countDistinct' ? ', Int64.Type' : ''}}`);
      return `Table.Group(${P}, ${mList(s.keys)}, {${aggs.join(', ')}})`;
    }
    case 'merge': {
      const other = ctx.tableRef(s.table);
      if (!other) problems.push(`the merge step reads ${s.table}, which is not in the export`);
      const kind = { left: 'LeftOuter', inner: 'Inner', right: 'RightOuter', full: 'FullOuter', anti: 'LeftAnti' }[s.join];
      const joined = `Table.NestedJoin(${P}, {${mText(s.leftKey)}}, ${other ?? mName(s.table)}, {${mText(s.rightKey)}}, "__merged", JoinKind.${kind})`;
      return s.join === 'anti' ? `Table.RemoveColumns(${joined}, {"__merged"})` : `Table.ExpandTableColumn(${joined}, "__merged", ${mList(s.columns)})`;
    }
    case 'append': {
      const refs = s.tables.map(t => { const r = ctx.tableRef(t); if (!r) problems.push(`the append step reads ${t}, which is not in the export`); return r ?? mName(t); });
      return `Table.Combine({${[P, ...refs].join(', ')}})`;
    }
    case 'addIndex': return `Table.AddIndexColumn(${P}, ${mText(s.name || 'Index')}, ${s.start}, 1, Int64.Type)`;
    case 'addConditional': return `Table.AddColumn(${P}, ${mText(s.name || 'Custom')}, each if ${mCondition(s.column, s.op, s.value)} then ${mValue(s.then)} else ${mValue(s.else)})`;
    case 'fromExamples': {
      // words as Flash Fill reads them: runs of letters and digits
      const W = (c: string) => `List.Select(Text.SplitAny(Text.From(Record.Field(_, ${mText(c)}) ?? ""), " ,.;:-_/\\()[]{}@#&+*'!?|<>=~^%$""#(tab)"), each _ <> "")`;
      const parts = s.pieces.map(p => {
        if (p.kind === 'lit') return mText(p.text);
        const ws = W(s.columns[p.col]);
        const cased = (x: string) => (p.mode === 'upper' ? `Text.Upper(${x})` : p.mode === 'lower' ? `Text.Lower(${x})` : p.mode === 'proper' ? `Text.Proper(${x})` : x);
        const word = p.rest ? `Text.Combine(List.Skip(${ws}, ${p.idx}), " ")` : p.fromEnd ? `List.Reverse(${ws}){${p.idx}}?` : `${ws}{${p.idx}}?`;
        return p.initial ? `Text.Start(${cased(word)}, 1)` : cased(word);
      });
      return `Table.AddColumn(${P}, ${mText(s.name || 'Custom')}, each try ${parts.join(' & ') || '""'} otherwise null, type text)`;
    }
    case 'addCustom': return `Table.AddColumn(${P}, ${mText(s.name || 'Custom')}, each ${mExpression(s.expression)})`;
    case 'changeTypes': return `Table.TransformColumnTypes(${P}, {${s.columns.map(c => `{${mText(c.column)}, ${M_TYPE[c.to]}}`).join(', ')}})`;
    case 'cleanText': return `Table.TransformColumns(${P}, {${s.columns.map(c => `{${mText(c)}, each if _ is text then Text.Trim(Text.Clean(_)) else _}`).join(', ')}})`;
    case 'replaceBlanks': { const v = mValue(s.value); return `Table.ReplaceValue(Table.ReplaceValue(${P}, null, ${v}, Replacer.ReplaceValue, ${mList(s.columns)}), "", ${v}, Replacer.ReplaceValue, ${mList(s.columns)})`; }
    case 'removeEmptyColumns': return `Table.SelectColumns(${P}, List.Select(Table.ColumnNames(${P}), (c) => List.MatchesAny(Table.Column(${P}, c), each _ <> null and _ <> "")))`;
    case 'removeErrors': return s.columns?.length ? `Table.RemoveRowsWithErrors(${P}, ${mList(s.columns)})` : `Table.RemoveRowsWithErrors(${P})`;
    case 'keepDuplicates': {
      const cols = s.columns?.length ? mList(s.columns) : `Table.ColumnNames(${P})`;
      return `let cols = ${cols}, counted = Table.Group(${P}, cols, {{"__n", Table.RowCount, Int64.Type}}), dupes = Table.RemoveColumns(Table.SelectRows(counted, each [__n] > 1), {"__n"}) in Table.Join(${P}, cols, dupes, cols, JoinKind.Inner)`;
    }
    case 'extractText': {
      const fn = (x: string) => {
        const t = `Text.From(${x})`;
        switch (s.mode) {
          case 'first': return `Text.Start(${t}, ${s.n ?? 1})`;
          case 'last': return `Text.End(${t}, ${s.n ?? 1})`;
          case 'range': return `Text.Middle(${t}, ${Math.max(0, (s.start ?? 1) - 1)}, ${s.n ?? 1})`;
          case 'before': return `Text.BeforeDelimiter(${t}, ${mText(s.delimiter ?? '')})`;
          case 'after': return `Text.AfterDelimiter(${t}, ${mText(s.delimiter ?? '')})`;
          case 'between': return `Text.BetweenDelimiters(${t}, ${mText(s.delimiter ?? '')}, ${mText(s.end ?? '')})`;
          case 'length': return `Text.Length(${t})`;
          case 'digits': return `Text.Select(${t}, {"0".."9"})`;
        }
      };
      return s.name?.trim() ? `Table.AddColumn(${P}, ${mText(s.name.trim())}, each ${fn(`[${mField(s.column)}]`)})` : `Table.TransformColumns(${P}, {{${mText(s.column)}, each ${fn('_')}}})`;
    }
    case 'numberOp': {
      const v = s.value ?? 0;
      const body = { round: `Number.Round(_, ${v}, RoundingMode.AwayFromZero)`, roundUp: `Number.RoundUp(_, ${v})`, roundDown: `Number.RoundDown(_, ${v})`, abs: 'Number.Abs(_)', multiply: `_ * ${v}`, divide: `_ / ${v}`, add: `_ + ${v}`, subtract: `_ - ${v}` }[s.op];
      return `Table.TransformColumns(${P}, {{${mText(s.column)}, each ${body}, type number}})`;
    }
    case 'datePart': {
      const c = `[${mField(s.column)}]`;
      const body = { year: `Date.Year(${c})`, quarter: `Date.QuarterOfYear(${c})`, month: `Date.Month(${c})`, monthName: `Date.MonthName(${c})`, day: `Date.Day(${c})`, dayOfWeek: `Date.DayOfWeek(${c}, Day.Monday) + 1`, dayName: `Date.DayOfWeekName(${c})`, weekOfYear: `Date.WeekOfYear(${c})`, startOfMonth: `Date.StartOfMonth(${c})`, endOfMonth: `Date.EndOfMonth(${c})`, dateOnly: `Date.From(${c})` }[s.part];
      const type = s.part === 'monthName' || s.part === 'dayName' ? 'type text' : s.part === 'startOfMonth' || s.part === 'endOfMonth' || s.part === 'dateOnly' ? 'type date' : 'Int64.Type';
      return `Table.AddColumn(${P}, ${mText(s.name?.trim() || DATE_PART_LABEL[s.part])}, each ${body}, ${type})`;
    }
    case 'duplicateColumn': return `Table.DuplicateColumn(${P}, ${mText(s.column)}, ${mText(s.name?.trim() || `${s.column} - Copy`)})`;
    case 'reorderColumns': return `Table.ReorderColumns(${P}, List.Combine({${mList(s.columns)}, List.RemoveItems(Table.ColumnNames(${P}), ${mList(s.columns)})}))`;
    case 'keepBottom': return `Table.LastN(${P}, ${s.n})`;
    case 'removeBottom': return `Table.RemoveLastN(${P}, ${s.n})`;
    case 'keepRange': return `Table.Range(${P}, ${Math.max(0, s.start - 1)}, ${s.n})`;
    case 'reverseRows': return `Table.ReverseRows(${P})`;
    case 'transpose': return `Table.Transpose(Table.DemoteHeaders(${P}))`;
  }
}

/** Power Query's own name for a step. */
export function mStepName(s: QueryStep): string {
  return ({
    keepColumns: 'Removed Other Columns', removeColumns: 'Removed Columns', renameColumn: 'Renamed Columns', changeType: 'Changed Type', filterRows: 'Filtered Rows',
    sort: 'Sorted Rows', keepTop: 'Kept First Rows', removeTop: 'Removed Top Rows', promoteHeaders: 'Promoted Headers', removeDuplicates: 'Removed Duplicates',
    removeBlankRows: 'Removed Blank Rows', fillDown: 'Filled Down', fillUp: 'Filled Up', replaceValues: 'Replaced Value', textOp: 'Transformed Text',
    splitColumn: 'Split Column', mergeColumns: 'Merged Columns', unpivot: 'Unpivoted Columns', unpivotOthers: 'Unpivoted Other Columns', pivot: 'Pivoted Column',
    groupBy: 'Grouped Rows', merge: 'Merged Queries', append: 'Appended Query', addIndex: 'Added Index', addConditional: 'Added Conditional Column', addCustom: 'Added Custom', fromExamples: 'Inserted Text Combination',
    changeTypes: 'Changed Type', cleanText: 'Cleaned Text', replaceBlanks: 'Replaced Blanks', removeEmptyColumns: 'Removed Empty Columns', removeErrors: 'Removed Errors',
    keepDuplicates: 'Kept Duplicates', extractText: 'Extracted Text', numberOp: 'Transformed Number', datePart: 'Inserted Date Part', duplicateColumn: 'Duplicated Column',
    reorderColumns: 'Reordered Columns', keepBottom: 'Kept Last Rows', removeBottom: 'Removed Bottom Rows', keepRange: 'Kept Range of Rows', reverseRows: 'Reversed Rows', transpose: 'Transposed Table',
  } as Record<QueryStep['kind'], string>)[s.kind];
}

const pathSteps = (expr: string, path: string | undefined) => (path ?? '').split(/[./]/).map(x => x.trim()).filter(Boolean).reduce((e, k) => (/^\d+$/.test(k) ? `${e}{${k}}` : `${e}[${mField(k)}]`), expr);
const headerRecord = (hs: { name: string; value: string; secret?: boolean }[]) => `[${hs.filter(h => h.name.trim()).map(h => `${mField(h.name)} = ${mText(h.secret ? '' : h.value)}`).join(', ')}]`;

/** The first steps of a query: where the data comes from. */
export function mSourceSteps(src: QuerySource, ctx: MContext, problems: string[]): { steps: MStep[]; refreshable: boolean } {
  const step = (name: string, english: string, m: string): MStep => ({ name, english, m });
  switch (src.kind) {
    case 'table': {
      const ref = ctx.tableRef(src.table);
      if (!ref) problems.push(`the source table ${src.table} is not in the export`);
      return { steps: [step('Source', `Start from the table ${src.table}`, ref ?? mName(src.table))], refreshable: !!ref };
    }
    case 'folder': {
      const ext = (src.files[0] ?? '').toLowerCase().split('.').pop() ?? 'csv';
      const read = ext === 'xlsx' || ext === 'xlsm' || ext === 'xls'
        ? 'Excel.Workbook([Content], true){0}[Data]'
        : `Table.PromoteHeaders(Csv.Document([Content], [Delimiter = ${mText(ext === 'tsv' ? '\t' : ',')}, Encoding = 65001, QuoteStyle = QuoteStyle.Csv]), [PromoteAllScalars = true])`;
      const steps = [step('Source', `Read the list of files in the folder ${src.folder}`, `Folder.Files(${mText(src.path ?? src.folder)})`)];
      if (src.files.length) steps.push(step('Kept Files', `Keep the ${src.files.length} file${src.files.length === 1 ? '' : 's'} that were picked`, `Table.SelectRows(Source, each List.Contains(${mList(src.files)}, [Name]))`));
      steps.push(step('Read Files', 'Read each file as a table', `Table.AddColumn(${mName(steps[steps.length - 1].name)}, "Data", each ${read})`));
      steps.push(step('Combined Files', 'Stack the files on top of each other', 'Table.Combine(#"Read Files"[Data])'));
      if (!src.path) problems.push('the folder path is the folder name only; set the full path in Power Query');
      return { steps, refreshable: true };
    }
    case 'rest': {
      const opts: string[] = [];
      if (src.headers.length) opts.push(`Headers = ${headerRecord(src.headers)}`);
      if (src.method === 'POST') opts.push(`Content = Text.ToBinary(${mText(src.body ?? '')})`);
      if (src.headers.some(h => h.secret)) problems.push('secret headers (API keys) are left empty; type them into Power Query');
      if (src.paging.kind !== 'none') problems.push('only the first page of the API is read; Power BI needs a paging function for the rest');
      const steps = [step('Source', `Call the web API ${src.url}`, `Json.Document(Web.Contents(${mText(src.url)}${opts.length ? `, [${opts.join(', ')}]` : ''}))`)];
      steps.push(step('Records', src.recordsPath ? `Go to ${src.recordsPath} in the answer` : 'Take the records of the answer', `Table.FromRecords(${pathSteps('Source', src.recordsPath)})`));
      return { steps, refreshable: true };
    }
    case 'graphql': {
      const body = `Json.FromValue([query = ${mText(src.query)}${src.variables?.trim() ? `, variables = Json.Document(${mText(src.variables)})` : ''}])`;
      const headers = headerRecord([{ name: 'Content-Type', value: 'application/json' }, ...src.headers]);
      if (src.headers.some(h => h.secret)) problems.push('secret headers (API keys) are left empty; type them into Power Query');
      return {
        steps: [
          step('Source', `Ask the GraphQL API ${src.url}`, `Json.Document(Web.Contents(${mText(src.url)}, [Headers = ${headers}, Content = ${body}]))`),
          step('Records', src.recordsPath ? `Go to ${src.recordsPath} in the answer` : 'Take the records of the answer', `Table.FromRecords(${pathSteps('Source', src.recordsPath)})`),
        ], refreshable: true,
      };
    }
    case 'database': {
      const c = src.conn;
      const server = `${c.host ?? 'localhost'}${c.port ? `:${c.port}` : ''}`;
      const q = `[Query = ${mText(src.sql)}]`;
      const m = c.kind === 'postgres' ? `PostgreSQL.Database(${mText(server)}, ${mText(c.database ?? '')}, ${q})`
        : c.kind === 'mysql' ? `MySQL.Database(${mText(server)}, ${mText(c.database ?? '')}, [ReturnSingleDatabase = true, Query = ${mText(src.sql)}])`
        : c.kind === 'sqlserver' ? `Sql.Database(${mText(c.port ? `${c.host},${c.port}` : c.host ?? 'localhost')}, ${mText(c.database ?? '')}, ${q})`
        : `Odbc.Query(${mText(`driver={SQLite3 ODBC Driver};database=${c.file ?? ''}`)}, ${mText(src.sql)})`;
      if (c.kind === 'sqlite') problems.push('SQLite is read through ODBC; install the SQLite3 ODBC driver on the Power BI computer');
      return { steps: [step('Source', `Run the SQL query on the ${c.kind} database ${c.database ?? c.file ?? ''}`.trim(), m)], refreshable: true };
    }
    case 'bigfile': {
      const folder = ctx.dataFolder ?? mText('C:\\MeeBI');
      const file = `File.Contents(${folder} & ${mText('\\' + src.fileName)})`;
      const parquet = /\.(parquet|pq)$/i.test(src.fileName);
      const steps = [step('Source', `Read the file ${src.fileName}`, parquet ? `Parquet.Document(${file})` : `Table.PromoteHeaders(Csv.Document(${file}, [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]), [PromoteAllScalars = true])`)];
      if (src.sql) problems.push('the SQL run on the big file in MeeBI is not carried over; the whole file is read');
      return { steps, refreshable: true };
    }
    case 'file': case 'link': {
      const where = src.kind === 'file' ? src.fileName : src.url;
      const contents = src.kind === 'file' ? `File.Contents(${ctx.dataFolder ?? mText('C:\\MeeBI')} & ${mText('\\' + src.fileName)})` : `Web.Contents(${mText(src.url)})`;
      const ext = (where.split(/[?#]/)[0].split('.').pop() ?? '').toLowerCase();
      const format = src.format !== 'auto' ? src.format : ext === 'json' ? 'json' : ext === 'xml' ? 'xml' : /^(parquet|pq)$/.test(ext) ? 'parquet' : /^xls/.test(ext) ? 'excel' : /^(sqlite|db)$/.test(ext) ? 'sqlite' : 'csv';
      if (src.kind === 'file') problems.push(`put ${src.fileName} in the data folder the "MeeBI data folder" parameter points at`);
      const read = `Read ${src.kind === 'file' ? 'the file' : 'the web file'} ${where}`;
      switch (format) {
        case 'json': return { steps: [step('Source', read, `Json.Document(${contents})`), step('Records', src.recordsPath ? `Go to ${src.recordsPath} in the file` : 'Take the records of the file', `Table.FromRecords(${pathSteps('Source', src.recordsPath)})`)], refreshable: true };
        case 'xml': return { steps: [step('Source', read, `Xml.Tables(${contents})`)], refreshable: true };
        case 'parquet': return { steps: [step('Source', read, `Parquet.Document(${contents})`)], refreshable: true };
        case 'excel': return { steps: [step('Source', read, `Excel.Workbook(${contents}, true)`), step('Sheet', src.table ? `Take the sheet ${src.table}` : 'Take the first sheet', src.table ? `Source{[Item = ${mText(src.table)}, Kind = "Sheet"]}[Data]` : 'Source{0}[Data]')], refreshable: true };
        case 'sqlite': problems.push('a SQLite file cannot be read by Power Query directly; its rows are kept as they were loaded'); return { steps: [step('Source', read, mText(where))], refreshable: false };
        default: return { steps: [step('Source', read, `Table.PromoteHeaders(Csv.Document(${contents}, [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]), [PromoteAllScalars = true])`)], refreshable: true };
      }
    }
    case 'm': {
      // the person's own M: each of its let steps, as written
      try {
        const root = parseM(src.code);
        if (root.t === 'let' && root.body.t === 'id' && root.body.name === root.binds[root.binds.length - 1].name) {
          const words = describeM(src.code);
          return { steps: root.binds.map((b, i) => step(b.name, words[i]?.english ?? 'M step', src.code.slice(b.e.s, b.e.en))), refreshable: true };
        }
      } catch (e) { problems.push(`the M code does not parse: ${(e as Error).message}`); }
      return { steps: [step('Source', 'M code', src.code.trim())], refreshable: true };
    }
    case 'odata': {
      if (src.headers.some(h => h.secret)) problems.push('secret headers (API keys) are left empty; type them into Power Query');
      const opts = src.headers.length ? `, null, [Headers = ${headerRecord(src.headers)}]` : '';
      return { steps: [step('Source', `Read the OData feed ${src.url}`, `OData.Feed(${mText(src.url)}${opts})`)], refreshable: true };
    }
  }
}

/** A whole saved query as one M `let ... in` expression, with each step in English. */
export function queryToM(q: SavedQuery, ctx: MContext): MQuery {
  const problems: string[] = [];
  const { steps, refreshable } = mSourceSteps(q.source, ctx, problems);
  const taken = new Set(steps.map(s => s.name.toLowerCase()));
  for (const s of q.steps) {
    if (s.off) continue;
    let name = mStepName(s), i = 1;
    while (taken.has(name.toLowerCase())) name = `${mStepName(s)} ${++i}`;
    taken.add(name.toLowerCase());
    steps.push({ name, english: describeQueryStep(s), m: mStep(s, steps[steps.length - 1].name, ctx, problems) });
  }
  return { expression: letExpression(steps), steps, problems: [...new Set(problems)], refreshable };
}

/** Steps joined into `let ... in last`. */
export function letExpression(steps: { name: string; m: string }[]): string {
  return ['let', ...steps.map((s, i) => `    ${mName(s.name)} = ${s.m}${i < steps.length - 1 ? ',' : ''}`), 'in', `    ${mName(steps[steps.length - 1].name)}`].join('\n');
}
