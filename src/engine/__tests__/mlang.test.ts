import { describe, it, expect } from 'vitest';
import { runMSync, runM, runMToFrame, unknownFunctions, mErrorMessage } from '../mEval';
import { parseM, MSyntaxError } from '../mLang';
import { MTable, MRecord, MDate, MUnsupported, MError, valueToFrame, type MHost, type MValue } from '../mValues';
import { mToQuery, describeM } from '../mSteps';
import { queryToM, mName } from '../powerQueryM';
import { runSavedQuery, type RunContext } from '../../io/sources';
import type { Frame, QueryStep } from '../pipeline';
import type { SavedQuery } from '../queries';
import { dateToSerial } from '../values';

const d = (y: number, m: number, day: number) => dateToSerial(y, m, day);

const TABLES: Record<string, Frame> = {
  Sales: {
    headers: ['Order', 'Region', 'Product', 'Amount', 'Date'],
    rows: [
      [1, 'East', 'Apples', 100, d(2024, 1, 5)],
      [2, 'West', 'Pears', 250, d(2024, 1, 20)],
      [3, 'East', 'Pears', 50, d(2024, 2, 3)],
      [4, 'North', 'Apples', 10, d(2024, 2, 14)],
      [5, 'West', 'Apples', 300, d(2024, 3, 1)],
      [6, null, 'Plums', 75, d(2024, 3, 9)],
    ],
    formats: [undefined, undefined, undefined, undefined, 'dd-mm-yyyy'],
  },
  Regions: { headers: ['Region', 'Manager'], rows: [['East', 'Asha'], ['West', 'Ben'], ['South', 'Cleo']] },
  'Sales 2023': { headers: ['Order', 'Region', 'Amount'], rows: [[90, 'East', 5], [91, 'South', 7]] },
};
const host = (): MHost => ({ dateOrder: 'dmy', tableNames: () => Object.keys(TABLES), table: n => TABLES[n] ?? null });
const ctx: RunContext = { dateOrder: 'dmy', table: n => TABLES[n] ?? null, tableNames: () => Object.keys(TABLES) };

const run = (code: string): MValue => runMSync(code, host());
const rows = (code: string) => { const f = valueToFrame(run(code)); return { headers: f.headers, rows: f.rows }; };
const value = (expr: string) => run(expr);

describe('the M language', () => {
  it('runs let … in with steps in any order, and #"quoted names"', () => {
    expect(value('let b = a * 2, a = 21, #"The Answer" = b in #"The Answer"')).toBe(42);
  });
  it('reads numbers, text escapes and comments', () => {
    expect(value('/* block */ 0x1F + 1e2 // line\n')).toBe(131);
    expect(value('"say ""hi""#(lf)ok"')).toBe('say "hi"\nok');
  });
  it('has records, lists, ranges, field and item access', () => {
    expect(value('[a = 1, b = a + 1][b]')).toBe(2);
    expect(value('{10, 20, 30}{1}')).toBe(20);
    expect(value('{1..4}')).toEqual([1, 2, 3, 4]);
    expect(value('[a = 1][z]?')).toBe(null);
    expect(value('{1}{5}?')).toBe(null);
    const r = value('[#"Unit Price" = 3, Qty = 4]') as MRecord;
    expect(r.get('Unit Price')).toBe(3);
    expect(value('[a = 1, b = 2, c = 3][[a], [c]]')).toBeInstanceOf(MRecord);
  });
  it('has functions, each and _, closures and @ recursion', () => {
    expect(value('let f = (x, optional y) => x + (y ?? 10) in {f(1), f(1, 2)}')).toEqual([11, 3]);
    expect(value('List.Transform({1, 2, 3}, each _ * _)')).toEqual([1, 4, 9]);
    expect(value('let add = (n) => (x) => x + n, plus5 = add(5) in plus5(1)')).toBe(6);
    expect(value('let fact = (n) => if n <= 1 then 1 else n * @fact(n - 1) in fact(5)')).toBe(120);
    expect(value('let f = (x as number) as number => x * 3 in f(2)')).toBe(6);
  });
  it('has if/then/else, try … otherwise, try records and error', () => {
    expect(value('if 2 > 1 then "yes" else "no"')).toBe('yes');
    expect(value('try 1 / 0 otherwise 5')).toBe(Infinity);
    expect(value('try error "boom" otherwise "caught"')).toBe('caught');
    expect(value('try Number.FromText("abc") otherwise -1')).toBe(-1);
    const t = value('try error [Reason = "Mine", Message = "bad"]') as MRecord;
    expect(t.get('HasError')).toBe(true);
    expect((t.get('Error') as MRecord).get('Message')).toBe('bad');
    expect((value('try 3') as MRecord).get('Value')).toBe(3);
    expect(() => value('error "stop here"')).toThrow(/stop here/);
  });
  it('has operators with M precedence, null rules and &', () => {
    expect(value('1 + 2 * 3 - 4 / 2')).toBe(5);
    expect(value('"a" & "b" & Text.From(1)')).toBe('ab1');
    expect(value('{1} & {2}')).toEqual([1, 2]);
    expect((value('[a = 1] & [b = 2]') as MRecord).names).toEqual(['a', 'b']);
    expect(value('null + 1')).toBe(null);
    expect(value('null = null')).toBe(true);
    expect(value('1 <> 1 or not (2 = 3) and true')).toBe(true);
    expect(value('null ?? "fallback"')).toBe('fallback');
    expect(value('5 is number and "x" is text')).toBe(true);
    expect(() => value('"a" & 1')).toThrow(/Text\.From/);
    expect(value('#date(2024, 3, 1) - #date(2024, 2, 1)')).toMatchObject({ days: 29 });
  });
  it('points at syntax errors with a line and column', () => {
    try { parseM('let\n  a = 1\n  b = 2\nin b'); throw new Error('no'); } catch (e) {
      expect(e).toBeInstanceOf(MSyntaxError);
      expect((e as MSyntaxError).line).toBe(3);
      expect((e as Error).message).toMatch(/comma/);
    }
  });
});

describe('the M library', () => {
  it('Text functions', () => {
    expect(value('{Text.Upper("ab"), Text.Lower("AB"), Text.Trim("  x  "), Text.Length("hello"), Text.Start("hello", 2), Text.End("hello", 3)}')).toEqual(['AB', 'ab', 'x', 5, 'he', 'llo']);
    expect(value('{Text.Contains("Hello", "ell"), Text.Contains("Hello", "ELL"), Text.Contains("Hello", "ELL", Comparer.OrdinalIgnoreCase), Text.StartsWith("Hello", "He")}')).toEqual([true, false, true, true]);
    expect(value('{Text.Replace("a-b-c", "-", "+"), Text.Split("a,b,c", ","), Text.Combine({"a", null, "c"}, "|")}')).toEqual(['a+b+c', ['a', 'b', 'c'], 'a|c']);
    expect(value('{Text.Proper("hello wORLD"), Text.PadStart("7", 3, "0"), Text.BeforeDelimiter("a-b-c", "-"), Text.AfterDelimiter("a-b-c", "-", {0, RelativePosition.FromEnd}), Text.Middle("abcdef", 2, 2)}')).toEqual(['Hello World', '007', 'a', 'c', 'cd']);
    expect(value('Text.Format("#{0} has #{1} items", {"Cart", 3})')).toBe('Cart has 3 items');
    expect(value('Text.Format("Hi #[name]", [name = "Al"])')).toBe('Hi Al');
    expect(value('Text.Upper(null)')).toBe(null);
  });
  it('Number and List functions', () => {
    expect(value('{Number.Round(2.5), Number.Round(3.5), Number.Round(2.355, 2), Number.RoundUp(1.2), Number.Abs(-3), Number.Mod(7, 3), Number.From("1,234.5"), Number.ToText(3.14159, "F2")}')).toEqual([2, 4, 2.36, 2, 3, 1, 1234.5, '3.14']);
    expect(value('{List.Sum({1, 2, null, 3}), List.Count({1, null}), List.Max({3, 9, 2}), List.Min({3, 9, 2}), List.Average({2, 4}), List.Distinct({1, 1, 2, 1})}')).toEqual([6, 2, 9, 2, 3, [1, 2]]);
    expect(value('{List.Sort({3, 1, 2}, Order.Descending), List.Select({1, 2, 3, 4}, each _ > 2), List.Accumulate({1, 2, 3}, 0, (s, x) => s + x), List.Contains({"a"}, "a"), List.First({}, "none")}')).toEqual([[3, 2, 1], [3, 4], 6, true, 'none']);
    expect(value('List.Sum({})')).toBe(null);
  });
  it('Date functions', () => {
    const dt = value('Date.AddMonths(#date(2024, 1, 31), 1)') as MDate;
    expect(dt.serial).toBe(d(2024, 2, 29));
    expect(value('{Date.Year(#date(2024, 5, 6)), Date.Month(#date(2024, 5, 6)), Date.Day(#date(2024, 5, 6)), Date.DayOfWeek(#date(2024, 5, 6), Day.Monday), Date.QuarterOfYear(#date(2024, 5, 6))}')).toEqual([2024, 5, 6, 0, 2]);
    expect(value('Date.ToText(#date(2024, 5, 6), "dd MMM yyyy")')).toBe('06 May 2024');
    expect((value('Date.EndOfMonth(#date(2023, 2, 10))') as MDate).serial).toBe(d(2023, 2, 28));
    expect((value('Date.FromText("2024-07-09")') as MDate).serial).toBe(d(2024, 7, 9));
    expect((value('Date.From("09/07/2024")') as MDate).serial).toBe(d(2024, 7, 9));
    expect(value('Text.From(#date(2024, 7, 9))')).toBe('09/07/2024');
    expect(value('Date.StartOfMonth(#date(2024, 7, 9)) < #date(2024, 7, 9)')).toBe(true);
  });
});

describe('real queries, end to end', () => {
  it('runs a query pasted from Excel: types, filter, custom column, group, sort', () => {
    const out = rows(`let
    Source = Excel.CurrentWorkbook(){[Name="Sales"]}[Content],
    #"Changed Type" = Table.TransformColumnTypes(Source,{{"Order", Int64.Type}, {"Region", type text}, {"Amount", type number}, {"Date", type date}}),
    #"Filtered Rows" = Table.SelectRows(#"Changed Type", each ([Region] <> null) and [Amount] >= 50),
    #"Added Custom" = Table.AddColumn(#"Filtered Rows", "Month", each Date.MonthName([Date]), type text),
    #"Grouped Rows" = Table.Group(#"Added Custom", {"Region"}, {{"Total", each List.Sum([Amount]), type nullable number}, {"Orders", each Table.RowCount(_), Int64.Type}, {"Months", each Text.Combine(List.Distinct([Month]), ", "), type text}}),
    #"Sorted Rows" = Table.Sort(#"Grouped Rows",{{"Total", Order.Descending}})
in
    #"Sorted Rows"`);
    expect(out.headers).toEqual(['Region', 'Total', 'Orders', 'Months']);
    expect(out.rows).toEqual([['West', 550, 2, 'January, March'], ['East', 150, 2, 'January, February']]);
  });

  it('merges queries the Power BI way: NestedJoin and ExpandTableColumn', () => {
    const left = rows(`let
    Source = Sales,
    Merged = Table.NestedJoin(Source, {"Region"}, Regions, {"Region"}, "Regions", JoinKind.LeftOuter),
    Expanded = Table.ExpandTableColumn(Merged, "Regions", {"Manager"}, {"Regions.Manager"}),
    Kept = Table.SelectColumns(Expanded, {"Order", "Regions.Manager"})
in
    Kept`);
    expect(left.rows).toEqual([[1, 'Asha'], [2, 'Ben'], [3, 'Asha'], [4, null], [5, 'Ben'], [6, null]]);
    expect(value('Table.RowCount(Table.NestedJoin(Sales, "Region", Regions, "Region", "R", JoinKind.Inner))')).toBe(4);
    expect(value('Table.Column(Table.NestedJoin(Regions, "Region", Sales, "Region", "S", JoinKind.LeftAnti), "Region")')).toEqual(['South']);
  });

  it('combines, renames, removes, takes and skips rows', () => {
    const out = rows(`let
    Both = Table.Combine({Table.SelectColumns(Sales, {"Order", "Region", "Amount"}), #"Sales 2023"}),
    Renamed = Table.RenameColumns(Both, {{"Amount", "Value"}, {"Order", "Id"}}),
    Removed = Table.RemoveColumns(Renamed, "Region"),
    Buffered = Table.Buffer(Removed),
    Skipped = Table.Skip(Buffered, 5),
    Top = Table.FirstN(Skipped, 2)
in
    Top`);
    expect(out).toEqual({ headers: ['Id', 'Value'], rows: [[6, 75], [90, 5]] });
    expect(value('Table.RowCount(Table.Combine({Sales, #"Sales 2023"}))')).toBe(8);
  });

  it('unpivots other columns and pivots back', () => {
    const wide = `#table({"Store", "Jan", "Feb"}, {{"A", 1, 2}, {"B", 3, null}})`;
    const long = rows(`Table.UnpivotOtherColumns(${wide}, {"Store"}, "Month", "Units")`);
    expect(long.rows).toEqual([['A', 'Jan', 1], ['A', 'Feb', 2], ['B', 'Jan', 3]]);
    const back = rows(`let L = Table.UnpivotOtherColumns(${wide}, {"Store"}, "Month", "Units") in Table.Pivot(L, List.Distinct(L[Month]), "Month", "Units", List.Sum)`);
    expect(back).toEqual({ headers: ['Store', 'Jan', 'Feb'], rows: [['A', 1, 2], ['B', 3, null]] });
  });

  it('reads CSV text, promotes headers, fills down, replaces values and removes duplicates', () => {
    const out = rows(`let
    Source = Csv.Document("Team,Name,Score#(lf)Red,Ann,10#(lf),Bob,7#(lf)Blue,Cy,n/a#(lf)Blue,Cy,n/a", [Delimiter = ",", Columns = 3]),
    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
    Blanks = Table.ReplaceValue(Promoted, "", null, Replacer.ReplaceValue, {"Team"}),
    Filled = Table.FillDown(Blanks, {"Team"}),
    Fixed = Table.ReplaceValue(Filled, "n/a", "0", Replacer.ReplaceText, {"Score"}),
    Typed = Table.TransformColumnTypes(Fixed, {{"Score", Int64.Type}}),
    Unique = Table.Distinct(Typed)
in
    Unique`);
    expect(out).toEqual({ headers: ['Team', 'Name', 'Score'], rows: [['Red', 'Ann', 10], ['Red', 'Bob', 7], ['Blue', 'Cy', 0]] });
  });

  it('keeps row-level errors in their cells, like Power Query', () => {
    const code = `let
    T = #table({"x"}, {{"1"}, {"two"}, {"3"}}),
    Typed = Table.TransformColumnTypes(T, {{"x", type number}}),
    Safe = Table.AddColumn(Typed, "y", each try [x] * 2 otherwise -1)
in
    Safe`;
    const f = valueToFrame(run(code));
    expect(f.rows).toEqual([[1, 2], [null, -1], [3, 6]]);
    expect(f.errors).toBe(1);
    expect(value(`Table.RowCount(Table.RemoveRowsWithErrors(${code.replace(/\n/g, ' ')}))`)).toBe(2);
  });

  it('reads the open workbook through Excel.Workbook too', () => {
    expect(rows('let Source = Excel.Workbook(File.Contents("C:\\\\Book.xlsx"), true), Regions = Source{[Item="Regions",Kind="Table"]}[Data] in Regions').rows).toHaveLength(3);
    expect(value('Table.ColumnNames(Excel.CurrentWorkbook())')).toEqual(['Content', 'Name']);
  });

  it('fetches Web.Contents and reads the JSON', async () => {
    const calls: string[] = [];
    const v = await runM(`let
    Source = Json.Document(Web.Contents("https://api.test/items", [Query = [page = "1"], Headers = [Accept = "application/json"]])),
    Items = Table.FromRecords(Source[items]),
    Total = List.Sum(Items[n])
in
    Total`, host(), async req => { calls.push(req.url); expect(req.headers).toEqual({ Accept: 'application/json' }); return '{"items":[{"n":2},{"n":5}]}'; });
    expect(v).toBe(7);
    expect(calls).toEqual(['https://api.test/items?page=1']);
  });

  it('names a function MeeBI does not run, even inside try', () => {
    const code = 'let Source = Sales, Fuzzy = try Table.FuzzyNestedJoin(Source, {"Region"}, Regions, {"Region"}, "R") otherwise Source in Fuzzy';
    expect(() => run(code)).toThrow(MUnsupported);
    expect(() => run(code)).toThrow(/Table\.FuzzyNestedJoin/);
    expect(unknownFunctions(code)).toEqual(['Table.FuzzyNestedJoin']);
    try { run('let a = Sales, b = Table.SelectRows(a, each [Nope] > 1) in b'); } catch (e) {
      expect(e).toBeInstanceOf(MError);
      expect(mErrorMessage(e)).toMatch(/Nope.*in step b/);
    }
    expect(() => run('Sallles')).toThrow(/wasn't recognized/);
  });

  it('turns a value into a frame for a sheet, with dates kept as dates', async () => {
    const f = await runMToFrame('Table.SelectColumns(Sales, {"Date"})', host());
    expect(f.formats?.[0]).toBe('dd-mm-yyyy');
    expect(f.rows[0][0]).toBe(d(2024, 1, 5));
  });
});

describe('M and the applied steps', () => {
  const tables = Object.keys(TABLES);
  const ALL: QueryStep[] = [
    { kind: 'filterRows', column: 'Region', op: 'eq', value: 'east' },
    { kind: 'filterRows', column: 'Amount', op: 'gt', value: '20' },
    { kind: 'filterRows', column: 'Product', op: 'contains', value: 'pp' },
    { kind: 'renameColumn', from: 'Amount', to: 'Sales' },
    { kind: 'changeType', column: 'Sales', to: 'number' },
    { kind: 'addCustom', name: 'Double', expression: '[Sales] * 2' },
    { kind: 'addConditional', name: 'Size', column: 'Sales', op: 'ge', value: '100', then: 'Big', else: 'Small' },
    { kind: 'addIndex', name: 'Index', start: 1 },
    { kind: 'sort', column: 'Sales', dir: 'desc' },
    { kind: 'keepTop', n: 10 },
    { kind: 'removeTop', n: 0 },
    { kind: 'removeDuplicates', columns: ['Order'] },
    { kind: 'removeBlankRows' },
    { kind: 'fillDown', columns: ['Region'] },
    { kind: 'replaceValues', column: 'Product', find: 'Apples', replace: 'Apple', wholeCell: true },
    { kind: 'textOp', column: 'Product', op: 'upper' },
    { kind: 'splitColumn', column: 'Product', by: 'delimiter', delimiter: 'P', at: 'first' },
    { kind: 'mergeColumns', columns: ['Product.1', 'Product.2'], separator: '-', name: 'Product' },
    { kind: 'merge', table: 'Regions', leftKey: 'Region', rightKey: 'Region', join: 'left', columns: ['Manager'] },
    { kind: 'keepColumns', columns: ['Order', 'Region', 'Sales', 'Manager', 'Product', 'Date'] },
    { kind: 'removeColumns', columns: ['Date'] },
    { kind: 'append', tables: ['Sales 2023'] },
    { kind: 'groupBy', keys: ['Region'], aggs: [{ column: 'Sales', agg: 'sum' }, { column: 'Order', agg: 'count', as: 'Orders' }] },
    { kind: 'unpivotOthers', keep: ['Region'], attribute: 'Measure', value: 'Value' },
    { kind: 'pivot', column: 'Measure', values: 'Value', agg: 'sum' },
  ];
  const q: SavedQuery = { id: 'q1', name: 'Shaped', source: { kind: 'table', table: 'Sales' }, steps: ALL };

  it('reads MeeBI\'s own M back into the same steps', () => {
    const m = queryToM(q, { tableRef: n => mName(n) });
    const back = mToQuery(m.expression, { tables });
    expect(back.source).toEqual({ kind: 'table', table: 'Sales' });
    expect(back.steps).toEqual(ALL);
    expect(back.kept).toBe(0);
  });

  it('gives the same rows from the steps and from their M', async () => {
    const steps: QueryStep[] = ALL.slice(0, 16).filter(s => s.kind !== 'addIndex');
    const sq: SavedQuery = { ...q, steps };
    const viaSteps = await runSavedQuery(sq, ctx);
    expect(viaSteps.error).toBeUndefined();
    const viaM = await runMToFrame(queryToM(sq, { tableRef: n => mName(n) }).expression, host());
    expect(viaM.headers).toEqual(viaSteps.frame.headers);
    expect(viaM.rows).toEqual(viaSteps.frame.rows);
  });

  it('keeps pasted M as the source and maps the steps after it', async () => {
    const code = `let
    Source = Excel.CurrentWorkbook(){[Name="Sales"]}[Content],
    #"Changed Type" = Table.TransformColumnTypes(Source,{{"Amount", Int64.Type}}),
    #"Added Custom" = Table.AddColumn(#"Changed Type", "Tag", each Text.Start([Product], 1) & "-" & Text.From([Order])),
    #"Filtered Rows" = Table.SelectRows(#"Added Custom", each [Amount] > 60),
    #"Sorted Rows" = Table.Sort(#"Filtered Rows",{{"Amount", Order.Descending}}),
    #"Removed Columns" = Table.RemoveColumns(#"Sorted Rows",{"Date"})
in
    #"Removed Columns"`;
    const m = mToQuery(code, { tables });
    expect(m.source.kind).toBe('m');
    expect(m.kept).toBe(3);
    expect(m.steps).toEqual([
      { kind: 'filterRows', column: 'Amount', op: 'gt', value: '60' },
      { kind: 'sort', column: 'Amount', dir: 'desc' },
      { kind: 'removeColumns', columns: ['Date'] },
    ]);
    const viaQuery = await runSavedQuery({ id: 'q2', name: 'Pasted', source: m.source, steps: m.steps }, ctx);
    const viaM = await runMToFrame(code, host());
    expect(viaQuery.error).toBeUndefined();
    expect(viaQuery.frame.rows).toEqual(viaM.rows);
    expect(viaM.rows.map(r => r[4])).toEqual(['A-5', 'P-2', 'A-1', 'P-6']);
    // the Advanced Editor shows it again as one let, with the M steps as written
    const again = queryToM({ id: 'q2', name: 'Pasted', source: m.source, steps: m.steps }, { tableRef: n => mName(n) });
    expect(again.steps.map(s => s.name)).toEqual(['Source', 'Changed Type', 'Added Custom', 'Filtered Rows', 'Sorted Rows', 'Removed Columns']);
    expect((await runMToFrame(again.expression, host())).rows).toEqual(viaM.rows);
  });

  it('lists every M step in English for the Applied Steps', () => {
    const steps = describeM(`let
    Source = Excel.CurrentWorkbook(){[Name="Sales"]}[Content],
    Kept = Table.SelectColumns(Source, {"Region", "Amount"}),
    Grouped = Table.Group(Kept, {"Region"}, {{"Total", each List.Sum([Amount])}})
in
    Grouped`, tables);
    expect(steps.map(s => s.english)).toEqual(['Start from the table Sales', 'Keep columns Region, Amount', 'Group by Region: Total']);
  });

  it('keeps an API source when its M is unchanged', () => {
    const api: SavedQuery = { id: 'q3', name: 'Api', source: { kind: 'rest', url: 'https://x.test/api', method: 'GET', headers: [], recordsPath: 'data', paging: { kind: 'none' } }, steps: [{ kind: 'keepTop', n: 5 }] };
    const m = queryToM(api, { tableRef: n => mName(n) }).expression.replace('Table.FirstN(Records, 5)', 'Table.FirstN(Records, 7)');
    const back = mToQuery(m, { tables, current: api.source });
    expect(back.source).toEqual(api.source);
    expect(back.steps).toEqual([{ kind: 'keepTop', n: 7 }]);
  });
});

it('a whole M table round-trips through valueToFrame', () => {
  const t = run('#table(type table [A = number, B = text], {{1, "x"}, {2, "y"}})') as MTable;
  expect(t.columns).toEqual(['A', 'B']);
  expect(valueToFrame(t).rows).toEqual([[1, 'x'], [2, 'y']]);
});
