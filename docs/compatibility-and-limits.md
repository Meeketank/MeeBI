# Compatibility and limits

What MeeBI is tested to do with real workbooks, how big a workbook it handles, and where it is
known to fall short. Every claim here points at a test or a measurement in this repository. A
feature that exists but has no test against a reference result is listed as **not verified**, not
as supported.

There is no row limit written into MeeBI, and there is no promise of unlimited rows either. What
limits a workbook is memory and time on the machine it runs on. The numbers below are measured,
and the recommended sizes leave room for a browser tab, which usually has less memory and a
slower JavaScript engine than the machine the benchmark ran on.

## Measured limits

`npm run bench` builds workbooks of growing size and times each step. The latest run is in
[`bench/results/latest.md`](../bench/results/latest.md) (and `.json`). Re-run it after changes
to the calculation engine or the file readers.

Measured 2026-10-28 on Intel(R) Xeon(R) Processor @ 2.80GHz, 4 cores, 17 GB, Node v22.22.0. Times are for one run in Node; memory is the JavaScript heap held after the step.

| Step | Rows | Time | Heap after | Note |
| --- | ---: | ---: | ---: | --- |
| Open CSV (8 columns) | 10,000 | 120 ms | 46 MB | 0 MB of text, 10,001 rows read |
| Open CSV (8 columns) | 100,000 | 363 ms | 64 MB | 4 MB of text, 100,001 rows read |
| Open CSV (8 columns) | 500,000 | 1.2 s | 144 MB | 19 MB of text, 500,001 rows read |
| Open CSV (8 columns) | 1,000,000 | 2.3 s | 249 MB | 38 MB of text, 1,000,001 rows read |
| Calculate a formula column (first time) | 10,000 | 242 ms | 61 MB |  |
| Recalculate after one edit | 10,000 | 2 ms | 61 MB |  |
| Add SUM, SUMIFS and COUNTIFS over the column | 10,000 | 29 ms | 62 MB | SUM = 1,343,540 |
| Recalculate after one edit (with totals) | 10,000 | 26 ms | 62 MB |  |
| Calculate a formula column (first time) | 100,000 | 2.3 s | 181 MB |  |
| Recalculate after one edit | 100,000 | 16 ms | 181 MB |  |
| Add SUM, SUMIFS and COUNTIFS over the column | 100,000 | 220 ms | 190 MB | SUM = 13,431,665 |
| Recalculate after one edit (with totals) | 100,000 | 182 ms | 191 MB |  |
| Calculate a formula column (first time) | 500,000 | 14.3 s | 778 MB |  |
| Recalculate after one edit | 500,000 | 101 ms | 778 MB |  |
| Add SUM, SUMIFS and COUNTIFS over the column | 500,000 | 1.5 s | 802 MB | SUM = 67,156,388 |
| Recalculate after one edit (with totals) | 500,000 | 1.6 s | 806 MB |  |
| Calculate a formula column (first time) | 1,000,000 | 34.1 s | 1597 MB |  |
| Recalculate after one edit | 1,000,000 | 85 ms | 1597 MB |  |
| Add SUM, SUMIFS and COUNTIFS over the column | 1,000,000 | 4.4 s | 1516 MB | SUM = 134,312,915 |
| Recalculate after one edit (with totals) | 1,000,000 | 4.0 s | 1524 MB |  |
| XLOOKUP per row into a 500-row table | 10,000 | 499 ms | 82 MB |  |
| XLOOKUP per row into a 500-row table | 50,000 | 2.2 s | 176 MB |  |
| XLOOKUP per row into a 500-row table | 100,000 | 4.6 s | 246 MB |  |
| Save as .xlsx (with a formula column) | 10,000 | 1.2 s | 84 MB | 0.5 MB file |
| Open .xlsx (full reader) | 10,000 | 852 ms | 93 MB |  |
| Open .xlsx (big-file reader) | 10,000 | 91 ms | 90 MB |  |
| Save as .xlsx (with a formula column) | 100,000 | 11.8 s | 235 MB | 5.3 MB file |
| Open .xlsx (full reader) | 100,000 | 7.4 s | 307 MB |  |
| Open .xlsx (big-file reader) | 100,000 | 408 ms | 279 MB |  |
| Save as .xlsx (with a formula column) | 250,000 | 36.9 s | 436 MB | 13.2 MB file |
| Open .xlsx (full reader) | 250,000 | 19.2 s | 602 MB |  |
| Open .xlsx (big-file reader) | 250,000 | 982 ms | 539 MB |  |

Before the speed fixes in this pass, the same machine took 7.0 s (1,000,000 rows) and 3.1 s
(500,000 rows) to update the column totals after one edit, and 23.5 s for 100,000 lookups.

### What that means in practice

| Workbook | Recommended | Why |
| --- | --- | --- |
| Sheet with formulas in every row | up to about 250,000 formula rows | The first calculation of 500,000 formula rows takes about 14 s and holds about 0.8 GB; a browser tab often has 2 to 4 GB in all. One edit after that is fast (about 0.1 s) unless a total depends on the whole column. |
| Totals over a whole column (SUM, SUMIFS, COUNTIFS) | up to about 500,000 rows for live editing | Each edit re-reads the column: about 1.6 s at 500,000 rows, about 4 s at 1,000,000. |
| Lookups (XLOOKUP, VLOOKUP, INDEX/MATCH) per row | up to about 100,000 rows | About 4.6 s for 100,000 lookups into a 500-row table, on first calculation. |
| CSV data (no formulas) | up to about 1,000,000 rows in a sheet; beyond that, Big data | 1,000,000 rows open in about 2.3 s. Text files over 80 MB, and Parquet files, open in Big data (DuckDB), which queries the file without loading every row into the sheet. |
| .xlsx files | up to about 250,000 rows | Opening uses the quick reader for plain data files over 1.5 MB (about 1 s at 250,000 rows); files with notes, links, validation or macros use the full reader (about 19 s). Saving 250,000 rows takes about 37 s, during which the page does not respond. |

Above these sizes MeeBI keeps working but gets slow, and a browser tab can run out of memory.
Opening a file in a background worker means an out-of-memory failure is reported instead of
freezing the page (`src/io/importAsync.ts`).

## Big tables (DuckDB): editing, keys and formulas

A file over 80 MB (or a Parquet file) opens as a big table: the rows stay in DuckDB and only the
rows on screen are read. The grid works as a sheet does: typing, F2, double-click, Enter/Tab,
Ctrl+arrows, Ctrl+Home/End, Shift and Ctrl+Shift selection, Ctrl+A, Ctrl+C/X/V, Ctrl+Z/Y, Ctrl+D/R,
Ctrl+Enter, the fill handle (drag, double-click), Delete, Ctrl+B/I/U and the number-format keys,
Ctrl+F/H, Ctrl+G and the Name Box, Ctrl+Shift+L, F4 in a formula, Alt+= and column auto-fit.

Measured 2026-10-28 in headless Chromium on the machine above, with a 14-column sales file
(the same file repeated for 5,000,000 rows). Times are from the key press until the rows show.

| Step | 1,000,000 rows (125 MB) | 5,000,000 rows (626 MB) |
| --- | ---: | ---: |
| Open the file | about 9 s | about 27 s |
| Jump to the last row (Ctrl+Down, Name Box) and show it | under 0.4 s | 0.3 s |
| Ctrl+D (or Ctrl+Enter) a row formula such as `=I2*J2` down the whole column | 0.9 s | 4.1 s |
| Copy a whole column (Ctrl+C) | 9 s | 41 s (with progress) |
| A total under the data, `=SUM(K2:K1000001)` | under 4 s | |
| Reopen after a reload, with edits and formulas kept | 2.4 s | |

How formulas behave on a big table:

- A formula typed into a cell keeps the formula: the formula bar and F2 show it, and copy/paste,
  Ctrl+D and the fill handle carry it. References to the cell's own row are written as the row's
  columns (`=I2*J2` in row 2 becomes `=[@[Units Sold]]*[@[Unit Price]]`), as in an Excel table.
  DuckDB works those out, and works them out again when the row changes.
- Filled down a whole column, a row formula becomes a calculated column: one step over every row.
- Formulas typed under the data (totals, `MAX`, `COUNTIFS` over whole columns) are worked out by
  DuckDB over every row and again after each change.
- Row formulas are read with the sheet's own formula parser and written as one DuckDB expression.
  More than 100 sheet functions work this way (IF, IFS, SWITCH, CHOOSE, AND/OR/XOR, IFERROR,
  ROUND/ROUNDUP/ROUNDDOWN, MOD, CEILING, FLOOR, SUM/AVERAGE/MIN/MAX of the row, LEFT/RIGHT/MID, FIND,
  SEARCH, SUBSTITUTE, REPLACE, TEXTJOIN, TEXTBEFORE/AFTER, TEXT with number and date formats, REGEX*,
  DATE, EDATE, EOMONTH, DATEDIF, WEEKDAY, WEEKNUM, and more). They follow Excel's rules: text compares
  without case, a blank joins text as "", WEEKDAY starts on Sunday = 1, MOD takes the divisor's sign.
  `src/engine/__tests__/big-formula-parity.test.ts` runs 130 formulas through both the sheet engine
  and DuckDB and expects the same answer on every row. A function DuckDB can't do (XLOOKUP, a whole
  column such as `SUM(Sales[Units])`) is worked out by the sheet engine one row at a time instead.

Also on a big table, as on a sheet: Flash Fill (Ctrl+E, filling the blanks of a text column on every
row), Show Formulas (Ctrl+\`), Ctrl+[ and Ctrl+] (go to what a formula reads, or what reads the
cell), Go To Special (counted over every row, marked as rows scroll into view), Ctrl+Shift+& and
Ctrl+Shift+_ (box borders), ### for numbers too wide for their column, TRUE/FALSE in capitals, and the
richer cell formats (border line styles, diagonals, pattern and gradient fills, text angle, Shrink to fit).

Known limits (each says so on screen when reached):

- A formula in a data cell that reads other rows (`=I3-I2`, `=SUM(I2:I10)`) is worked out when it is
  typed, filled or pasted, but not again when those other rows change. Excel would recalculate it.
  After each change to the table MeeBI says how many such formulas kept their earlier answer.
- Formula columns that read other formula columns (B = A×2, C = B+1) are worked out again in order
  after a change, so C never lags behind B.
- A visual on a big table that the big-table engine can't run says so instead of showing totals of
  the preview rows.
- Block changes that list each cell (paste, clear or fill of part of a column, fill with a series,
  formulas that read other rows) go up to 200,000 rows at a time. Whole columns have no such limit.
- Copy puts up to 5,000,000 cells on the clipboard (for example a million rows of five columns),
  about 9 s per million rows. For more, CSV downloads every row.
- How far it scales is set by the machine: DuckDB keeps the table compressed on this device's
  storage, and a browser tab usually has 2 to 4 GB of memory. Tens of millions of rows have been
  opened; trillions of rows are beyond any single computer and are not supported.

## Compatibility by area

Status: **Tested** means there are tests that compare results with a reference (usually the value
Excel gives). **Partial** means some cases are tested and known gaps are listed. **Not verified**
means the feature exists but nothing compares it with a reference.

### Spreadsheet formulas: Tested, with known gaps

`src/engine/__tests__/formula-edge-cases.test.ts` checks about 150 formulas against Excel's results,
grouped by the places spreadsheets most often disagree:

- **Blank cells.** A formula ending on an empty cell shows 0 (`=A2`); blanks equal both 0 and `""`;
  COUNT/COUNTA/COUNTBLANK/AVERAGE skip or count them as Excel does.
- **Errors.** Propagation, IFERROR/IFNA/ERROR.TYPE, and the errors Excel gives for POWER(0,0),
  FACT(171), negative LEFT/RIGHT/MID counts, overflow, empty FILTER results.
- **AGGREGATE and SUBTOTAL.** All 19 AGGREGATE functions and its 8 options (skip errors, hidden
  rows, nested subtotals). SUBTOTAL leaves out rows the filter hides with every code, and rows
  hidden by hand with 101 to 111, and is worked out again when rows are hidden or shown.
- **Dates.** The 1900 leap-year day (serial 60), serial 0 (0 January 1900), month overflow in DATE,
  EOMONTH/EDATE at month ends, NETWORKDAYS, YEARFRAC, DATEDIF.
- **Numbers and coercion.** Rounding halves away from zero, `0.1+0.2=0.3`, `-2^2 = 4`, text that
  looks like a number in arithmetic and in SUM, VALUE with separators, percents and currency.
- **Arrays and spills.** Array constants, SEQUENCE/FILTER/TAKE, `#SPILL!` when the spill area is not
  empty, INDIRECT and OFFSET.
- **Names and structured references.** Defined names, `Table[Column]`, `[#Headers]`, `[#Data]`.
- **Circular references.** With iterative calculation on, chains settle as in Excel.

The full function list is checked to exist in `coverage.test.ts` and `excel365.test.ts`; that
checks the name is recognised, not that every argument combination matches Excel.

Known differences:

- With iterative calculation off, a circular reference shows `#CIRC!` in the cell. Excel shows 0
  and a warning. This is deliberate: a wrong 0 that flows into totals is harder to notice.
- Locale: formulas use `,` between arguments and `.` for decimals. `;` between arguments is also
  accepted (`=IF(A1>0;"a";"b")`), but a decimal comma is not: `=1,5*2` is an error and
  `=ROUND(2,567;1)` reads three arguments.
- DOLLAR and currency formats follow MeeBI's currency settings, which can differ from a given
  Excel install's regional settings.
- SUBTOTAL and AGGREGATE skip hidden rows, never hidden columns, as in Excel.

### Import and export: Tested for .xlsx, .csv and .tank

`src/engine/__tests__/roundtrip.test.ts` saves one workbook with every part a format holds, opens it
again and compares part by part, then does it a second time to check nothing drifts:

| Part | .xlsx | .csv | .tank |
| --- | --- | --- | --- |
| Values, formulas and their results | Kept | Values only (formulas become their results) | Kept exactly |
| Number formats, fonts, fills, borders, alignment | Kept | Not held by the format | Kept exactly |
| Currency formats | Kept as in the file; listed in the import report when they differ from the workbook's currency | n/a | Kept exactly |
| Column widths, row heights | Kept (converted both ways by `src/io/xlsxUnits.ts`) | n/a | Kept exactly |
| Hidden rows and columns, merges, frozen panes, outline levels, tab colour, gridlines | Kept | n/a | Kept exactly |
| Conditional formatting (rules, colour scales) | Kept | n/a | Kept exactly |
| Defined names, notes, links, data validation | Kept | n/a | Kept exactly |
| Hidden sheets | Kept | n/a | Kept exactly |
| Text that looks like a number ("0012"), line breaks, quotes | Kept | Kept | Kept exactly |

Other parts have their own tests: PivotTables (`xlsx-pivots`, `xlsx-pivot-import`), charts
(`xlsx-charts`), tables, sparklines, protection and threaded comments (`xlsxextras`, `protection`),
dynamic arrays and LAMBDA names (`xlsx-formulas`), and messy real-world layouts (`messy-workbooks`).
Every import builds a compatibility report that lists what was kept, changed, unsupported or left
out, and checks up to 50,000 formulas against the values Excel saved (`import-report.test.ts`).

Not verified: .ods and .xls round trips; charts and pivots surviving a second round trip; files
saved by Google Sheets or LibreOffice.

### DAX and relationships: Partial

Tests in `dax`, `daxmore`, `daxquery`, `datamodel`, `modelextras` and `pbip` cover CALCULATE filter
changes, time intelligence (TOTALYTD, SAMEPERIODLASTYEAR, DATEADD), USERELATIONSHIP on inactive
relationships, calculation groups, and one context-transition case. Not verified against Power BI
results: many-to-many relationships beyond one case, bidirectional filtering, blank-row behaviour
for unmatched keys, and totals that differ from the sum of rows.

### SQL and M: Partial

SQL runs in DuckDB (Big data) and is tested in `bigquery` and `big-stats-sql`. M (Power Query) has
27 tests in `mlang`. There is no written list of the supported M functions, and no test that the
same transformation gives the same rows in M, SQL and the in-memory engine.

### Visual calculations, dashboard interactions, printing: Partial

Running totals, percent of total, rank and moving averages (`dashboard-interactivity`,
`big-table-calculations`), cross-filtering, drillthrough and bookmarks (`report-nav`,
`dashboard-interactivity`), and paginated exports (`paginated`, `dossier-export`) have tests.
Not verified: these features used together on one page, mobile layouts against a reference, and
rendering differences between browsers.

### Automations: Partial, and only while MeeBI is open

Automations run in the open tab or desktop app. **Timers do not run after the tab or app is
closed, and missed runs are not made up later.** The Automations dialog says so. For a run that
must happen with nothing open, use a scheduler outside MeeBI.

What is tested (`automations.test.ts`): triggers, conditions that fire only when they newly hold,
runs one at a time in order, a repeat of the same automation while it is still waiting runs once
(logged as skipped), and a failed step reports which step failed, what had already been done (it
is not undone) and which steps did not run. Not done: retries, cancelling a run in progress,
checkpoints to resume from, and run history kept after the app is closed (only the last run is
saved with the workbook).

## Long work: background and cancelling

| Work | Runs | Can be cancelled |
| --- | --- | --- |
| Opening a spreadsheet or CSV over 200 KB | Background worker | Yes: Cancel on the loading screen stops the worker; nothing is changed |
| Big data queries | DuckDB in its own worker, loaded only when first used | Not from the UI |
| Python | Pyodide in its own worker, loaded only when first used | Not from the UI |
| Formula calculation | The page (main thread) | No |
| Saving .xlsx | The page | No |

Calculation runs on the page because the grid, charts and every tool read results synchronously.
Moving it to a worker means keeping a copy of the workbook in the worker and making every reader
wait for results; that is a larger change than this pass. Until then, the measured limits above
are what keeps editing responsive.

## Fixed in this pass

- AGGREGATE was handed to a library that ignored its options (`=AGGREGATE(9,6,…)` returned an
  error instead of skipping it). It is now worked out here, with all functions and options.
- SUBTOTAL counted rows hidden by a filter, and 101-111 counted rows hidden by hand.
- `=A2` on an empty cell showed a blank; Excel shows 0, and `=A2=""` style checks downstream
  depend on it.
- MONTH(0) and DAY(0) gave December 31 1899; POWER(0,0), FACT(171) and negative LEFT/RIGHT/MID
  counts did not give Excel's errors.
- .xlsx export dropped hidden rows and columns past the last filled cell.
- Column widths grew by about half and row heights shrank on every .xlsx round trip (the two file
  readers and the writer used different conversions).
- Imported euro, dollar and pound formats were relabelled with the workbook's currency (₹ by
  default) without converting the numbers. They now keep the file's currency.
- A link on a number cell came back from .xlsx as text.
- Totals over big columns and per-row lookups were slow; see the measured times above.

## Limits that say so (second audit)

Every limit below is reported where it is hit; none cuts results short silently.

| Where | Limit | What you see |
|---|---|---|
| Sheet grid | 1,000,000,000 rows, 100,000,000 columns (A to HJUNYV), stored sparsely so a far cell such as AHAJAK272891 is as quick as A1 | Typing or going past the end says so |
| One range in a formula | 50,000,000 cells, except SUM, COUNT, COUNTA, AVERAGE, MAX, MIN, PRODUCT, MEDIAN, STDEV and VAR, which read only the filled cells of any size of range | #CALC! naming the limit |
| REST paging | Max pages (default 50), 2,000,000 records | The load/refresh message says it stopped and the API has more |
| OData paging | Max pages (default 1,000), 1,048,575 records | Same |
| GraphQL | data that comes with errors | Loaded, with a note naming the failed fields |
| Nested JSON/XML expansion | 2,000,000 rows | A note to turn off Expand or narrow the records path |
| SQLite and Parquet files as a query | 1,048,575 rows | A note to open the file as Big Data for every row |
| PDF tables | 500 pages | A note that the table may continue on pages not read |
| Merge step | 5,000,000 output rows | The step stops before building them, with how many it would make |
| GENERATESERIES | 1,000,000 rows | #NUM! naming the limit |
| Forecast sheet | 10,000 future points | The message says where it stopped short of the end asked for |
| Lock / Unlock | 2,000,000 cells | Refused, nothing half done; whole columns cover the data + 10,000 rows |
| Automatic links between tables | 120 tables | The open message says links were not guessed |
| Reconcile with sequence | 25,000,000 key pairings | Says order could not be checked (distinct IDs of any length are fine) |
| .xlsx export of big tables | preview rows only | Asked before the export, not after |
| .meebi files and backups | big tables keep preview and edits | Said when saving; listed in the backup README |
| Incremental refresh | new rows from the watermark on | Each refresh says that changed, deleted or back-dated rows are not re-read |
| English helper | 12 sheets, 40 columns, 600 characters | The rest of the workbook is not sent; the built-in reader still sees everything |

Excel names that belong to one sheet are kept as workbook names when no other name has the same
spelling; only clashing ones are skipped (listed in the import report).

## Re-running

```
npm test            # all tests, including the formula and round-trip checks above
npm run bench       # the measured limits (several minutes); BENCH_MAX_ROWS=100000 for a quick pass
```
