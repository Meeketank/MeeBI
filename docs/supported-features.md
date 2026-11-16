# What MeeBI supports

The release-facing list of what works, what works with limits, and what does not. It replaces the
earlier "every Excel function" claim. Where a line says *tested*, a test in this repository checks
it against a known result; the details and measured sizes are in
[compatibility-and-limits.md](compatibility-and-limits.md).

## Spreadsheet functions

- **505 of Excel's 520 worksheet functions work** (tested by `src/engine/__tests__/coverage.test.ts`
  and `excel365.test.ts`), including dynamic arrays, LAMBDA/LET, GROUPBY and PIVOTBY, REGEX
  functions, XLOOKUP, structured references and the financial and statistical families.
- **13 Excel functions are recognised but return #N/A with the reason**, because they need a
  service MeeBI never calls: `CUBEKPIMEMBER CUBEMEMBER CUBEMEMBERPROPERTY CUBERANKEDMEMBER CUBESET
  CUBESETCOUNT CUBEVALUE` (Analysis Services), `CALL REGISTER.ID` (Windows DLLs), `RTD` (COM
  servers), `STOCKHISTORY` (Microsoft's stock service), `TRANSLATE` (Microsoft's translation
  service) and `WEBSERVICE` (fetching while calculating). `COPILOT` and `FIELDVALUE` (Microsoft
  365 online features) behave the same way.
- **2 Excel functions are not available yet:** `T.DIST.2T` and `T.INV.2T` (use `T.DIST` /
  `T.INV` with two tails, or `TDIST` / `TINV`). They show `#NAME?`.
- Google Sheets' online functions (`IMPORTDATA IMPORTHTML IMPORTXML IMPORTFEED IMPORTRANGE
  GOOGLEFINANCE GOOGLETRANSLATE`) return #N/A with the reason; use Data > Get data instead.
- **65 MeeBI-only functions** (for example FUZZYLOOKUP, SPELLNUMBER, CAGR, QUERY, SPLIT). Excel
  does not have them: an .xlsx export keeps the value MeeBI worked out and the live formula comes
  back when the file is opened in MeeBI again.

**When a file is opened**, the import report lists every function in it that MeeBI does not have
(`#NAME?`) or cannot work out here (`#N/A`, with the reason), with the cells. **When a file is
exported**, MeeBI says what the target file cannot carry (see below) and offers the details.

## Files

| Format | Open | Save / export | What does not survive the export |
| --- | --- | --- | --- |
| .meebi (MeeBI workbook) | Yes | Yes | Nothing: everything is kept. |
| .xlsx / .xlsm (Excel) | Yes, with an import report (formulas checked against Excel's saved values) | Yes | Dashboards, measures (DAX), relationships, JavaScript/Python macros, automations; Get data query steps (the rows are kept); MeeBI-only functions arrive as values. Cells past row 1,048,576 or column XFD are left out. |
| .xls (Excel 97-2003) | Yes | Yes (asks first) | Charts, colours and most formatting. |
| .ods (LibreOffice) | Yes | Yes (asks first) | Charts, pivots, conditional formats; functions LibreOffice lacks. |
| .csv | Yes | One sheet | Other sheets, formulas (as values), formatting. |
| Power BI (.pbit, .pbip project) | Yes, .pbix/.pbit/.pbip with their data where stored | Yes | Sheet formulas (as values), macros. Measures, relationships and report pages go across. |
| PDF, pictures of tables, SQLite, JSON, Parquet and others | Read as tables | — | — |

Every export shows a progress screen while it runs and, if it fails, an error saying that no file
was downloaded and the workbook is unchanged, with **Save as .meebi** as the way to keep
everything.

## Data model, DAX, Ask

- Measures, relationships and calculated columns: **partial** DAX support (see
  compatibility-and-limits.md, "DAX and relationships").
- Ask works out totals, counts, averages, rankings, shares, date filters and follow-ups on the
  device. When more than one column could be meant, it asks which. A question it cannot read on
  the device says so plainly; with **online Ask** switched on (off by default) it may ask MeeBI's
  server, which sees only the question and the column headings.

## Saving, offline and Google Drive

- Every edit is saved on the device (browser storage or the desktop app's folder). A failed save
  says so, keeps the edits counted as unsaved (closing the tab warns) and retries.
- The installed web app works offline. An update is used only once every file has downloaded;
  until then the previous version keeps working.
- Google Drive (website, optional): live sync between editors. Saves are checked against the Drive
  version before and after upload; another person's save that lands at the same moment is merged
  in, or kept as a separate Drive file when the same cells changed, and pinned in Drive's version
  history. View-only and removed people cannot save to the file.

## Platforms

- Website (installable web app). Automated end-to-end checks run in Chromium; the release
  candidate still needs a manual pass in Edge, Firefox and Safari before those are listed as
  supported. Google Drive collaboration is on the website only.
- Windows desktop app (built by `.github/workflows/desktop.yml`).
