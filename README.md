# MeeBI

**Spreadsheets, data models, pivot tables and interactive reports in one private, offline web app** — the everyday parts of Excel and Power BI, working together on the same data.

Everything runs in your browser. Files you open never leave your machine; workbooks are saved automatically in the browser and can be saved as `.meebi` files or exported to Excel.

## Quick start

Requires [Node.js](https://nodejs.org) 18+.

```bash
npm install
npm run dev        # http://localhost:5173
```

On Windows you can double-click **`start.bat`** instead.

Other scripts: `npm run build` (type-check + production build into `dist/`), `npm run preview`, `npm test` (engine test suite), `npm run typecheck`.

Deploying: `dist/` is a static site. `vercel.json` is included — import the repo into Vercel and it builds with `npm run build`. When served over HTTPS it is an installable app (Chrome/Edge → *Install MeeBI*) that works offline.

## Windows desktop app

MeeBI also ships as a desktop app (Electron) built from exactly the same code as the website, so every change to the app reaches the desktop version too. It has a native File / Edit / View / Help menu, file associations (double-click a `.meebi`, `.xlsx` or `.csv` file to open it in MeeBI), a single window that receives files opened later, native save dialogs and automatic updates. Everything works offline: fonts are bundled and nothing is fetched from the internet. The optional Gemini helper for hard sentences only runs on the website (its key lives on the server), so the desktop app always uses its own built-in understanding.

### Installing

Download `MeeBI-Setup-<version>.exe` from the latest release of the release repository (default [Meeketank/MeeBI-desktop](https://github.com/Meeketank/MeeBI-desktop/releases/latest)) and run it. The app is not code-signed, so the first time Windows SmartScreen shows *More info → Run anyway*.

### Updates

The installed app checks for a new version when it starts and every 6 hours, downloads it quietly in the background, then asks *Restart now* or *Later*. Later installs it the next time MeeBI is closed. *Help → Check for updates…* checks on demand. Offline, the check simply does nothing. The portable `.exe` and the zip do not update themselves.

### How releases are made

`.github/workflows/desktop.yml` runs on every merge to `main`: it runs the typecheck and tests, builds the installer on a Windows runner and publishes it as version `<major>.<minor>.<build number>` (major and minor from `package.json`). Pushing a tag like `v2.1.0` publishes that exact version. Set up once:

1. Create a **public** repository for the releases, `Meeketank/MeeBI-desktop` (or set the repository variable `DESKTOP_RELEASE_REPO` to another `owner/name`). It must be public because installed apps read it without any token; the source code stays private.
2. Create a fine-grained GitHub token with *Contents: Read and write* on that repository and save it in this repository as the Actions secret `RELEASES_TOKEN`.

Without the secret the workflow still builds the installer and attaches it to the run (Actions tab → the run → Artifacts), but nothing is published and installed apps are not updated.

### Building locally

```bash
npm run app         # build and run the desktop app
npm run dist:win    # Windows installer + portable .exe + zip  → release/
npm run dist:mac    # macOS .dmg (run on a Mac)
npm run dist:linux  # Linux AppImage
```

`npm run dist:win:zip` builds a ready-to-run zip (unzip, then run `MeeBI.exe`) and also works on Linux/macOS; the installer and portable `.exe` need Windows (or Wine).

## How it fits together

| View | What it's for | Like |
|---|---|---|
| **Sheets** | Cells, formulas, formatting, sorting, filtering | Excel |
| **Data** | Tables, column types, clean-up, relationships, measures | Power BI model view / Power Query |
| **Pivots** | Summaries with subtotals, grand totals, % of total | Excel PivotTables |
| **Reports** | Drag-and-resize dashboards with cross-filtering | Power BI reports |

The key idea: a **table** is a named range on a sheet (select data → `Ctrl+T`, or let MeeBI detect it on import). Edit a cell and every formula, pivot and report visual built on that table updates immediately.

### Sheets
- **475 of Excel's 480 worksheet functions** (checked by an automated test against Excel's function list), including `XLOOKUP`, `SUMIFS`, `FILTER`, `UNIQUE`, `SORT`, `SEQUENCE`, `LET`, **`LAMBDA`** (named in the Name Manager, bound with `LET`, or called directly) with `MAP`, `REDUCE`, `SCAN`, `BYROW`, `BYCOL`, `MAKEARRAY`, array reshaping (`TOCOL`, `WRAPROWS`…), matrix algebra (`MMULT`, `MINVERSE`, `MDETERM`), statistics, engineering, and financial functions down to bond pricing (`PRICE`, `YIELD`, `DURATION`) — verified against the examples in Microsoft's documentation.
- Dynamic arrays that spill, cross-sheet references, structured references (`Sales[Revenue]`, `[@Units]`), absolute/relative references (`F4` toggles `$`), circular-reference detection, incremental recalculation.
- Formula autocomplete with signature hints, point-and-click references (even across sheets), coloured reference highlighting, Insert Function dialog, trace precedents/dependents.
- Formatting: fonts, colours, borders, alignment, wrap, merge, Excel number formats (incl. Indian `#,##,##0`), cell styles, format painter, conditional formatting (rules, colour scales, data bars).
- Sort (multi-level), AutoFilter (by values or condition), freeze panes, hide rows/columns, resize/auto-fit, fill handle with series detection (numbers, dates, `Item 1`, months, weekdays), copy/paste with Excel and other apps, paste special, find & replace, go to, remove duplicates, text to columns, goal seek, row/column insert/delete that rewrites references.
- Data validation (dropdown lists, number/date/length rules, custom formulas; reject or warn), cell notes, hyperlinks (`HYPERLINK()` or Ctrl+K), named ranges (Name Manager), sheet protection with unlocked cells.
- **Charts on sheets** (Insert → Chart, `Alt+F1`, or `F11` for a chart sheet): column, bar, stacked, line, area, column+line, pie, doughnut and scatter charts that float over the cells, follow the data as it changes, and can be moved, resized, retitled, switched row/column, given data labels and trendlines. They are exported to `.xlsx` as pictures.
- **Chart a column in one click**: select a whole column of categories (or just its header) and insert a chart — MeeBI groups identical values and charts the **count** of each ("Count of Broad Category"), sorted, with long tails grouped into "Other". The *Summarize by* box on the chart switches to Sum, Average, Min, Max or Distinct count of any numeric column; the Edit dialog has the same choices.
- **Auto-format** (Home › Styles, and automatically when a file is opened): removes empty rows and columns above and left of the data, finds and styles the header row, freezes it, picks date, currency, percent and thousands formats per column and fits column widths.
- Number formats are shown by name ("Accounting (0 decimals)", "Percent (2 decimals)", "Time (h:mm:ss AM/PM)") instead of raw codes; the Data view detects a column's format from the most common format in the column.
- **Flash Fill** (`Ctrl+E`): type one or two examples next to your data and MeeBI learns the pattern (split names, reformat, combine columns).
- `Ctrl+Enter` fills the selection, `F4` repeats the last action, `F9` recalculates, and most of Excel's `Ctrl+Shift` number-format and selection shortcuts work.
- Undo/redo for every change; status bar with sum/average/count of the selection.

### Macros
Excel's VBA can't run in a browser, so MeeBI macros are written in JavaScript against an Excel-like API (`sheet.setValue("A1", 10)`, `sheet.getValues("A1:C10")`, `sheet.sort(...)`, `workbook.measure("Total Revenue")`…). **Developer → Record macro** writes the code for you as you work; macros can be given keyboard shortcuts, and a whole macro run is a single undo step. Macros in opened files are disabled until you allow them.

### Data model
- **Get data from the web** (Data › From web, or the start screen): paste a link to a CSV/JSON file, a Google Sheet, a GitHub or Dropbox file or a JSON API. Share links are converted automatically, nested JSON is flattened into columns, and the table can refresh itself every 5/15/60 minutes or daily — replaying its saved clean-up steps, so dashboards stay live.
- Column profiling (type, distinct, blanks, range) and one-click clean-up: trim, change case, fill down, replace, convert text to numbers/dates.
- Calculated columns (`=[@Units]*[@Price]`).
- Relationships (many → one) with auto-detection and a diagram. Filters on a dimension table flow to the fact table, so you can chart Sales by `Customers[Region]` without VLOOKUP.
- **Measures** with a DAX-style formula language: `SUM(Sales[Revenue])`, `[Total Revenue] / [Orders]`, `CALCULATE([Total Revenue], Customers[Region] = "North")`, `DIVIDE([Revenue], CALCULATE([Revenue], ALL(Customers)))`, `SUMX(Sales, Sales[Units] * RELATED(Products[Price]))`, `COUNTROWS`, `DISTINCTCOUNT`, `SELECTEDVALUE`, `HASONEVALUE`.
- Time intelligence: `TOTALYTD/QTD/MTD`, `DATESYTD/QTD/MTD`, `SAMEPERIODLASTYEAR`, `DATEADD`, `PARALLELPERIOD`, `PREVIOUSMONTH/QUARTER/YEAR`, `NEXTMONTH/YEAR`.
- **Transform data** (Power Query-style): group by, unpivot, merge (left/inner/full/anti joins) and append tables into a new table, with a live preview.

### Pivots
Rows, columns, values (column aggregations or measures), filters, date grouping (year/quarter/month…), subtotals, grand totals, "% of grand/row/column total", collapse groups, copy the result to a new sheet, and **Pivot chart** (an interactive, cross-filtering chart of the pivot).

### Printing (Page Layout tab)
Margins, orientation, paper size (A4, Letter, Legal, A3), print area, repeating header rows, fit all columns on one page, gridlines and row/column headings. `Ctrl+P` opens a print preview; printing produces the whole print area — every row, with formatting, table styles, conditional formats and the sheet's charts — and "Save as PDF" works from the same dialog.

### Reports
Cards, multi-row cards, bar/column (clustered, stacked, 100%), line, area, column+line, pie, donut, **treemap**, scatter, waterfall, funnel, gauge, table, matrix, slicers (list/buttons/dropdown/**between** — a range slider for numbers and dates) and text boxes. Click any bar, slice or row to cross-filter the page; page and visual filters; top N; sorting; data labels; "show as table"; export visual data to CSV; multiple pages; full-screen presentation mode (Esc to leave); print/save as PDF; **Auto-generate** offers a gallery of complete dashboards to choose from (see below); **Arrange** re-packs a page so the visuals fill the whole canvas with no gaps; date drill-down (year → quarter → month → day); trend lines and forecasts on line/column charts; cards compared with a target or prior value (▲/▼ %); colour-scaled tables.

### Automation — less work, fewer clicks
- **Autopilot** (start screen → *Autopilot a file*, or after any import): cleans the data, builds the best dashboards and shows what stands out — one click from raw file to finished report.
- **Recommended dashboards** (*Auto-build dashboards* in the top bar): MeeBI studies your tables, relationships and measures and designs complete dashboards — Executive overview, Trends & growth (it creates last-year, YoY % and YTD measures for you), Breakdown & mix, Top performers, a KPI scorecard, a deep-dive per key dimension (e.g. *Region deep-dive*), a data explorer and an overview of every other table — each shown as a live preview with the questions it answers, filterable by Summaries / Trends / Breakdowns / Details. Or **describe the dashboard you want** ("revenue trend, top 5 customers, sales by region as a pie, with filters and a summary") and MeeBI builds it. Every layout is packed edge to edge: a filter bar, a row of KPI cards, a full-width trend, then evenly paired charts — no blank spaces.
- **Insights**: trends, the latest month vs last month and last year, spikes and dips, top contributors, 80/20 concentration, fastest growing and declining segments, customers or products that stopped, linked measures — written in plain English, each with a chart you can add to a report. Months still in progress are detected and not mistaken for a collapse.
- **Smart narrative** visual: a written summary on a dashboard that rewrites itself as you click slicers and bars.
- **Data Doctor**: finds extra spaces, numbers or dates stored as text, the same value spelled differently, duplicate and empty rows, gaps in grouped columns — and fixes them in one click. It runs quietly after every import.
- **Recorded steps + refresh**: every clean-up step and calculated column is recorded per table (*Applied steps* in the Data view). *Refresh from file* loads next month's file into the table and replays the steps automatically — new spelling variants are unified too — so reports update with zero rework.
- **Data alerts**: "Total Revenue drops below 1,000,000" — the bell in the top bar lights up the moment a rule triggers.
- **Menus behave**: every menu and flyout closes when you click or tap elsewhere, scroll, press Esc, or switch windows.
- **Command palette** (`Ctrl+Shift+P` or *Search or ask…*): go anywhere, run any action, insert a function (`=xlookup`), run a macro, or type a question to get a chart.

### Beyond Excel and Power BI
- **Ask your data**: type "top 5 customers by revenue in 2025" or "units by month as a line" and get a chart you can add to a report — works offline, no AI service needed.
- **Explain formula**: breaks any formula into parts, shows each part's value, and points at the exact sub-expression that causes an error, with a fix.
- **Version history**: automatic snapshots every 10 minutes plus named versions; restore any of them (and undo the restore).
- Works on phones and tablets: bottom navigation, drawers for side panels, tap to select, double-tap to edit, long-press for the menu, drag the round handle to extend a selection.

## Files

| Format | Open | Save/export |
|---|---|---|
| `.xlsx` / `.xlsm` / `.xls` / `.ods` | ✅ values, formulas, number formats, fonts, fills, borders, alignment, merges, column widths, frozen panes, Excel tables, comments/notes, hyperlinks, data validation, named ranges | ✅ `.xlsx` with formulas, cached values, styles, notes, hyperlinks, data validation, named ranges and charts (as pictures); structured references are converted to A1 references |
| `.csv` / `.tsv` / `.txt` | ✅ delimiter, date order (day/month) and number formats detected | ✅ current sheet |
| `.meebi` | ✅ | ✅ full workbook: sheets, tables, relationships, measures, pivots, reports |
| `.tank` (previous MeeBI version) | ✅ data is imported; old dashboards need to be rebuilt as reports | — |

Drag and drop a file anywhere in the window to open it (or, when a workbook is open, to add its sheets).

## Keyboard

`Ctrl+C/X/V` copy/cut/paste · `Ctrl+Z/Y` undo/redo · `F2` edit · `F4` toggle `$` · `Ctrl+Arrow` jump · `Ctrl+Shift+L` filter · `Ctrl+T` table · `Ctrl+1` format cells · `Ctrl+F/H` find/replace · `Ctrl+D/R` fill down/right · `Alt+=` AutoSum · `Ctrl+;` today · `` Ctrl+` `` show formulas · `Ctrl+E` flash fill · `Ctrl+K` link · `Shift+F2` note · `Alt+↓` validation list · `F4` repeat · `F9` recalc · `Ctrl+[`/`]` trace · `Ctrl+S` save. Full list: **File → Keyboard shortcuts**.

## Project layout

```
src/
  engine/          pure TypeScript, no React — unit tested
    formula/       tokenizer + parser, evaluator, function library, help text
    calc.ts        dependency graph, incremental recalculation, spills, cycles
    workbook.ts    immutable workbook operations (edit, insert/delete, sort, tables)
    model.ts       data model: datasets, relationships, filter contexts, measures
    query.ts       grouped queries for visuals, pivot engine
    format.ts      Excel number formats
  io/              xlsx/csv import & export, IndexedDB autosave, .meebi files, sample data
  store/           zustand app store (undo/redo, autosave) and UI state
  ui/              grid, ribbon, dialogs, data model, pivots, reports, shell
```

## Known limitations

- Excel's own charts, pivot tables, images and VBA inside `.xlsx` files are not imported (cell data, formulas, formatting, notes, links, validation and names are). VBA cannot run in a browser; rewrite macros with the JavaScript macro API.
- Sheet charts are exported to Excel as pictures, not as editable Excel charts.
- Measures support the common DAX patterns above, not the full DAX language.
- Not implemented: `BAHTTEXT` and the odd-first/last-period bond functions (`ODDFPRICE`, `ODDFYIELD`, `ODDLPRICE`, `ODDLYIELD`).
- Very large sheets (hundreds of thousands of formula cells) work but recalculation becomes noticeably slower.

---

Developed by [Meeket Tank](https://linkedin.com/in/meeketank).
