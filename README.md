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

Deploying: `dist/` is a static site. `vercel.json` is included — import the repo into Vercel and it builds with `npm run build`.

## How it fits together

| View | What it's for | Like |
|---|---|---|
| **Sheets** | Cells, formulas, formatting, sorting, filtering | Excel |
| **Data** | Tables, column types, clean-up, relationships, measures | Power BI model view / Power Query |
| **Pivots** | Summaries with subtotals, grand totals, % of total | Excel PivotTables |
| **Reports** | Drag-and-resize dashboards with cross-filtering | Power BI reports |

The key idea: a **table** is a named range on a sheet (select data → `Ctrl+T`, or let MeeBI detect it on import). Edit a cell and every formula, pivot and report visual built on that table updates immediately.

### Sheets
- 400+ Excel functions (native implementations of the common ones with Excel semantics, [formula.js](https://formulajs.info) for the long tail), including `XLOOKUP`, `SUMIFS`, `FILTER`, `UNIQUE`, `SORT`, `SEQUENCE`, `LET`, `TEXT`, date and financial functions.
- Dynamic arrays that spill, cross-sheet references, structured references (`Sales[Revenue]`, `[@Units]`), absolute/relative references (`F4` toggles `$`), circular-reference detection, incremental recalculation.
- Formula autocomplete with signature hints, point-and-click references (even across sheets), coloured reference highlighting, Insert Function dialog, trace precedents/dependents.
- Formatting: fonts, colours, borders, alignment, wrap, merge, Excel number formats (incl. Indian `#,##,##0`), cell styles, format painter, conditional formatting (rules, colour scales, data bars).
- Sort (multi-level), AutoFilter (by values or condition), freeze panes, hide rows/columns, resize/auto-fit, fill handle with series detection (numbers, dates, `Item 1`, months, weekdays), copy/paste with Excel and other apps, paste special, find & replace, go to, remove duplicates, text to columns, goal seek, row/column insert/delete that rewrites references.
- Undo/redo for every change; status bar with sum/average/count of the selection.

### Data model
- Column profiling (type, distinct, blanks, range) and one-click clean-up: trim, change case, fill down, replace, convert text to numbers/dates.
- Calculated columns (`=[@Units]*[@Price]`).
- Relationships (many → one) with auto-detection and a diagram. Filters on a dimension table flow to the fact table, so you can chart Sales by `Customers[Region]` without VLOOKUP.
- **Measures** with a DAX-style formula language: `SUM(Sales[Revenue])`, `[Total Revenue] / [Orders]`, `CALCULATE([Total Revenue], Customers[Region] = "North")`, `DIVIDE([Revenue], CALCULATE([Revenue], ALL(Customers)))`, `SUMX(Sales, Sales[Units] * RELATED(Products[Price]))`, `COUNTROWS`, `DISTINCTCOUNT`.

### Pivots
Rows, columns, values (column aggregations or measures), filters, date grouping (year/quarter/month…), subtotals, grand totals, "% of grand/row/column total", collapse groups, copy the result to a new sheet.

### Reports
Cards, multi-row cards, bar/column (clustered, stacked, 100%), line, area, column+line, pie, donut, scatter, waterfall, funnel, gauge, table, matrix, slicers (list/buttons/dropdown) and text boxes. Click any bar, slice or row to cross-filter the page; page and visual filters; top N; sorting; data labels; "show as table"; export visual data to CSV; multiple pages; presentation mode; print/save as PDF; one-click **Auto-generate** of a starter dashboard.

## Files

| Format | Open | Save/export |
|---|---|---|
| `.xlsx` / `.xlsm` / `.xls` / `.ods` | ✅ values, formulas, number formats, fonts, fills, borders, alignment, merges, column widths, frozen panes, Excel tables | ✅ `.xlsx` with formulas, cached values and styles (structured references are converted to A1 references) |
| `.csv` / `.tsv` / `.txt` | ✅ delimiter, date order (day/month) and number formats detected | ✅ current sheet |
| `.meebi` | ✅ | ✅ full workbook: sheets, tables, relationships, measures, pivots, reports |
| `.tank` (previous MeeBI version) | ✅ data is imported; old dashboards need to be rebuilt as reports | — |

Drag and drop a file anywhere in the window to open it (or, when a workbook is open, to add its sheets).

## Keyboard

`Ctrl+C/X/V` copy/cut/paste · `Ctrl+Z/Y` undo/redo · `F2` edit · `F4` toggle `$` · `Ctrl+Arrow` jump · `Ctrl+Shift+L` filter · `Ctrl+T` table · `Ctrl+1` format cells · `Ctrl+F/H` find/replace · `Ctrl+D/R` fill down/right · `Alt+=` AutoSum · `Ctrl+;` today · `` Ctrl+` `` show formulas · `Ctrl+S` save. Full list: **File → Keyboard shortcuts**.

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

- Excel charts, pivot tables, macros/VBA, data validation, comments and images inside `.xlsx` files are not imported (cell data, formulas and formatting are).
- Measures support the common DAX patterns above, not the full DAX language (no time-intelligence functions yet).
- Very large sheets (hundreds of thousands of formula cells) work but recalculation becomes noticeably slower.

---

Developed by [Meeket Tank](https://linkedin.com/in/meeketank).
