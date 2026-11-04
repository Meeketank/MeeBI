# Getting started with MeeBI

This is the walkthrough for someone opening MeeBI for the first time. It assumes no prior
knowledge of spreadsheets, BI tools or MeeBI itself, and it links to the deeper docs
(`docs/plugins.md`, `docs/compatibility-and-limits.md`, `docs/SECURITY.md`) where there is
more to say than belongs here.

## 1. Open or create a workbook

- **Open a file**: drag an `.xlsx`, `.csv`, `.ods`, `.meebi` or `.tank` file onto the window,
  or use **File → Open**. MeeBI reads formulas, styles, merges, validations, named ranges and
  frozen panes from Excel files.
- **Start from scratch**: **File → New** gives you a blank grid, ready for typing or pasting data.
- **Not sure where to start?** Paste or import any table with headers in the first row, then
  open **Clean & build dashboards** (the rocket icon on the Ribbon, or `Ctrl+Shift+P` → "Autopilot"). It cleans
  the data, builds a few dashboard pages, and writes a plain-English summary of what it found.
  This is the fastest way to see what MeeBI can do with your own data.

## 2. The grid: formulas, like Excel

Click any cell and type `=` to start a formula. MeeBI understands Excel's formula language,
including dynamic arrays and spills (`=SORT(A2:A10)` fills down on its own). If you know Excel,
nothing here needs relearning. If you don't:

- Type `=SUM(` and MeeBI shows the arguments it expects.
- `Ctrl+Z` / `Ctrl+Y` undo and redo every change, including a whole "Clean & build dashboards" run.
- The Ribbon's **Formulas** tab lists functions by category if you're not sure what exists.

## 3. Ask: type a question instead of building a formula

The chat panel (usually on the right, or `Ctrl+Shift+P` → "Ask") answers plain-English questions
about your open data: totals, trends, rankings, comparisons, "why did this change", and
follow-ups like "now split that by region". It also runs plain-English **commands**, not just
questions — try typing any of these:

- "total sales by region as a bar chart"
- "which customers had no orders"
- "rename the sheet Orders to Sales2024"
- "freeze the first row"
- "duplicate this sheet as Backup"
- "highlight cells in Sales above 300"

Ask always shows its working (the numbers or the macro steps it's about to run) before it does
anything irreversible, and most sheet-edit commands it offers come with a "Run in Macros"
button rather than running themselves silently.

## 4. Data modeling: more than one table

If you import several related tables (say, Orders and Customers), open **Data → Model** to see
MeeBI's automatic relationship suggestions, or draw them yourself on the visual ERD. Once
tables are linked, Ask and the Report canvas can answer questions and build charts that span
both of them ("sales by category and segment" when Category and Segment live in different
tables) without you writing a join.

## 5. DAX measures

For calculations that depend on filter context (year-to-date, percent of total, same period
last year), use **Data → Measures** to write a DAX measure, the same language Power BI uses.
MeeBI's engine runs these natively in memory — no server round-trip.

## 6. Reports: drag-and-drop dashboards

Open the **Report** tab and drag a field onto a blank area of the canvas; MeeBI picks a
sensible chart type on its own. Drag a field onto an existing chart to add it to the right well
(a category, a series, a value). Use **Show me** / **Auto-generate** and describe what you
want in a sentence ("trend of revenue by month, with a card for the total") to have MeeBI build
the whole page from that description.

## 7. MeeLabs: free add-in models

**MeeLabs** (the flask icon, or `Ctrl+Shift+P` → the model's name) is a library of 50+ models
that other tools either lack or sell as separate add-ons, grouped into three families:

- **MeeQuant Lab** — operations research and management science: linear programming and the
  simplex method shown step by step, aggregate production planning, MRP with lot sizing,
  inventory models (EOQ, Wagner-Whitin and more), goal programming, process layout, time
  study, break-even, ABC analysis, NPV/IRR/payback, and more.
- **MeeStats Pack** — statistical tests: t-tests and z-tests, ANOVA (one-way and two-way),
  regression, chi-square, correlation, Mann-Whitney, Wilcoxon, Kruskal-Wallis, logistic
  regression, Tukey's HSD, Levene's test, power and sample size, PCA, and more.
- **MeeKit** — everyday helpers: a fuzzy duplicate finder, QR/barcode generation, mail merge.

Each model takes plain inputs (paste a column of numbers, type a rate), explains its result in
words, and shows the working, not just the answer.

## 8. Plug-ins: add your own functions, models or visuals

If a function, model or chart you need isn't built in, you (or anyone you trust) can write a
plug-in: one JavaScript file that adds worksheet functions, MeeLabs models or report visuals.
Install one from **MeeLabs → Plug-ins**, where a **Gallery** section also offers a few
ready-made ones (a finance toolkit with CAGR and Altman Z-Score, a process-capability model,
and a project-management toolkit with cost/schedule performance and estimate at completion)
you can install with one click. See [docs/plugins.md](plugins.md) for the format if you
want to write your own — MeeBI asks for confirmation before installing any plug-in, and a
plug-in's report visuals run in a sandboxed frame that can't run scripts.

## 9. Automating repeat work: Macros

Anything you do by hand — filter, sort, format, build a sheet — can be recorded or written as a
**Macro** (Ribbon → Macros, or the English commands Ask offers to run for you) and replayed
later with one click or a keyboard shortcut.

## 10. Keeping work private

Everything above runs on your own machine: no workbook, formula, or question you type is sent
anywhere. If you need to share a file or a set of custom formulas without exposing them, save
with a password (`.meebi` or `.tank`); see [docs/SECURITY.md](SECURITY.md) for exactly what
that protects and what it doesn't.

## Where to go next

- **Feature-by-feature detail**: the main [README](../README.md) has the full comparison
  against Excel, Power BI, Tableau and Google Sheets, and the whole architecture.
- **File format support and limits**: [docs/compatibility-and-limits.md](compatibility-and-limits.md).
- **Writing a plug-in**: [docs/plugins.md](plugins.md).
- **Stuck on something specific?** Open the in-app Help Centre (`Ctrl+Shift+P` → "Help") — it searches
  the same things this guide covers, plus every function and MeeLabs model by name.
