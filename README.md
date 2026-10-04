<div align="center">

<img src="./build/icon.png" width="128" height="128" alt="MeeBI Logo" />

# MeeBI

### **The All-In-One Offline Analytics Powerhouse**
*Spreadsheets • Relational Data Models • DAX Measures • Pivot Tables • Interactive BI Dashboards*

[![Platform](https://img.shields.io/badge/Platform-Windows%20Desktop%20%7C%20Web-0078D4?style=for-the-badge&logo=windows&logoColor=white)](https://github.com/Meeketank/MeeBI)
[![TypeScript](https://img.shields.io/badge/TypeScript-5.2-3178C6?style=for-the-badge&logo=typescript&logoColor=white)](https://www.typescriptlang.org/)
[![Offline First](https://img.shields.io/badge/Privacy-100%25%20Offline-success?style=for-the-badge&logo=lock&logoColor=white)](https://github.com/Meeketank/MeeBI)
[![License](https://img.shields.io/badge/License-Proprietary-blue?style=for-the-badge)](https://github.com/Meeketank/MeeBI)

<br/>

**MeeBI unites the full calculation power of Microsoft Excel with the relational intelligence and interactive reporting of Microsoft Power BI — inside a single, blazing-fast, 100% private, native Windows desktop application.**

[Download Installer](#-desktop-application) • [Key Features](#-core-architectural-pillars) • [Excel vs Power BI vs MeeBI](#-why-meebi-the-unified-matrix) • [Quick Start](#-quick-start) • [Shortcuts](#-power-user-shortcuts)

---

</div>

## 🌟 Overview

Modern business intelligence is broken across two disconnected worlds:
1. **Spreadsheets (Excel)**: Unmatched for rapid cell-level formulas, exploratory models, and ad-hoc financial schedules — but crippled when handling multi-table schemas, complex relationships, or interactive dashboards.
2. **Business Intelligence (Power BI / Tableau)**: Powerful for data modeling, DAX measures, and visual dashboards — but rigid, heavy, cloud-reliant, and incapable of flexible cell-level manual calculation.

**MeeBI bridges this gap.** 
A table in MeeBI is simultaneously a dynamic cell grid and a modeled database entity. Edit a cell on a sheet, and every linked formula, relational model, DAX measure, pivot summary, and dashboard visual across your entire workbook updates instantly in real time — with **zero cloud dependencies, zero telemetry, and 100% local privacy**.

---

## ⚡ Why MeeBI? The Unified Matrix

| Capability / Workflow | Microsoft Excel 365 | Microsoft Power BI | MeeBI Desktop 2.0 |
| :--- | :---: | :---: | :---: |
| **Native Cell-Level Formulas** | ✅ Full Grid | ❌ Read-only Data | **✅ 475+ Functions & Dynamic Arrays** |
| **Relational Data Modeling** | ⚠️ Power Pivot (Complex) | ✅ Dedicated Model View | **✅ Visual Star/Snowflake Diagram** |
| **DAX Measures & Context Transitions** | ⚠️ Limited in Grid | ✅ Full DAX | **✅ Integrated DAX Measure Engine** |
| **Cross-Filtering Interactive Dashboards** | ❌ Static Charts | ✅ Rich Visual Canvas | **✅ 16+ Interactive Visual Types** |
| **Offline Privacy & Security** | ⚠️ Cloud Sync Pushed | ⚠️ Requires Cloud Service | **✅ 100% Offline / Local Execution** |
| **Unified Data Loop** | ❌ Separate Tools | ❌ Separate Tools | **✅ Edit Grid ➔ Model ➔ BI Visuals Live** |
| **Offline Natural Language Query** | ❌ Cloud Copilot | ❌ Cloud Q&A | **✅ Built-in "Ask Your Data" (No API key)** |
| **Flash Fill & Auto-Clean** | ✅ Excel Flash Fill | ⚠️ Power Query M Code | **✅ One-Click Flash Fill & Data Doctor** |
| **Lightweight Desktop App** | ❌ Heavy Office Suite | ❌ Heavy Windows Installer | **✅ Small native installer, opens in about a second** |

---

## 🏛️ Core Architectural Pillars

### 1. 📊 Next-Gen Spreadsheet Engine
* **475 of Excel's 480 Worksheet Functions**: Validated against Microsoft specifications, including:
  * *Modern Lookups & Arrays*: `XLOOKUP`, `XMATCH`, `FILTER`, `UNIQUE`, `SORT`, `SORTBY`, `SEQUENCE`, `CHOOSEROWS`, `CHOOSECOLS`.
  * *First-Class Lambdas*: `LAMBDA`, `LET`, `MAP`, `REDUCE`, `SCAN`, `BYROW`, `BYCOL`, `MAKEARRAY`.
  * *Array Reshaping & Matrix Algebra*: `TOCOL`, `TOROW`, `WRAPROWS`, `WRAPCOLS`, `MMULT`, `MINVERSE`, `MDETERM`.
  * *Financial & Bond Pricing*: Full suite including `XIRR`, `XNPV`, `PMT`, `PRICE`, `YIELD`, `DURATION`.
* **Dynamic Spill Engine**: Formula spills automatically expand and contract with automated collision detection (`#SPILL!`).
* **Intelligent Auto-Fit & Layout**:
  * Double-clicking column borders auto-fits column widths to the maximum data length with safety padding.
  * Preserves Excel standard minimum character widths (64px) and provides generous clearance for table header filter dropdown triggers.
* **Smart Flash Fill (`Ctrl+E`)**: Automatic regex-free pattern recognition that splits names, reformats codes, and merges text without complex formulas.
* **Auto-Formatting & Hygiene**: Automatically cleans empty headers, formats currencies/percentages by inspection, and freezes freeze-panes.

### 2. 🧩 Relational Data Model & Power Query Pipeline
* **Visual Star & Snowflake Schemas**: Define many-to-one and one-to-one relationships across disparate tables. Filters automatically propagate from dimension tables to fact tables without writing fragile `VLOOKUP` chains.
* **Reproducible Applied Steps**: Clean, trim, change case, unpivot, group, merge (Left/Inner/Full/Anti), and append data.
* **Data Doctor**: Scans datasets for inconsistent spelling, rogue whitespace, numbers masked as text, and orphan keys with one-click automated healing.
* **Scheduled Web & API Connectors**: Connect to Google Sheets, CSV/JSON URLs, GitHub data, or REST endpoints with configurable background polling (every 5m, 15m, 60m, or daily).

### 3. 📐 Analytical Measures & DAX Engine
Write high-performance aggregations and context-aware business metrics:
```dax
Total Revenue = SUM(Sales[Revenue])
Margin % = DIVIDE([Total Revenue] - [Total Cost], [Total Revenue], 0)
North Region Sales = CALCULATE([Total Revenue], Customers[Region] = "North")
YoY Sales Growth = DIVIDE([Total Revenue] - [Sales Last Year], [Sales Last Year])
YTD Revenue = TOTALYTD([Total Revenue], Calendar[Date])
```
* **Supported Context Modifiers**: `CALCULATE`, `ALL`, `ALLEXCEPT`, `RELATED`, `SUMX`, `AVERAGEX`, `COUNTROWS`, `DISTINCTCOUNT`, `SELECTEDVALUE`, `HASONEVALUE`.
* **Time Intelligence Suite**: `TOTALYTD`, `TOTALQTD`, `TOTALMTD`, `SAMEPERIODLASTYEAR`, `DATEADD`, `PARALLELPERIOD`, `PREVIOUSMONTH`, `NEXTMONTH`.

### 4. 📈 Interactive Business Intelligence & Storytelling
* **16+ Native Visual Types**: KPI Cards, Multi-Row Cards, Clustered/Stacked Columns, Lines, Smooth Areas, Donut/Pie, Waterfall, Funnel, Treemap, Scatter, Matrix, and Slicers.
* **Bi-Directional Cross-Filtering**: Click any bar segment, donut slice, or table row to cross-filter all other visuals on the canvas instantaneously.
* **Dynamic Slicers**: Multi-select buttons, dropdown lists, and interactive dual-thumb range sliders for numeric and timeline filtering.
* **Smart Narrative**: Automatically writes natural-language summaries that re-synthesize in real time as dashboard filters are toggled.
* **"Ask Your Data" (Local NLQ)**: Type queries such as *"top 5 products by revenue in 2025"* to generate visuals instantly without sending data to third-party AI APIs.

### 5. 🖥️ Native Windows Desktop Application
* **A real Windows program**: MeeBI.exe is a native app built with [Tauri](https://tauri.app) (Rust). The interface is compiled into the exe and drawn by WebView2, the engine built into Windows 10 and 11. No local server, no localhost port, no browser window, nothing downloaded while you work.
* **Small and fast**: the installer is a few megabytes and the app starts in about a second, because it uses the WebView2 already in Windows instead of shipping its own copy of Chrome.
* **File types**: double-click a `.meebi` workbook to open it in MeeBI. `.xlsx`, `.xls`, `.xlsm`, `.ods`, `.csv` and `.tsv` get MeeBI in their *Open with* menu without taking over Excel as the default.
* **Taskbar jump list**: right-click MeeBI on the taskbar for recent files, *New workbook*, *Open a file…* and *Open sample workbook*.
* **One window**: opening another file sends it to the MeeBI window already running.
* **Native Save As** for workbooks and every export, and work is saved before the window closes.
* **Silent updates**: new versions download in the background and install when you close MeeBI. A small *Restart now* option appears for anyone who wants the update straight away. Updates are signed, so the app only accepts builds made by MeeBI's own release workflow.
* **Built to last**: every npm and Rust dependency and the Rust compiler are pinned to exact versions with committed lockfiles, all fonts and assets are bundled, and nothing in the app expires or needs a server to keep working. WebView2 is kept up to date by Windows itself.

---

## 📁 File Format Compatibility

| Extension | Open / Import | Save / Export | Details |
| :--- | :---: | :---: | :--- |
| **`.meebi`** | ✅ Full | ✅ Full | Native binary bundle preserving sheets, tables, relationships, DAX measures, pivots, and report canvases. |
| **`.xlsx` / `.xlsm`** | ✅ Full | ✅ Full | Imports formulas, styles, merges, data validation, named ranges, and frozen panes. Exports sheets with live formulas and charts. |
| **`.csv` / `.tsv`** | ✅ Full | ✅ Full | Auto-detects delimiters, date formats (DMY vs MDY), and numeric conventions. |
| **`.ods`** | ✅ Full | ⚠️ (via XLSX) | OpenDocument spreadsheet format parsing. |

---

## 🚀 Quick Start

### Option 1: Native Windows Desktop App (Recommended)
1. Download **`MeeBI-Setup.exe`** from the [latest release](https://github.com/Meeketank/MeeBI-desktop/releases/latest).
2. Run it and choose *Only for me* (no admin rights needed) or *Anyone who uses this computer*. It adds Start menu and desktop shortcuts.
3. The installer isn't code-signed yet, so the first time Windows SmartScreen shows *More info → Run anyway*.

From then on MeeBI updates itself.

### Option 2: Development & Source Build
Requires [Node.js](https://nodejs.org/) 20 and, for the desktop app, [Rust](https://rustup.rs) (the exact version is picked up from `src-tauri/rust-toolchain.toml`):

```bash
git clone https://github.com/Meeketank/MeeBI.git
cd MeeBI
npm ci              # exact versions from package-lock.json

npm run app         # the desktop app, with live reload while you edit
npm run dev         # or the web version in a browser
```

### Packaging the Windows installer
```bash
npm run dist:win    # → src-tauri/target/release/bundle/nsis/MeeBI_<version>_x64-setup.exe
```

### Releases and updates
`build/desktop-workflow.yml` builds and publishes a new version on every merge to `main` (`<major>.<minor>.<build number>`), or the exact version of a `v*` tag. It needs to be copied to `.github/workflows/desktop.yml`, and needs these in this repository (*Settings → Secrets and variables → Actions*):

* An update signing key pair, made once on your own computer with `npx @tauri-apps/cli@2.12.1 signer generate --ci -p "" -w meebi-updater.key`. Save the contents of `meebi-updater.key` as the secret `TAURI_SIGNING_PRIVATE_KEY` and the contents of `meebi-updater.key.pub` as the variable `TAURI_UPDATER_PUBKEY`. Installed apps reject any update not signed with this key. Keep the key file safe: without it, installed copies can't be updated.
* The secret `RELEASES_TOKEN`: a fine-grained GitHub token with *Contents: Read and write* on the release repository.

The release repository (`Meeketank/MeeBI-desktop`, or the repository variable `DESKTOP_RELEASE_REPO`) must be **public** with at least one commit, because installed apps read it without any token. The source code stays private.

### Adding native features
Engines compiled to WebAssembly (DuckDB-WASM, Pyodide) are bundled with the page and work offline in the desktop app as they are. Features that need native code, such as database drivers, are added as commands in `src-tauri/src/native.rs` and called from the page with `desktop()?.invoke(...)` (`src/desktop.ts`).

---

## 🏗️ Project Architecture

```
MeeBI/
├── src-tauri/              # Native Windows app (Rust, Tauri)
│   ├── src/lib.rs          # Window, single instance, file opening, closing safely
│   ├── src/files.rs        # Native Open / Save As
│   ├── src/updates.rs      # Silent signed updates
│   ├── src/windows_shell.rs# Taskbar jump list, recent files, WebView2 settings
│   ├── src/native.rs       # Place for native commands (database drivers and the like)
│   ├── windows/hooks.nsh   # Installer: "Open with" for spreadsheets
│   ├── icons/              # App icon in every size
│   └── tauri.conf.json     # App, installer and updater settings
├── src/
│   ├── engine/             # Pure TypeScript calculation engine (Zero DOM dependency)
│   │   ├── formula/        # Lexer, AST parser, and 475+ function implementations
│   │   ├── calc.ts         # Dependency DAG, topological sort, circular detection, spill engine
│   │   ├── workbook.ts     # Immutable workbook mutations, table definitions, clipboard
│   │   ├── model.ts        # Relational schema engine, relationships, DAX measures
│   │   ├── query.ts        # High-performance pivot aggregation & visual cross-filter query engine
│   │   └── format.ts       # Excel-compatible number formatting & date parsers
│   ├── io/                 # XLSX, CSV, ODS, and .meebi binary serialisation
│   ├── store/              # Zustand multi-state store with full undo/redo stack
│   └── ui/                 # Modern UI components
│       ├── grid/           # Virtualized high-speed cell grid & autofit algorithms
│       ├── ribbon/         # Excel-style modern ribbon interface
│       ├── model/          # Visual ERD diagram canvas for data relationships
│       ├── pivot/          # Pivot builder with row/column/value aggregation
│       └── report/         # Drag-and-drop dashboard canvas & Chart.js visualizations
└── build/                  # Icon source and the desktop release workflow
```

---

## 🔒 Privacy & Security

* **100% Client-Side**: All formula calculation, relational data modeling, query execution, and rendering happens purely in client memory.
* **Zero External Telemetry**: MeeBI does not send workbook data, column names, or financial numbers over the internet.
* **Offline Natural Language**: The *Ask Your Data* engine uses local keyword parsing and AST schema mapping, requiring zero API tokens or cloud connections.

---

<div align="center">

**Developed with ❤️ by [Meeket Tank](https://github.com/Meeketank)**  
*For support, feature requests, or inquiries, please open an issue or connect on [LinkedIn](https://linkedin.com/in/meeketank).*

</div>
