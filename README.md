<div align="center">

<img src="./build/icon.png" width="140" height="140" alt="MeeBI Logo" />

# MeeBI 2.0
### **The Unified Offline Analytics Super-App**
*Spreadsheets • Relational Models • DAX Measures • Interactive BI • DuckDB WASM • Encrypted Formulas*

[![Platform](https://img.shields.io/badge/Platform-Windows%20Desktop%20%7C%20Web-0078D4?style=for-the-badge&logo=windows&logoColor=white)](https://github.com/Meeketank/MeeBI)
[![TypeScript](https://img.shields.io/badge/TypeScript-5.2-3178C6?style=for-the-badge&logo=typescript&logoColor=white)](https://www.typescriptlang.org/)
[![DuckDB](https://img.shields.io/badge/DuckDB-WASM%20Engine-FFF000?style=for-the-badge&logo=duckdb&logoColor=black)](https://duckdb.org/)
[![Privacy](https://img.shields.io/badge/Privacy-100%25%20Offline%20Local-22c55e?style=for-the-badge&logo=shield&logoColor=white)](https://github.com/Meeketank/MeeBI)
[![Formulas](https://img.shields.io/badge/.tank-Encrypted%20Formulas-7c3aed?style=for-the-badge&logo=lock&logoColor=white)](https://github.com/Meeketank/MeeBI)
[![License](https://img.shields.io/badge/License-Proprietary-blue?style=for-the-badge)](https://github.com/Meeketank/MeeBI)

<br/>

**MeeBI fuses the cell-grid calculation agility of Microsoft Excel, the relational modeling power of Microsoft Power BI, the visual elegance of Tableau, and the blazing SQL speed of DuckDB — inside a single, zero-cloud, 100% private, native application.**

[Download Desktop](#-desktop-application) • [The 5-Way Comparison](#-the-ultimate-analytics-matrix-5-way-comparison) • [Core Pillars](#-core-architectural-pillars) • [Custom Formulas & .tank](#-custom-multi-sheet-formulas--confidential-tank-containers) • [Executive Dossier](#-consolidated-executive-dossier--print-engine) • [Quick Start](#-quick-start)

---

</div>

## 🌟 The Philosophy: Why MeeBI?

Modern enterprise business intelligence is broken across fragmented tools:
* **Microsoft Excel**: Unmatched for rapid cell-level formulas, exploratory models, and ad-hoc financial schedules — but collapses under multi-table relational schemas, high row volumes, and interactive cross-filtering.
* **Google Sheets**: Convenient for online sharing, but crippled by 10-million cell hard limits, slow cloud recalculation, lack of DAX modeling, and extreme data privacy exposure.
* **Microsoft Power BI**: Superb for relational data modeling and DAX measures — but forces users into read-only grids, expensive monthly cloud subscriptions, heavy desktop installers, and mandatory cloud tenant governance.
* **Tableau**: Visually rich — but notoriously expensive ($75+/user/mo), complex for simple cell math, and detached from live spreadsheet workflows.

### **The MeeBI Synthesis**
A dataset in MeeBI is **simultaneously a living spreadsheet grid, an indexed database table, and an interactive business intelligence visual**. 
Change a number on a sheet cell, and every linked formula, relational model, DAX measure, pivot summary, and dashboard visual across your entire workbook recalculates instantly in client memory — with **zero cloud dependencies, zero telemetry, and 100% offline data sovereignty**.

---

## ⚡ The Ultimate Analytics Matrix: 5-Way Comparison

| Dimension / Capability | MeeBI 2.0 | Microsoft Power BI | Tableau Desktop | Microsoft Excel 365 | Google Sheets |
| :--- | :---: | :---: | :---: | :---: | :---: |
| **Native Cell-Grid Formulas** | **✅ 475+ Functions & Spills** | ❌ Read-only Data View | ❌ Read-only Data View | ✅ Full Worksheet Grid | ✅ Full Worksheet Grid |
| **Relational Data Modeling** | **✅ Visual Star/Snowflake ERD** | ✅ Dedicated Model Tab | ⚠️ Relationships Only | ⚠️ Power Pivot (Separate) | ❌ None |
| **DAX Measures & Context Transitions** | **✅ Native In-Memory Engine** | ✅ Native DAX Engine | ❌ LOD Expressions (Non-DAX) | ⚠️ Limited in Power Pivot | ❌ None |
| **Interactive Canvas Cross-Filtering** | **✅ 16+ Visual Types** | ✅ Rich Canvas | ✅ Rich Canvas | ❌ Static Charts | ❌ Static Charts |
| **Offline Privacy & Zero Cloud Leak** | **✅ 100% Client Memory** | ⚠️ Requires Cloud Service | ⚠️ Cloud / Server Tied | ⚠️ Cloud Sync Pushed | ❌ 100% Cloud / No Offline |
| **Local Big Data SQL Engine** | **✅ DuckDB WASM in-memory** | ❌ VertiPaq (Proprietary) | ❌ Hyper (Proprietary) | ❌ None (1M row limit) | ❌ None (Cloud query) |
| **Local Natural Language AI (NLQ)** | **✅ Offline BIRD-SQL Engine** | ⚠️ Cloud Q&A / Copilot | ⚠️ Cloud Tableau Pulse | ❌ Cloud Copilot ($30/mo) | ⚠️ Cloud Gemini |
| **Autopilot: One-Click Everything** | **✅ Clean + Charts + Pivots** | ❌ Manual Build | ❌ Manual Build | ⚠️ Excel Ideas (Cloud) | ⚠️ Explore (Basic) |
| **Custom Cross-Sheet Formulas** | **✅ `=MyROI({S1[A],R},{S2[B],R})`** | ❌ Not Supported | ❌ Not Supported | ⚠️ Fragile Cell Chains | ⚠️ Fragile Cell Chains |
| **Confidential Portable Formulas** | **✅ Encrypted `.tank` Format** | ❌ Plain Text / PBIX | ❌ XML / Plain Text | ❌ Plain Text VBA | ❌ Plain AppScript |
| **Executive Print / PDF Dossier** | **✅ Full-Bleed Landscape Batch** | ⚠️ Rigid Export / Cutoff | ⚠️ Complex Dashboard Export | ⚠️ Manual Page Setup | ⚠️ Basic Print |
| **Application Footprint & Boot** | **✅ ~5 MB Installer, ~1s Boot** | ❌ ~800 MB, Heavy Boot | ❌ ~1.2 GB, Heavy Boot | ❌ Heavy Office Suite | ⚠️ Browser-tied |
| **Licensing & Cloud Subscription** | **✅ Free / Private / Local** | ❌ $10–$20 / user / mo | ❌ $75 / user / mo | ❌ Microsoft 365 Sub | ❌ Google Workspace |

---

## 🏛️ Core Architectural Pillars

```
┌────────────────────────────────────────────────────────────────────────────────────────┐
│                                  MeeBI PLATFORM                                        │
├──────────────────┬──────────────────┬──────────────────┬───────────────────────────────┤
│ 📊 SPREADSHEETS  │ 🧩 DATA MODEL    │ 📐 DAX MEASURES  │ 📈 BI VISUALIZATIONS          │
│ • 475+ Functions │ • Visual ERD     │ • CALCULATE      │ • 16+ Interactive Visuals     │
│ • Dynamic Arrays │ • Star/Snowflake │ • TOTALYTD / MTD │ • Bi-directional Cross-filter │
│ • Flash Fill     │ • Auto-Relate    │ • Time Intel     │ • Smart Slicers & Timelines   │
│ • Spill Engine   │ • Data Doctor    │ • Calc Groups    │ • Auto-batched Paper Layout   │
├──────────────────┴──────────────────┴──────────────────┴───────────────────────────────┤
│ 🚀 LOCAL HIGH-PERFORMANCE RUNTIME                                                      │
│ • DuckDB WebAssembly: In-memory columnar SQL for millions of rows                      │
│ • Pyodide Python 3.14: In-sandbox Pandas, NumPy, Scipy, Matplotlib                     │
│ • Rust / Tauri Native Shell: WebView2 Windows executable with zero browser overhead    │
│ • Encrypted `.tank` Containers: Confidential binary formula export & portability       │
└────────────────────────────────────────────────────────────────────────────────────────┘
```

---

## 🔮 Custom Multi-Sheet Formulas & Confidential `.tank` Containers

MeeBI introduces a dedicated **Custom Cross-Sheet Formula Engine** accessible directly inside the **Data section**:

### 1. Multi-Sheet Cross-Table Syntax
Effortlessly define complex inter-sheet metrics without writing fragile `VLOOKUP` or `INDEX/MATCH` chains:
```excel
=MyROI({sheet1[Cash], R}, {sheet2[Debt], R})
```
* **Sheet / Table Independence**: Reference columns across disparate tables or within the same table.
* **Selection Flexibility**:
  * `R`: Evaluates across the entire data row (full column-to-column vectorized computation).
  * `A1:A17`: Slices calculations to explicit row ranges.
  * `A1, A7, A10`: Selects discrete cell/row indices for targeted calculations.
* **Built-in Operations**:
  * `divide / ratio`: Evaluates ratios (e.g. Cash / Debt, ROI, Profit Margin).
  * `add / sum`: Sums cross-sheet vectors.
  * `subtract`: Variance and delta calculations.
  * `multiply`: Compounding, tax, and weighted calculations.
  * `average`: Cross-sheet arithmetic means.
  * `percentage (%)` & `growth / diff (%)`: Automated rate computations.
  * `min` / `max`: Boundary evaluations.
  * `delete / clear`: Automated masking of matching rows.

### 2. Proprietary Confidential `.tank` Binary Container
To protect proprietary corporate financial models, trading strategies, and analytical algorithms when sharing across systems, MeeBI introduces the **`.tank` encrypted container**:

```
[Raw Formulas JSON] ──▶ [Rotating Key XOR + MSB Shift] ──▶ [‰TANKþý Binary Container]
                                                                     │
                                      ┌──────────────────────────────┴──────────────────────────────┐
                                      ▼                                                             ▼
                         [Opened in Notepad / Word]                                    [Imported into MeeBI]
                      "‰TANKþý§¶ÄöúøæÆ..." (Unreadable)                           "100% Decrypted & Auto-Calculated"
```

* **Zero Plain-Text Leakage**: If opened in Microsoft Word, WordPad, or Notepad, `.tank` files display exclusively high-byte unprintable binary symbols (`\x89TANK\x01\xFE\xFD...`). Zero English text, zero JSON keys, and zero formula definitions are visible.
* **Instant Portability**: Click **Import (.tank)** on any PC running MeeBI to automatically fetch, decrypt, and recalculate all custom formulas across matching tables.
* **10-Second Warning Toast**: On export, MeeBI issues a persistent 10-second security warning toast with an instant dismiss cross button, reminding analysts of container confidentiality.

---

## ⚡ Autopilot: One-Click Complete Analytics ("Do Everything")

Accessible from the Ribbon's **Do Everything** button (`Rocket` icon) or Command Palette (`Ctrl+P` ➔ *Autopilot*):

1. **Automated Data Cleaning**: Scans tables using the Data Doctor, trimming whitespace, standardizing regional text variants, converting numbers masked as text, removing blank rows, and deduplicating records.
2. **Optimal Dashboard Generation**: Recommends and constructs up to 3 interactive dashboard pages tailored to the categorical, numerical, and temporal dimensions of your data.
3. **Automated Analytical Pivot Tables**:
   * Evaluates key metrics across primary entities and buckets.
   * Generates cross-tabs, shares of row totals (`% of row`), timeline breakdowns, and leaderboard summaries.
   * Automatically commits them into the workbook's **Pivots tab**.
4. **Smart Narrative & Outlier Detection**: Synthesizes natural-language business insights that highlight top performers, variances, and correlations.

---

## 📑 Consolidated Executive Dossier & Print Engine

Generating board-ready executive reports from interactive BI dashboards has traditionally resulted in truncated charts, awkward margins, and cut-off tables. MeeBI solves this with the **Consolidated Report Dossier**:

* **Full-Bleed Patch Headers & Footers**: The top header (`MeeBI Analytics Dossier`) and bottom blue footer (`Page X`) span 100% of the page width with **zero white margin bleed** on the sides.
* **Strict Footer Pinning**: Footers are pinned strictly to the bottom of each page (`marginTop: auto`), eliminating accidental blank overflow pages.
* **Automated Landscape Visual Batching**:
  * Visuals are restructured specifically for the paper format (A4 / Letter landscape), ignoring arbitrary dashboard grid coordinates.
  * KPI metric cards are automatically grouped into clean 4-column rows (`grid-cols-4`, height ~100px).
  * Paired with up to 2 charts side-by-side (`h-[360px]`), or standalone charts (`h-[480px]` / `h-[500px]`).
* **Zero Scrollbars**: Tables and matrices render with clean row slicing and overflow suppression (`forPrint` mode), ensuring all data is visible without scrollbars.
* **Clean Page Preview**: Centered pages with authentic paper shadows and zero stray unstyled page numbers in corners.
* **Multi-Format Export**: One-click generation of print dialogs, **vector PDF**, and formatted **Microsoft Word (`.docx`)**.

---

## 📁 File Format Compatibility

| Extension | Open / Import | Save / Export | Technical Details |
| :--- | :---: | :---: | :--- |
| **`.meebi`** | ✅ Full | ✅ Full | Native binary bundle preserving sheets, tables, relationships, DAX measures, custom formulas, pivots, and report canvases. |
| **`.tank`** | ✅ Full | ✅ Full | Proprietary encrypted binary container for confidential custom cross-sheet formula export & portability. |
| **`.xlsx` / `.xlsm`** | ✅ Full | ✅ Full | Imports formulas, styles, merges, validations, named ranges, and frozen panes. Exports sheets with live formulas and charts. |
| **`.csv` / `.tsv`** | ✅ Full | ✅ Full | Auto-detects delimiters, date formats (DMY vs MDY), and numeric conventions with Rust SIMD acceleration. |
| **`.ods`** | ✅ Full | ⚠️ (via XLSX) | OpenDocument spreadsheet format parsing. |

---

## 🚀 Quick Start

### Option 1: Native Windows Desktop App (Recommended)
1. Download **`MeeBI-Setup.exe`** from the [latest release](https://github.com/Meeketank/MeeBI-desktop/releases/latest).
2. Run the installer (supports per-user installation without administrator privileges).
3. Open any `.xlsx`, `.csv`, `.meebi`, or `.tank` file instantly.

> **Code signing.** Release builds are signed automatically once a code signing certificate is added to the repository's secrets (see the top of `.github/workflows/desktop.yml`). Until then Windows SmartScreen shows "Unknown publisher" and users have to click **More info → Run anyway**.

### Option 2: Development & Source Build
Requires [Node.js](https://nodejs.org/) 20+ and [Rust](https://rustup.rs):

```bash
# Clone the repository
git clone https://github.com/Meeketank/MeeBI.git
cd MeeBI

# Install dependencies with locked versions
npm ci

# Launch local development server with Hot Module Replacement
npm run dev

# Or launch the native desktop development environment
npm run app
```

### Build Production Artifacts:
```bash
# Type check and build web production bundle
npm run build

# Package native Windows NSIS installer (.exe)
npm run dist:win
```

---

## 🏗️ Project Architecture

```
MeeBI/
├── src-tauri/              # Native Windows desktop application (Rust + Tauri)
│   ├── src/lib.rs          # Single-instance lifecycle, file associations, window handlers
│   ├── src/files.rs        # Native Save As / Open dialogs
│   ├── src/updates.rs      # Cryptographically signed silent updater
│   └── tauri.conf.json     # App manifest, bundle configurations, and security policies
├── src/
│   ├── engine/             # Headless TypeScript calculation core (Zero DOM dependency)
│   │   ├── formula/        # Lexer, AST parser, and 475+ Excel-compliant worksheet functions
│   │   ├── calc.ts         # Dependency DAG, topological sort, circular detection, dynamic spills
│   │   ├── customFormula.ts# Custom cross-sheet formula parser, evaluator & .tank binary cipher
│   │   ├── autopivot.ts    # Automated analytical pivot recommendation & cross-tab engine
│   │   ├── model.ts        # Relational schema engine, relationships, DAX measures
│   │   └── format.ts       # Excel-compatible number formatting & internationalization
│   ├── io/                 # XLSX, CSV, ODS, .tank, and .meebi binary serialisation
│   ├── store/              # Zustand state stores with immutable undo/redo history
│   └── ui/                 # High-performance interface components
│       ├── grid/           # Virtualized cell grid with auto-fit layout & print preparation
│       ├── data/           # Data modeling, table schemas, and CustomFormulaManager
│       ├── export/         # ConsolidatedReportDoc: full-bleed headers/footers & visual batching
│       ├── pivot/          # Interactive pivot table builder & aggregation matrix
│       └── report/         # Drag-and-drop dashboard canvas & bi-directional cross-filtering
└── build/                  # Icon assets and continuous deployment workflows
```

---

## 🔒 Privacy & Data Sovereignty

* **100% Client-Side Compute**: All formula calculation, relational data modeling, DuckDB SQL queries, and visual rendering execute strictly in local computer memory.
* **Zero External Telemetry**: MeeBI does not send your data, table names, financial numbers, or queries across the internet.
* **Confidential Formula Security**: Custom formulas exported via `.tank` are obfuscated using multi-round binary encryption, ensuring proprietary business logic remains confidential.

---

<div align="center">

**Developed with precision by [Meeket Tank](https://github.com/Meeketank)**  
*For inquiries, feature requests, or enterprise collaboration, connect on [LinkedIn](https://linkedin.com/in/meeketank) or open an issue.*

</div>

## Map data

State and province outlines come from [Natural Earth](https://www.naturalearthdata.com/) (public domain). City locations come from [GeoNames](https://www.geonames.org/) (CC BY 4.0), by way of the `all-the-cities` package. Both are built into the app by `scripts/build-geo.mjs`, so maps work offline.
