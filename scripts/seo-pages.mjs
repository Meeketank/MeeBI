// Builds the plain HTML pages that search engines read: a features hub at /features and one
// page per topic at /features/<slug>, plus sitemap.xml. They are static files with real text,
// headings, links and structured data, so a crawler does not need to run the app's JavaScript.
//
// Run `npm run seo` after changing the pages below. A test checks the files in public/ match.

import { writeFileSync, mkdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

export const SITE = 'https://meebi.meeket.in';
export const LASTMOD = '2026-11-04';
const OG_IMAGE = `${SITE}/og-image.png`;

/** Each topic page. Text describes what the app does today; keep it accurate. */
export const PAGES = [
  {
    slug: 'ask-your-data',
    nav: 'Ask your data in English',
    title: 'Ask your data in plain English | AI data analysis | MeeBI',
    description: 'Type a question about any spreadsheet or CSV in plain English and MeeBI answers in words, with the chart, pivot or table behind it. Free, private and offline.',
    h1: 'Ask your data questions in plain English',
    lead: 'Open a spreadsheet or CSV, type a question the way you would ask a colleague, and MeeBI works out which columns you mean, does the maths and explains the answer. No formulas, no query language, and your data stays on your device.',
    sections: [
      ['Questions you can ask', [
        'Which region lost the most money last year?',
        'Who are the top 10 customers by sales, and what share of revenue do they bring?',
        'How many orders were returned in each category?',
        'Show sales by month as a line chart.',
        'Is discount related to profit?',
      ], 'list'],
      ['Answers you can check', 'Every answer shows the numbers it used: the columns it picked, the filter it applied and the table or chart that backs it up. When a question could mean two things, MeeBI asks which column or date you meant instead of guessing.'],
      ['Works on any dataset', 'Sales, HR, finance, healthcare or survey data: MeeBI reads the column names and values to understand what each column holds, so you do not have to set up a model first.'],
      ['Private by design', 'The language engine runs inside the app. Questions and data are not sent to a cloud AI service, and it keeps working with no internet connection.'],
    ],
    faq: [
      ['Do I need to know formulas or SQL to ask questions?', 'No. Type the question in everyday English. MeeBI turns it into the calculation for you and shows the result.'],
      ['Is my data sent to an AI service?', 'No. MeeBI answers questions on your own device and does not upload your sheet data.'],
    ],
  },
  {
    slug: 'free-spreadsheet',
    nav: 'Free spreadsheet app',
    title: 'Free spreadsheet app with Excel formulas | MeeBI',
    description: 'A free spreadsheet with hundreds of Excel functions, XLOOKUP, dynamic arrays, pivots and .xlsx import and export. Runs offline in your browser.',
    h1: 'A free spreadsheet that speaks Excel',
    lead: 'MeeBI is a full spreadsheet: write formulas, format cells, build pivots and charts, and open or save Excel files. It is free, runs in your browser or as an installed web app, and keeps working offline.',
    sections: [
      ['Formulas you already know', 'Hundreds of Excel functions including XLOOKUP, FILTER, SORT, UNIQUE, GROUPBY, PIVOTBY, LET and LAMBDA, with dynamic arrays that spill into neighbouring cells. Not sure which function you need? Describe it in words and MeeBI writes the formula.'],
      ['Everyday spreadsheet tools', [
        'Conditional formatting, data validation and cell styles',
        'Find and replace, freeze panes, comments and named ranges',
        'Flash Fill, sparklines, Goal Seek and data tables',
        'Sort and filter millions of rows without freezing',
      ], 'list'],
      ['Open and save Excel files', 'Import .xlsx, .xlsm, .xls, .ods, .csv and .tsv files. Formulas, formats, merges, validation and hidden sheets come across, and you can save back to .xlsx.'],
      ['More than a grid', 'The same workbook holds a data model, DAX measures, interactive report pages and automatic dashboards, so you do not have to copy data into a second tool.'],
    ],
    faq: [
      ['Can MeeBI open my Excel files?', 'Yes. MeeBI opens .xlsx, .xlsm, .xls, .ods, .csv and .tsv files and saves back to .xlsx with live formulas.'],
      ['Is the spreadsheet really free?', 'Yes. MeeBI is free to use in the browser and on iPhone and iPad.'],
    ],
  },
  {
    slug: 'business-intelligence',
    nav: 'Data model, DAX and reports',
    title: 'Free BI: data model, DAX and report pages | MeeBI',
    description: 'Relate tables, write DAX measures or describe them in words, and build report pages with slicers and drill down. Free BI that runs offline on your device.',
    h1: 'Business intelligence without the subscription',
    lead: 'MeeBI gives you the tools of a BI suite in the same workbook as your spreadsheet: a data model with relationships, DAX measures, and interactive report pages. It is free and runs on your own device.',
    sections: [
      ['Data model', 'Drag between columns to relate tables, see the model as a diagram, and add a calendar table in one step. MeeBI can suggest relationships by reading your column names and values.'],
      ['DAX measures', 'Write measures with CALCULATE, FILTER, time intelligence such as TOTALYTD and SAMEPERIODLASTYEAR, VAR and RETURN, and calculation groups. Or describe the measure in English and MeeBI writes the DAX for you. Quick measures and what-if parameters are built in.'],
      ['Interactive report pages', [
        'Bar, line, area, scatter, pie, map, waterfall, gauge, matrix and more',
        'Slicers, cross-filtering, drill down and tooltips',
        'Table calculations such as running total and percent of total',
        'Export to PDF, Word or a Power BI project',
      ], 'list'],
    ],
    faq: [
      ['Does MeeBI support DAX?', 'Yes. MeeBI has its own DAX engine with measures, time intelligence and calculation groups, and can write DAX from a plain English description.'],
      ['Can I move my work to Power BI?', 'Yes. MeeBI can export a Power BI project with your tables, relationships and measures.'],
    ],
  },
  {
    slug: 'dashboards',
    nav: 'Automatic dashboards',
    title: 'Automatic dashboards and charts from any spreadsheet | MeeBI',
    description: 'Turn a spreadsheet into an interactive dashboard in one click. MeeBI picks the charts, KPI cards and slicers, finds trends and outliers. Edit any of it.',
    h1: 'Dashboards that build themselves',
    lead: 'Load your data and press one button. MeeBI cleans it, picks the charts that fit your columns, adds KPI cards and slicers, and writes a short summary of what stands out. Then you can change anything.',
    sections: [
      ['One click, a full first draft', 'The Clean & build dashboards button cleans the table, builds up to three dashboard pages, adds pivot tables and writes insights about top performers, changes and outliers.'],
      ['Charts for every question', 'Bar, column, line, area, combo, scatter, bubble, pie, donut, treemap, funnel, waterfall, gauge, heatmap, map, box plot, histogram and Gantt charts, with percent labels, themes and small multiples.'],
      ['Explore by clicking', 'Click a bar to filter every other visual, keep or exclude points, drill from year to month, and add running totals or percent of total without writing a formula.'],
      ['Share it', 'Print a clean report, or export it as PDF or Word. Charts can also be copied as images.'],
    ],
    faq: [
      ['Do I have to choose the charts myself?', 'No. MeeBI recommends charts from the types of your columns, and you can change or add any of them.'],
      ['Can I export a dashboard?', 'Yes. Dashboards export to PDF and Word, and print with page headers and footers.'],
    ],
  },
  {
    slug: 'big-data',
    nav: 'Millions of rows',
    title: 'Analyse CSV and Excel files with millions of rows | MeeBI',
    description: 'Open CSV files with millions of rows, then sort, filter, pivot and ask questions without freezing. A fast SQL engine runs in the app, on your device.',
    h1: 'Big files, no waiting',
    lead: 'Spreadsheets usually stop at about a million rows. MeeBI opens far bigger CSV and Excel files, and you can still sort, filter, pivot, chart and ask questions about them, all on your own computer.',
    sections: [
      ['A database inside the app', 'Large tables are handled by DuckDB, a fast analytical SQL engine that runs inside the browser through WebAssembly. Grouping and filtering millions of rows takes seconds.'],
      ['Get and shape data', 'Load files, whole folders, web pages, databases and REST APIs, then clean them with recorded query steps you can edit, turn off or reorder. Refresh All runs every step again on new data.'],
      ['SQL, DAX or Python when you want it', 'Write SQL against your sheets, run Python with pandas and NumPy offline, or let MeeBI write the query from a sentence.'],
    ],
    faq: [
      ['How many rows can MeeBI handle?', 'MeeBI has been tested with files of tens of millions of rows. The limit depends on your device memory, not a fixed row cap.'],
      ['Are my big files uploaded?', 'No. Files are read and processed on your own device.'],
    ],
  },
  {
    slug: 'offline-private',
    nav: 'Offline and private',
    title: 'Private, offline data analysis on your device | MeeBI',
    description: 'MeeBI analyses spreadsheets on your own computer or phone and works with no internet. Your data is not uploaded, and workbooks can be password encrypted.',
    h1: 'Your data stays on your device',
    lead: 'Most AI analytics tools upload your files to a server. MeeBI does the work on your own computer, phone or tablet, so sensitive numbers stay with you, and it keeps working on a plane or with no signal.',
    sections: [
      ['Works offline', 'Install MeeBI from the browser or add it to an iPhone or iPad home screen. After the first visit it opens and works with no connection.'],
      ['Nothing uploaded', 'Spreadsheets, CSV files and questions are processed locally. MeeBI does not send your sheet data to a cloud AI service.'],
      ['Password encryption', 'Save a workbook, backup or formula file with a password and it is encrypted with AES-256-GCM. Without the password nobody can read it, MeeBI included.'],
    ],
    faq: [
      ['Does MeeBI work without the internet?', 'Yes. Once loaded or installed, MeeBI opens and works offline.'],
      ['Can I protect a workbook with a password?', 'Yes. Use File, Save copy with a password, and the workbook is encrypted with AES-256-GCM.'],
    ],
  },
  {
    slug: 'finance-and-modelling',
    nav: 'Finance and modelling',
    title: 'Financial modelling: DCF, Solver and scenarios | MeeBI',
    description: 'Build DCF, three statement and loan models from templates, then use Goal Seek, Solver, scenarios, data tables, forecasts and formula tracing. Free and offline.',
    h1: 'Financial modelling, built in',
    lead: 'MeeBI includes the tools analysts reach for every day: model templates, what-if analysis, optimisation and forecasting, all in the same workbook as your data and reports.',
    sections: [
      ['Templates to start from', 'Blank DCF, three statement, loan and budget templates with the structure already laid out, ready for your numbers.'],
      ['What-if analysis', [
        'Goal Seek to find the input that hits a target',
        'Solver for optimisation with constraints, including linear programming',
        'Scenarios and one or two variable data tables',
        'Forecast sheets for time series',
      ], 'list'],
      ['Check your model', 'Trace precedents and dependents, evaluate a formula step by step, and circle invalid data so mistakes are easy to find.'],
    ],
    faq: [
      ['Does MeeBI have a Solver?', 'Yes. MeeBI includes Goal Seek and a Solver for optimisation problems with constraints.'],
      ['Can I build a DCF model in MeeBI?', 'Yes. Start from the DCF template or build your own with Excel style formulas.'],
    ],
  },
  {
    slug: 'python-and-sql',
    nav: 'Python, SQL and DAX studio',
    title: 'Run Python, SQL and DAX on your spreadsheet, offline | MeeBI',
    description: 'Write Python with pandas, SQL or DAX against your sheets, or describe what you want in English and MeeBI writes the code. Runs offline in the browser.',
    h1: 'Python, SQL and DAX in one place',
    lead: 'When a formula is not enough, open the code studio. Write Python with pandas and NumPy, SQL, or DAX against the tables in your workbook, and send the result back to a sheet.',
    sections: [
      ['Python, offline', 'Python runs inside the app through Pyodide, with pandas, NumPy and more. Nothing to install and no server to connect to.'],
      ['SQL on your sheets', 'Every sheet can be queried as a table with SQL, powered by DuckDB, so joins and group bys over big files are quick.'],
      ['Describe it in English', 'Type what you want, such as "running total of sales by month", and MeeBI writes the Python, SQL or DAX for you to run or change.'],
    ],
    faq: [
      ['Do I need to install Python?', 'No. Python runs inside MeeBI, right in the browser.'],
      ['Can MeeBI write SQL for me?', 'Yes. Describe the result in English and MeeBI writes the SQL query.'],
    ],
  },
];

const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
// JSON inside a <script> tag must not be able to close the tag
const ld = obj => JSON.stringify(obj, null, 2).replace(/</g, '\\u003c');

const ORG = { '@type': 'Organization', '@id': `${SITE}/#org`, name: 'Meeket Tank', url: `${SITE}/`, logo: `${SITE}/icon-512.png` };

export const STYLE = `
    /* MeeBI design tokens: the same palette as the app's splash and start screen */
    :root { --bg: #ffffff; --text: #334155; --head: #0f172a; --muted: #64748b; --accent: #2563eb; --accent-2: #7c3aed; --card: #ffffff; --card-2: #f8fafc; --line: #e2e8f0; --navy: #0b1220; --hero-text: #cbd5e1; --ring: rgba(37, 99, 235, .35); }
    @media (prefers-color-scheme: dark) { :root { --bg: #0b1220; --text: #cbd5e1; --head: #f1f5f9; --muted: #94a3b8; --accent: #60a5fa; --accent-2: #a78bfa; --card: #111a2e; --card-2: #0f172a; --line: #1e293b; --navy: #070c17; --ring: rgba(96, 165, 250, .4); } }
    * { box-sizing: border-box; }
    html { scroll-behavior: smooth; }
    body { margin: 0; background: var(--bg); color: var(--text); font: 16px/1.65 "Inter Variable", Inter, system-ui, -apple-system, "Segoe UI", Roboto, sans-serif; -webkit-font-smoothing: antialiased; }
    .wrap { max-width: 1040px; margin: 0 auto; padding: 0 16px; }
    a { color: var(--accent); text-underline-offset: 3px; }
    a:focus-visible, summary:focus-visible { outline: 2px solid var(--accent); outline-offset: 3px; border-radius: 6px; }
    header.site { position: sticky; top: 0; z-index: 10; background: rgba(11, 18, 32, .97); -webkit-backdrop-filter: saturate(160%) blur(12px); backdrop-filter: saturate(160%) blur(12px); border-bottom: 1px solid rgba(148, 163, 184, .14); }
    header.site .wrap { display: flex; align-items: center; justify-content: space-between; gap: 12px; padding-top: 12px; padding-bottom: 12px; flex-wrap: wrap; }
    .brand { display: flex; align-items: center; gap: 10px; color: #f8fafc; text-decoration: none; font-weight: 700; font-size: 17px; letter-spacing: -0.01em; }
    .brand img { border-radius: 8px; }
    .brand span { font-weight: 400; color: #94a3b8; }
    header.site nav { display: flex; align-items: center; gap: 4px; font-size: 14.5px; flex-wrap: wrap; }
    header.site nav a { color: #cbd5e1; text-decoration: none; padding: 6px 10px; border-radius: 8px; }
    header.site nav a:hover { color: #fff; background: rgba(148, 163, 184, .12); }
    header.site nav a:last-child { color: #fff; background: linear-gradient(135deg, #2563eb, #7c3aed); font-weight: 600; margin-left: 4px; }
    .hero { position: relative; overflow: hidden; color: var(--hero-text); padding: 40px 0 56px; background: radial-gradient(55% 80% at 15% 0%, rgba(59, 130, 246, .28), transparent 70%), radial-gradient(45% 70% at 100% 100%, rgba(139, 92, 246, .2), transparent 70%), var(--navy); }
    .hero::before { content: ""; position: absolute; inset: 0; pointer-events: none; background-image: linear-gradient(rgba(148, 163, 184, .1) 1px, transparent 1px), linear-gradient(90deg, rgba(148, 163, 184, .1) 1px, transparent 1px); background-size: 44px 44px; -webkit-mask-image: linear-gradient(180deg, #000, transparent 90%); mask-image: linear-gradient(180deg, #000, transparent 90%); }
    .hero .wrap { position: relative; z-index: 1; }
    .hero h1 { color: #fff; font-size: clamp(30px, 5vw, 46px); line-height: 1.12; letter-spacing: -0.03em; margin: 0 0 16px; max-width: 820px; }
    .hero .lead { font-size: clamp(16px, 2.2vw, 19px); color: var(--hero-text); max-width: 760px; }
    .hero a { color: #93c5fd; }
    .hero small { color: #94a3b8; }
    .crumbs { font-size: 13.5px; color: #94a3b8; margin: 0 0 20px; padding: 0; list-style: none; display: flex; gap: 6px; flex-wrap: wrap; }
    .crumbs a { color: #94a3b8; text-decoration: none; }
    .crumbs a:hover { color: #fff; }
    .crumbs li + li::before { content: "/"; margin-right: 6px; opacity: .6; }
    main { padding-top: 16px; padding-bottom: 64px; }
    h2 { color: var(--head); font-size: 24px; line-height: 1.25; letter-spacing: -0.02em; margin: 44px 0 12px; }
    h3 { color: var(--head); font-size: 17px; margin: 0 0 4px; }
    p { margin: 0 0 12px; }
    ul { margin: 0 0 12px; padding-left: 22px; }
    li::marker { color: var(--accent); }
    article section { max-width: 760px; }
    .lead { font-size: 18px; }
    .cta { display: inline-flex; align-items: center; gap: 8px; margin: 16px 0 0; padding: 12px 22px; background: linear-gradient(135deg, #2563eb, #7c3aed); color: #fff; border-radius: 10px; text-decoration: none; font-weight: 600; box-shadow: 0 10px 24px -10px rgba(37, 99, 235, .7); transition: transform .15s ease, box-shadow .15s ease; }
    .cta::after { content: "→"; }
    .cta:hover { transform: translateY(-1px); box-shadow: 0 14px 30px -10px rgba(37, 99, 235, .8); }
    .hero .cta { color: #fff; }
    .grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(240px, 1fr)); gap: 14px; padding: 0; list-style: none; }
    .card { position: relative; background: var(--card); border: 1px solid var(--line); border-radius: 14px; padding: 20px; transition: border-color .15s ease, box-shadow .15s ease, transform .15s ease; }
    .card:hover { border-color: var(--ring); box-shadow: 0 12px 28px -14px rgba(15, 23, 42, .25); transform: translateY(-2px); }
    .card::before { content: ""; display: block; width: 32px; height: 3px; border-radius: 3px; margin-bottom: 14px; background: linear-gradient(90deg, #22d3ee, #2563eb, #7c3aed); }
    .card a { text-decoration: none; color: var(--head); }
    .card a::after { content: ""; position: absolute; inset: 0; border-radius: 14px; }
    .card p { color: var(--muted); font-size: 15px; margin: 0; }
    details { border: 1px solid var(--line); border-radius: 12px; padding: 12px 16px; margin: 0 0 10px; background: var(--card-2); max-width: 760px; }
    details[open] { background: var(--card); }
    details p { margin: 8px 0 0; }
    summary { cursor: pointer; color: var(--head); font-weight: 600; }
    footer.site { border-top: 1px solid var(--line); background: var(--card-2); color: var(--muted); font-size: 14px; padding: 32px 0 44px; }
    footer.site a { color: var(--muted); text-decoration: none; }
    footer.site a:hover { color: var(--accent); text-decoration: underline; }
    footer.site ul { list-style: none; padding: 0; display: flex; flex-wrap: wrap; gap: 8px 20px; margin: 0 0 16px; }
    @keyframes rise { from { opacity: 0; transform: translateY(12px); } to { opacity: 1; transform: none; } }
    @keyframes drift { 0%, 100% { transform: translate3d(0, 0, 0) scale(1); } 50% { transform: translate3d(3%, 2%, 0) scale(1.06); } }
    .hero::after { content: ""; position: absolute; inset: -20%; pointer-events: none; background: radial-gradient(30% 40% at 30% 30%, rgba(34, 211, 238, .12), transparent 70%); animation: drift 18s ease-in-out infinite; }
    .hero .wrap > * { animation: rise .55s cubic-bezier(.2, .8, .2, 1) both; }
    .hero .wrap > :nth-child(2) { animation-delay: 60ms; } .hero .wrap > :nth-child(3) { animation-delay: 120ms; } .hero .wrap > :nth-child(n+4) { animation-delay: 180ms; }
    .grid > .card { animation: rise .5s cubic-bezier(.2, .8, .2, 1) both; }
    .grid > .card:nth-child(2) { animation-delay: 50ms; } .grid > .card:nth-child(3) { animation-delay: 100ms; } .grid > .card:nth-child(4) { animation-delay: 150ms; } .grid > .card:nth-child(n+5) { animation-delay: 200ms; }
    @media (prefers-reduced-motion: reduce) { html { scroll-behavior: auto; } .card, .cta { transition: none; } .card:hover, .cta:hover { transform: none; } .hero::after, .hero .wrap > *, .grid > .card { animation: none; } }`;

function layout({ path, title, description, body, jsonLd }) {
  const url = `${SITE}${path}`;
  return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>${esc(title)}</title>
  <meta name="description" content="${esc(description)}" />
  <meta name="robots" content="index, follow, max-image-preview:large" />
  <meta name="author" content="Meeket Tank" />
  <link rel="canonical" href="${url}" />
  <link rel="icon" href="/icon.svg" type="image/svg+xml" />
  <link rel="apple-touch-icon" href="/icon-192.png" />
  <meta name="theme-color" content="#0b1220" />
  <meta property="og:type" content="website" />
  <meta property="og:site_name" content="MeeBI by Meeket Tank" />
  <meta property="og:title" content="${esc(title)}" />
  <meta property="og:description" content="${esc(description)}" />
  <meta property="og:url" content="${url}" />
  <meta property="og:image" content="${OG_IMAGE}" />
  <meta property="og:image:width" content="1200" />
  <meta property="og:image:height" content="630" />
  <meta property="og:image:alt" content="MeeBI: free AI analytics, spreadsheets and BI reports" />
  <meta property="og:locale" content="en_US" />
  <meta name="twitter:card" content="summary_large_image" />
  <meta name="twitter:title" content="${esc(title)}" />
  <meta name="twitter:description" content="${esc(description)}" />
  <meta name="twitter:image" content="${OG_IMAGE}" />
  <script type="application/ld+json">
${ld({ '@context': 'https://schema.org', '@graph': jsonLd })}
  </script>
  <style>${STYLE}
  </style>
</head>
<body>
  <header class="site">
    <div class="wrap">
      <a class="brand" href="/"><img src="/icon.svg" alt="" width="32" height="32" />MeeBI <span>by Meeket Tank</span></a>
      <nav aria-label="Main">
        <a href="/features">Features</a>
        <a href="/about">About</a>
        <a href="/">Open the app</a>
      </nav>
    </div>
  </header>
${body}
  <footer class="site">
    <div class="wrap">
      <nav aria-label="All features">
        <ul>
${PAGES.map(p => `          <li><a href="/features/${p.slug}">${esc(p.nav)}</a></li>`).join('\n')}
        </ul>
      </nav>
      <p>MeeBI by Meeket Tank. Free AI analytics, spreadsheets and business intelligence in one app.</p>
      <p><a href="/about">About MeeBI</a> · <a href="/privacy">Privacy Policy</a> · <a href="/terms">Terms and Conditions</a></p>
    </div>
  </footer>
</body>
</html>
`;
}

const crumbsLd = items => ({
  '@type': 'BreadcrumbList',
  itemListElement: items.map(([name, path], i) => ({ '@type': 'ListItem', position: i + 1, name, item: `${SITE}${path}` })),
});

function topicPage(p) {
  const path = `/features/${p.slug}`;
  const sections = p.sections.map(([h, content, kind]) => {
    const inner = kind === 'list'
      ? `<ul>\n${content.map(li => `          <li>${esc(li)}</li>`).join('\n')}\n        </ul>`
      : `<p>${esc(content)}</p>`;
    return `      <section>\n        <h2>${esc(h)}</h2>\n        ${inner}\n      </section>`;
  }).join('\n');
  const faq = p.faq.map(([q, a]) => `        <details>\n          <summary>${esc(q)}</summary>\n          <p>${esc(a)}</p>\n        </details>`).join('\n');
  const related = PAGES.filter(o => o.slug !== p.slug).slice(0, 4);
  const body = `  <section class="hero">
    <div class="wrap">
      <nav aria-label="Breadcrumb"><ol class="crumbs"><li><a href="/">MeeBI</a></li><li><a href="/features">Features</a></li><li aria-current="page">${esc(p.nav)}</li></ol></nav>
      <h1>${esc(p.h1)}</h1>
      <p class="lead">${esc(p.lead)}</p>
      <a class="cta" href="/">Try MeeBI free</a>
    </div>
  </section>
  <main class="wrap">
    <article>
${sections}
      <section>
        <h2>Common questions</h2>
${faq}
      </section>
    </article>
    <section>
      <h2>More of what MeeBI does</h2>
      <ul class="grid">
${related.map(o => `        <li class="card"><a href="/features/${o.slug}"><h3>${esc(o.nav)}</h3></a><p>${esc(o.description)}</p></li>`).join('\n')}
      </ul>
    </section>
    <a class="cta" href="/">Open MeeBI, it is free</a>
  </main>`;
  return layout({
    path,
    title: p.title,
    description: p.description,
    body,
    jsonLd: [
      ORG,
      { '@type': 'WebPage', '@id': `${SITE}${path}#page`, url: `${SITE}${path}`, name: p.title, description: p.description, inLanguage: 'en', isPartOf: { '@id': `${SITE}/#site` }, about: { '@id': `${SITE}/#app` }, dateModified: LASTMOD },
      crumbsLd([['MeeBI', '/'], ['Features', '/features'], [p.nav, path]]),
      { '@type': 'FAQPage', mainEntity: p.faq.map(([q, a]) => ({ '@type': 'Question', name: q, acceptedAnswer: { '@type': 'Answer', text: a } })) },
    ],
  });
}

function hubPage() {
  const path = '/features';
  const title = 'MeeBI features: AI analytics, spreadsheets, BI and dashboards';
  const description = 'Everything MeeBI does in one free app: ask questions in English, spreadsheets, DAX, automatic dashboards, big files, Python, SQL and finance tools. Offline.';
  const body = `  <section class="hero">
    <div class="wrap">
      <nav aria-label="Breadcrumb"><ol class="crumbs"><li><a href="/">MeeBI</a></li><li aria-current="page">Features</li></ol></nav>
      <h1>Everything MeeBI does, free</h1>
      <p class="lead">MeeBI joins a spreadsheet, a BI suite and an AI analyst in one app that runs on your own device. Pick a topic to see what it can do.</p>
      <a class="cta" href="/">Open MeeBI</a>
    </div>
  </section>
  <main class="wrap">
    <h2>Pick a topic</h2>
    <ul class="grid">
${PAGES.map(p => `      <li class="card"><a href="/features/${p.slug}"><h2 style="font-size:18px;margin:0 0 6px">${esc(p.nav)}</h2></a><p>${esc(p.description)}</p></li>`).join('\n')}
    </ul>
    <a class="cta" href="/">Open MeeBI, it is free</a>
  </main>`;
  return layout({
    path,
    title,
    description,
    body,
    jsonLd: [
      ORG,
      { '@type': 'CollectionPage', '@id': `${SITE}${path}#page`, url: `${SITE}${path}`, name: title, description, inLanguage: 'en', isPartOf: { '@id': `${SITE}/#site` }, dateModified: LASTMOD },
      crumbsLd([['MeeBI', '/'], ['Features', path]]),
      { '@type': 'ItemList', itemListElement: PAGES.map((p, i) => ({ '@type': 'ListItem', position: i + 1, name: p.nav, url: `${SITE}/features/${p.slug}` })) },
    ],
  });
}


export const LEGAL_UPDATED = '16 November 2026';
const CONTACT = 'https://linkedin.com/in/meeketank';

/**
 * The privacy policy and terms. Each section is [heading, paragraphs or a list]. Keep them true to
 * what the app does: where data goes, what the AI helper sees, and how Google Drive sharing works.
 */
export const LEGAL = {
  privacy: {
    path: '/privacy',
    nav: 'Privacy Policy',
    title: 'Privacy Policy | MeeBI by Meeket Tank',
    description: 'How MeeBI handles your data: workbooks stay on your device, what the optional AI helper sees, and how Google Drive sign-in and sharing work.',
    h1: 'Privacy Policy',
    lead: 'MeeBI is built so your data stays with you. This page explains, in plain words, what stays on your device, what leaves it and when, and the choices you have.',
    sections: [
      ['Who we are', ['MeeBI is made by Meeket Tank ("we", "us"). It runs at meebi.meeket.in and as an installable web app. Where a Windows desktop app is mentioned below, it applies only to that app. For any privacy question, contact us through ' + CONTACT + '.']],
      ['Your workbooks stay on your device', [
        'Spreadsheets, data models, reports and files you open in MeeBI are processed in your browser or in the desktop app. They are saved in your browser\'s own storage (or on your computer in the desktop app). We do not run a server that stores your workbooks, and we cannot see them.',
        'Clearing your browser\'s site data removes the copies MeeBI saved there. Save a .meebi file or a backup if you want to keep them.',
      ]],
      ['AI features and what they see', [
        'Most of MeeBI\'s AI runs on your device: Ask, insights, formula help, the offline language model and the built-in English engine work without sending your data anywhere.',
        'Online Ask is off unless you turn it on (Trust & security in the app). While it is off, MeeBI sends nothing to its server for Ask: totals, counts, averages, rankings and filters are worked out on your device, and a question that needs the online helper says so instead of guessing.',
        'When you turn it on and Ask can\'t answer a request on your device, it sends to MeeBI\'s server: the question you typed (up to 2,000 characters), the names of your tables and columns and each column\'s type (number, text, date, yes/no), and up to three similar earlier requests (their wording with column names in place of values). The server passes them to Google\'s Gemini API to plan the answer. Cell values and rows are never sent. MeeBI computes every number on your device.',
        'Also while online Ask is on, an anonymised pattern of a request that was answered (the request with column names replaced by placeholders, plus the plan) may be added to a shared learning file that improves Ask for everyone. It is stored in MeeBI\'s public GitHub repository and is reviewed before it is used. Do not type personal or confidential information into a request if you do not want it in that pattern.',
        'Online Ask has a daily limit shared by everyone. When the limit is reached, or the service that counts it can\'t be reached, the online helper is switched off for a while and everything that works on your device keeps working.',
        'If you connect your own local model (for example Ollama on your computer), requests go only to the address you set.',
        'AI answers can be wrong. Check important results against your data before you rely on them.',
      ]],
      ['Google Drive and Collab and work (website only)', [
        'Connecting Google Drive is optional and happens only when you click Connect. MeeBI asks Google for your basic profile (name, email and picture) and for access to only the Drive files you open or create with MeeBI (the drive.file permission). It cannot see the rest of your Drive.',
        'So you are not asked to sign in again and again, your Google access token (which lasts about an hour and reaches only the Drive files you open or create with MeeBI) and your account\'s name and email are kept in this browser\'s storage until the token runs out. They are never written to cookies or workbook files, and nothing is sent anywhere except to Google. Disconnect revokes MeeBI\'s access with Google straight away and removes them from this browser.',
        'Workbooks you save to Drive are stored in your own Google account as .meebi files, under Google\'s terms and privacy policy. MeeBI remembers in your browser which Drive file a workbook was linked to (its file id and name), so it can offer to reconnect after a reload.',
        'When you share a workbook in Collab and work, Google Drive gives the people you invite the access you chose (View only or View and edit), and Google emails them. While a shared workbook is open, MeeBI writes a small note on the Drive file with your name, the time and which cells you have selected, so others can see who is working on it and where. It is removed when you disconnect.',
        'When two people save the same workbook at the same moment, MeeBI keeps both: the other version is pinned in the file\'s Drive version history, and if you both changed the same cells, it is also saved as a separate .meebi file in your Drive. People with view-only access, or whose access was removed, cannot save changes to the file.',
        'You can remove MeeBI\'s access at any time from your Google Account (Security, Third-party connections). Collab and work is not available in the desktop app.',
      ]],
      ['Meeket account (website only)', [
        'Signing in is optional: MeeBI works fully without an account. When you click Sign in, you sign in with Google to your Meeket account, the same account MeeForms and the other Meeket Tank apps use. It is run with Google Firebase Authentication.',
        'Your Meeket account keeps only account details: your Google name, email and picture, and the profile details you choose to add (phone, organisation and role). These are stored in Firebase so every Meeket app shows the same details. Workbooks, data, file names and questions you ask are never sent there. Your work stays on this device, or in your own Google Drive if you connect it.',
        'Signing in does not connect Google Drive or give MeeBI access to your Drive; that is a separate step (see above). This browser remembers who signed in until you sign out.',
      ]],
      ['Usage analytics', [
        'The website (not the desktop app) uses Vercel Web Analytics and Speed Insights to count page views and measure loading speed. They record the page address, browser, device type, country and timing, without cookies. They never receive workbook content, file names, sheet or column names, or questions you ask. This is separate from online Ask and from Google Drive.',
      ]],
      ['Other services MeeBI uses', [
        'Vercel hosts the website.',
        'Connectors you set up yourself (databases, web addresses, APIs) are reached directly from your device with the details you enter.',
        'Fonts, the app and its offline parts are served from meebi.meeket.in. Google scripts load only after you click Connect Google Drive or Sign in.',
      ]],
      ['Children', ['MeeBI is not directed at children under 13, and we do not knowingly collect personal information from them.']],
      ['Your choices and rights', [
        'You can use MeeBI without an account, without Google Drive and without the online AI helper. Depending on where you live, you may have rights to access, correct or delete personal information. Because we do not keep your workbooks or Google data on our servers, most of it is under your control in your browser and your Google account. Contact us for anything else.',
      ]],
      ['Changes to this policy', ['We will update this page when MeeBI changes how it handles data, and change the date below. Last updated: ' + LEGAL_UPDATED + '.']],
    ],
  },
  terms: {
    path: '/terms',
    nav: 'Terms and Conditions',
    title: 'Terms and Conditions | MeeBI by Meeket Tank',
    description: 'The terms for using MeeBI: free use, your data and files, AI answers, Google Drive sharing and collaboration, and limits of liability.',
    h1: 'Terms and Conditions',
    lead: 'These terms apply when you use MeeBI on the web or as an installed web app, and to any MeeBI desktop app. By using MeeBI you agree to them.',
    sections: [
      ['Using MeeBI', [
        'MeeBI is provided free of charge by Meeket Tank. You may use it for personal and business work. Do not use it to break the law, to harm others, to attack or overload the service, or to try to get around its security.',
      ]],
      ['Your data and files', [
        'You keep all rights to the data, workbooks and files you create or open in MeeBI. We do not claim ownership of them. You are responsible for having the right to use the data you load, and for keeping your own copies: browser storage can be cleared by the browser, and a lost password for an encrypted workbook cannot be recovered.',
      ]],
      ['AI features', [
        'MeeBI\'s AI features (Ask, insights, formula and code help, automatic dashboards and the online helper) produce suggestions and results automatically. They can be incomplete or wrong. Check results before you rely on them for financial, legal, medical, employment or other important decisions.',
        'When you use the online helper, your request and the outline of your data are processed as described in the Privacy Policy, including by Google\'s Gemini API. Do not include information you are not allowed to share.',
      ]],
      ['Google Drive and Collab and work', [
        'Google Drive features are optional and available on the website only. They use your own Google account and are also subject to Google\'s Terms of Service. You are responsible for who you share a workbook with and the access you give them (View only or View and edit). You can change or remove access in Collab and work or in Google Drive.',
        'Collaboration works by saving whole workbooks to Drive and loading others\' saves every few seconds. When two people change a workbook at the same time, MeeBI merges changes to different cells and keeps both versions when the same cells were changed (the other one is pinned in Drive\'s version history and saved as a separate file). Keep important work saved, and use Drive\'s version history to recover earlier versions.',
      ]],
      ['Macros, code and connections', [
        'Workbooks can contain macros, Python, automations and web connections. MeeBI keeps them off in files from others until you choose to trust the file. Only trust files from sources you trust.',
      ]],
      ['Open source and third parties', [
        'MeeBI uses open-source libraries under their own licences, and links to or connects with third-party services (such as Google, Vercel and databases you set up). We are not responsible for third-party services, which have their own terms.',
      ]],
      ['No warranty', [
        'MeeBI is provided "as is" and "as available", without warranties of any kind, including fitness for a particular purpose, accuracy and uninterrupted availability.',
      ]],
      ['Limitation of liability', [
        'To the extent the law allows, Meeket Tank is not liable for any indirect or consequential loss, or for loss of data, profits or business, arising from your use of MeeBI. Nothing in these terms limits liability that cannot be limited by law.',
      ]],
      ['Changes and contact', [
        'We may update MeeBI and these terms. The date below shows the latest version; continuing to use MeeBI means you accept the updated terms. Questions: ' + CONTACT + '. Last updated: ' + LEGAL_UPDATED + '.',
      ]],
    ],
  },
};

function legalPage(key) {
  const p = LEGAL[key];
  const other = key === 'privacy' ? LEGAL.terms : LEGAL.privacy;
  const sections = p.sections.map(([h, paras]) => `      <section>\n        <h2>${esc(h)}</h2>\n${paras.map(t => `        <p>${esc(t)}</p>`).join('\n')}\n      </section>`).join('\n');
  const body = `  <section class="hero">
    <div class="wrap">
      <nav aria-label="Breadcrumb"><ol class="crumbs"><li><a href="/">MeeBI</a></li><li aria-current="page">${esc(p.nav)}</li></ol></nav>
      <h1>${esc(p.h1)}</h1>
      <p class="lead">${esc(p.lead)}</p>
      <p><small>Last updated: ${esc(LEGAL_UPDATED)}</small></p>
    </div>
  </section>
  <main class="wrap">
    <article>
${sections}
    </article>
    <p>See also: <a href="/about">About MeeBI</a> · <a href="${other.path}">${esc(other.nav)}</a></p>
    <a class="cta" href="/">Open MeeBI</a>
  </main>`;
  return layout({
    path: p.path,
    title: p.title,
    description: p.description,
    body,
    jsonLd: [
      ORG,
      { '@type': 'WebPage', '@id': `${SITE}${p.path}#page`, url: `${SITE}${p.path}`, name: p.title, description: p.description, inLanguage: 'en', isPartOf: { '@id': `${SITE}/#site` }, dateModified: LASTMOD },
      crumbsLd([['MeeBI', '/'], [p.nav, p.path]]),
    ],
  });
}

function sitemap() {
  const urls = [
    ['/', 'weekly', '1.0'],
    ['/about', 'monthly', '0.8'],
    ['/features', 'monthly', '0.9'],
    ['/privacy', 'yearly', '0.3'],
    ['/terms', 'yearly', '0.3'],
    ...PAGES.map(p => [`/features/${p.slug}`, 'monthly', '0.7']),
  ];
  return `<?xml version="1.0" encoding="UTF-8"?>
<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">
${urls.map(([path, freq, pri]) => `  <url>
    <loc>${SITE}${path}</loc>
    <lastmod>${LASTMOD}</lastmod>
    <changefreq>${freq}</changefreq>
    <priority>${pri}</priority>
  </url>`).join('\n')}
</urlset>
`;
}

/** Every generated file, keyed by its path inside public/. */
export function buildSeoFiles() {
  const files = { 'features.html': hubPage(), 'privacy.html': legalPage('privacy'), 'terms.html': legalPage('terms'), 'sitemap.xml': sitemap() };
  for (const p of PAGES) files[`features/${p.slug}.html`] = topicPage(p);
  return files;
}

if (process.argv[1] && fileURLToPath(import.meta.url) === process.argv[1]) {
  const pub = join(dirname(fileURLToPath(import.meta.url)), '..', 'public');
  for (const [rel, text] of Object.entries(buildSeoFiles())) {
    const out = join(pub, rel);
    mkdirSync(dirname(out), { recursive: true });
    writeFileSync(out, text);
  }
  console.log('SEO pages written');
}
