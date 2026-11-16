// What's new: the latest improvements in plain words, newest first. The Help menu shows a dot
// until the newest entry has been read on this computer.

import { useEffect } from 'react';
import { Sparkles } from 'lucide-react';
import { Modal, Btn } from '../common';

export interface Release { id: string; date: string; title: string; items: string[] }

/** Newest first. Add an entry for every change people will notice. */
export const RELEASES: Release[] = [
  {
    id: '2026-11-01', date: '1 November 2026', title: 'Relationships in one click, and Ask reads everyday English',
    items: [
      'Right-click a relationship line to make it many to one, one to many, one to one or many to many, filter one way or both, make it active or inactive, swap the sides or delete it. Double-click edits it, Delete removes it, and hovering lights up the two columns it joins.',
      'Right-click a table in the model diagram to mark it as the date table, start a relationship from any column, see its relationships or remove them. Right-click a column to relate it to a column of another table.',
      'Edit relationship now changes the tables and columns on both sides, and says how many rows find a match (with examples of the ones that do not).',
      'Autodetect: add every suggested relationship at once, with one undo.',
      'Ask understands more everyday English: "month wise sales", "which product is in loss", "sales last 3 months", "sales between Jan and March 2024", "how much did customer 5 spend", "customers who never bought Technology", "top product in each region", "which region is performing bad" and "is sales going up or down".',
      'Power Query: Add column from examples. Type what the new column should say for a row or two and the pattern fills the rest, with the M written for you.',
      'Fill handle: Q1 continues to Q4 and back to Q1, 1st to 2nd and 3rd, and your own Custom Lists (Workbook settings) continue from any item.',
    ],
  },
  {
    id: '2026-10-31', date: '31 October 2026', title: 'Big tables work more like sheets',
    items: [
      'Formulas on a big table now understand more than 100 sheet functions on every row in one step, such as IFS, SWITCH, TEXT with a date format, FIND, SUBSTITUTE, TEXTJOIN, DATEDIF, EOMONTH and WEEKDAY. They follow Excel\'s rules, so "north" matches North and a blank joins text as nothing.',
      'Flash Fill (Ctrl+E) on a big table: type one or two examples and every blank row of that column is filled.',
      'Show Formulas (Ctrl+`), Ctrl+[ and Ctrl+], Go To Special and the border keys (Ctrl+Shift+& and Ctrl+Shift+_) work on big tables too.',
      'Big tables draw dashed and double borders, pattern and gradient fills, angled text and Shrink to fit, show ### when a number is too wide, and write TRUE and FALSE in capitals.',
      'ISOWEEKNUM now gives the ISO week (31 December 2024 is week 1), as Excel does.',
    ],
  },
  {
    id: '2026-10-22', date: '22 October 2026', title: 'Code studio: DAX, Power Query, SQL and Python',
    items: [
      'A Code view (in the left bar) to write, run and save DAX, Power Query (M), SQL and Python against your loaded tables, with the result and a plain-English reading of it beside the code.',
      'Write code from English in any words: questions about the data, everyday tasks (running totals, year-on-year growth, rank, top N in each group, duplicates, blanks, pivot and unpivot, joins, date tables, outliers, trend, charts and more), or a long set-up prompt in bullets or paragraphs.',
      'Every answer explains what was understood, how the code works step by step, what to check and what to try next.',
      'Code to English: any code you write or paste is read back line by line, and Convert to rewrites it in another language.',
      'Improve suggests better code (DIVIDE instead of /, named columns instead of SELECT *, a types step in M, vectorised pandas and more) and applies it in one click.',
      'Save measures and columns to the model, M as a query, and results to a sheet. Saved scripts go into the .meebi file, Excel exports (a MeeBI Code sheet that reads back in) and Power BI projects (DAX query view, Power Query and a Code folder).',
      'The search box takes long prompts over several lines (Shift+Enter for a new line) and offers "Write DAX / Power Query / SQL / Python for this".',
    ],
  },
  {
    id: '2026-10-12', date: '12 October 2026', title: 'Edit tables with millions of rows',
    items: [
      'Files of any size your disk can hold: big tables are kept on this device\'s disk instead of in browser memory, so a 1.3 GB file with 25 million rows opens and can be edited, and it opens again in seconds after a reload.',
      'Sheet formulas over a big table count every row: =SUM(Sales[Revenue]), COUNTIFS, SUMIFS, AVERAGEIFS, MAXIFS and more. Pivot tables on a big table use every row too.',
      'Paste notes with several topics (Sales:, # Marketing, HIRING) and each topic goes in its own column, with its items below it.',
      'Big tables are editable like any sheet: type in a cell, clear it, add or delete rows, and add, rename or delete columns. Ctrl+Z takes any change back.',
      'Formula columns on big tables: =[Units]*[Price], IF, ROUND, YEAR and more, worked out for every row and again when a cell they read changes.',
      'Sort, filter to a value, find text in every row, and delete every row with a value, on millions of rows.',
      'Download a big table, with your changes, as a CSV file.',
      'Your changes are kept with the workbook and come back after a reload.',
      'A big file opens as a workbook named after the file, so it shows in Recent workbooks.',
    ],
  },
  {
    id: '2026-10-11b', date: '11 October 2026', title: 'Play axis, and a fuller dictionary',
    items: [
      'Charts can play through time: drop a year, month or any field on "Play axis" and press play to watch the chart change frame by frame.',
      'Ask understands about 15,000 more real words and names that the typo filter had removed, while still correcting common slips like "teh" and "recieve".',
    ],
  },
  {
    id: '2026-10-11', date: '11 October 2026', title: 'Big data, Ask and Power BI',
    items: [
      'Files with 10 million rows open in about 10 seconds, with summary tables built for you so dashboards stay quick.',
      'Ask answers from every row of a big table, not just the preview.',
      'Big files are kept in the browser, so they come back after a reload.',
      'A faster CSV reader written in Rust.',
      'Ask gives names only when you ask for a list, and offers a chart as a follow-up.',
      'Power BI export carries the full data, formats and relationships.',
      'DAX query view, and Evaluate Formula with Step In and Step Out.',
    ],
  },
  {
    id: '2026-10-10', date: '10 October 2026', title: 'Formulas in plain English',
    items: [
      'Formulas and measures are explained in plain English where you edit them, and as a workbook documentation download.',
      'Translate formulas between English, DAX and Power Query M.',
      'Power BI export as a PBIP project with a TMDL model and a PBIR report.',
      'Group rows and columns, table Total Rows, and real Excel tables in .xlsx.',
      'Automations, a help centre, a guided tour and high contrast mode.',
    ],
  },
  {
    id: '2026-10-06', date: '6 October 2026', title: 'Excel compatibility and big tables',
    items: [
      'Excel 365 functions, with IMAGE pictures drawn in cells (505 of 520 work; the rest say why).',
      'Pivots and charts export as real Excel PivotTables and charts.',
      'Big tables mode: rows stay in DuckDB and visuals fold into SQL.',
      'Incremental refresh for queries by a date or ID column.',
    ],
  },
];

const SEEN_KEY = 'meebi.whatsNewSeen';

/** The newest entry has not been opened on this computer yet. */
export function hasUnseenNews(): boolean {
  try { return localStorage.getItem(SEEN_KEY) !== RELEASES[0].id; } catch { return false; }
}

function markSeen() {
  try { localStorage.setItem(SEEN_KEY, RELEASES[0].id); } catch { /* private window: nothing to remember */ }
}

export function WhatsNewDialog({ onClose }: { onClose: () => void }) {
  useEffect(markSeen, []);
  return (
    <Modal title="What's new in MeeBI" onClose={onClose} width={620} footer={<Btn variant="primary" onClick={onClose}>Done</Btn>}>
      <div className="max-h-[65vh] space-y-5 overflow-y-auto pr-1">
        {RELEASES.map((r, i) => (
          <section key={r.id}>
            <div className="mb-1.5 flex items-baseline gap-2">
              {i === 0 && <Sparkles className="h-4 w-4 self-center text-blue-600" aria-hidden />}
              <h3 className="text-sm font-semibold text-slate-800">{r.title}</h3>
              <span className="text-xs text-slate-400">{r.date}</span>
            </div>
            <ul className="list-disc space-y-1 pl-5 text-sm text-slate-600">
              {r.items.map(t => <li key={t}>{t}</li>)}
            </ul>
          </section>
        ))}
      </div>
    </Modal>
  );
}
