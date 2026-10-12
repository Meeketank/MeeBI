// What's new: the latest improvements in plain words, newest first. The Help menu shows a dot
// until the newest entry has been read on this computer.

import { useEffect } from 'react';
import { Sparkles } from 'lucide-react';
import { Modal, Btn } from '../common';

export interface Release { id: string; date: string; title: string; items: string[] }

/** Newest first. Add an entry for every change people will notice. */
export const RELEASES: Release[] = [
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
      'Every Excel 365 function, with IMAGE pictures drawn in cells.',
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
