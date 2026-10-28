// The help centre's content: one entry per feature, with how to do it, what to type in plain
// English (Macros > English, or the command palette) and its keyboard shortcut. The help
// centre, its search and the tests all read this list, so a new feature only needs an entry
// here. Examples use everyday column names (Region, Amount, Status); use your own.

export type HelpArea = 'Start' | 'Sheets' | 'Data model' | 'Analytics' | 'Automate' | 'Ask and English' | 'Files' | 'Accessibility';

export interface HelpTopic {
  id: string;
  title: string;
  area: HelpArea;
  /** extra words people search with */
  words: string;
  steps: string[];
  /** sentences that do it in plain English */
  say?: string[];
  keys?: string;
  /** a dialog to open from the topic (a DialogKind) */
  open?: string;
}

export const HELP_TOPICS: HelpTopic[] = [
  // Start
  { id: 'start', title: 'Start a workbook', area: 'Start', words: 'new blank begin create', steps: ['On the start screen pick Blank workbook, Open a file, or one of the sample workbooks.', 'Type in any cell, or drag a file onto the window.'], keys: 'Ctrl + O' },
  { id: 'samples', title: 'Try a sample workbook', area: 'Start', words: 'example demo sales hr people finance budget inventory stock practice', steps: ['On the start screen, under Sample workbooks, pick Sales, People (HR), Finance or Inventory.', 'Each one is made on your device with related tables, measures and a dashboard.'], say: ['open the HR sample', 'load the sample workbook for inventory'] },
  { id: 'tour', title: 'Take the guided tour', area: 'Start', words: 'walkthrough intro introduction tutorial onboarding first time', steps: ['The tour runs the first time you open a workbook. Skip it any time.', 'Run it again from Help, Guided tour, or type the sentence below.'], say: ['start the tour'], open: 'tour' },
  { id: 'palette', title: 'Find any command', area: 'Start', words: 'search command palette run anything', steps: ['Press Ctrl + Shift + P, or click the search box at the top.', 'Type what you want to do. If nothing matches, it asks your data instead.'], keys: 'Ctrl + Shift + P' },
  { id: 'shortcuts', title: 'Keyboard shortcuts', area: 'Start', words: 'keys hotkeys keyboard cheat sheet change customise customize remap rebind accessibility screen reader', steps: ['Press F1 or Ctrl + / to see every shortcut, with a search box.', 'Under App commands, choose Change next to a command and press the keys you want. Your keys are remembered on this device; Reset puts the default back.', 'Alt + Shift + 1 to 6 jump between Sheets, Data, Pivots, Analytics, Report and Code. F6 moves between the views bar, the top bar, the ribbon, the sheet and the sheet tabs.'], say: ['show keyboard shortcuts'], keys: 'F1 or Ctrl + /', open: 'shortcuts' },
  { id: 'undo', title: 'Undo and the history panel', area: 'Start', words: 'undo redo history back revert mistake steps', steps: ['Press Ctrl + Z to undo and Ctrl + Y to redo.', 'Open the undo history to see every step and jump back to any point in one click.'], say: ['show the undo history'], keys: 'Ctrl + Z / Ctrl + Y', open: 'history' },
  // Sheets
  { id: 'formulas', title: 'Write a formula', area: 'Sheets', words: 'function excel calculate sum xlookup', steps: ['Type = in a cell, then the formula, e.g. =SUM(B2:B20).', 'Press Shift + F3 or use Insert function to browse more than 500 functions.'], keys: '=' },
  { id: 'table', title: 'Make a table', area: 'Sheets', words: 'format as table range structured', steps: ['Select the data, including the headings.', 'Press Ctrl + T, or Insert, Table.'], keys: 'Ctrl + T' },
  { id: 'sort', title: 'Sort rows', area: 'Sheets', words: 'order ascending descending largest smallest', steps: ['Click a cell in the column.', 'Use Data, Sort, or say it in English.'], say: ['sort by Amount descending'] },
  { id: 'filter', title: 'Filter rows', area: 'Sheets', words: 'only show hide rows where', steps: ['Press Ctrl + Shift + L to add filter buttons to the headings.', 'Pick the values to keep, or say it in English.'], say: ['show only North rows'], keys: 'Ctrl + Shift + L' },
  { id: 'copy-rows', title: 'Copy matching rows to a new sheet', area: 'Sheets', words: 'extract subset split separate tab', steps: ['Say which rows and the new sheet name. The original sheet is never changed.'], say: ['copy rows where Status is Done to a new sheet called Finished'] },
  { id: 'highlight', title: 'Highlight cells', area: 'Sheets', words: 'conditional formatting colour color rules', steps: ['Home, Conditional formatting, then a rule. Or say it.'], say: ['highlight everything above 500 Amount in green'] },
  { id: 'duplicates', title: 'Remove duplicates', area: 'Sheets', words: 'dedupe unique repeated', steps: ['Data, Remove duplicates, then pick the columns that must match.'], say: ['take out duplicates'] },
  { id: 'chart', title: 'Insert a chart', area: 'Sheets', words: 'graph plot bar line pie visual', steps: ['Select the data and press Alt + F1 for the recommended chart.', 'Press F11 to put the chart on its own sheet.'], keys: 'Alt + F1' },
  { id: 'pivot', title: 'Make a pivot table', area: 'Sheets', words: 'summarise summarize group crosstab', steps: ['Go to Pivots and pick New pivot.', 'Drag fields into Rows, Columns and Values.'] },
  // Data model
  { id: 'relationships', title: 'Relate tables', area: 'Data model', words: 'join link lookup keys relationship', steps: ['Go to Data model, Relationships.', 'Drag a column from one table onto the matching column of another.'] },
  { id: 'measures', title: 'Write a measure', area: 'Data model', words: 'dax calculation kpi ytd year to date', steps: ['Data model, Measures, New measure, then a DAX formula such as SUM(Sales[Amount]).', 'Or describe it and MeeBI writes the DAX.'], say: ['create a measure for total Amount'] },
  { id: 'dax', title: 'DAX functions', area: 'Data model', words: 'calculate filter all window offset index rankx topn summarizecolumns path userprincipalname', steps: ['Measures and calculated tables accept the Power BI DAX functions, including CALCULATE, window functions (WINDOW, OFFSET, INDEX, RANK), PATH functions and table functions.', 'Type a function name in the measure editor to see its help.'] },
  { id: 'hierarchies', title: 'Hierarchies and drill down', area: 'Data model', words: 'drill down up levels category subcategory country state city', steps: ['Open Data model, Model extras, Hierarchies, or say it in English.', 'Drag the hierarchy onto a chart axis, then click a bar to go down a level.'], say: ['add a hierarchy called Geography with Region, Country and City', 'find hierarchies'], open: 'modelExtras' },
  { id: 'roles', title: 'Row-level security roles', area: 'Data model', words: 'rls security permissions role view as user principal name', steps: ['Open Model extras, Roles, and add a role with a filter for a table.', 'Use View as in Reports to see the numbers the way that role sees them.'], say: ['make a role North team that only sees Region North', 'view as North team', 'stop viewing as'], open: 'modelExtras' },
  { id: 'field-parameters', title: 'Field parameters', area: 'Data model', words: 'switch pick choose field axis measure slicer', steps: ['Add a field parameter with the fields people may switch between.', 'Drag it onto a chart. A picker on the chart switches the field.'], say: ['add a field parameter called Breakdown for Region and Product'], open: 'modelExtras' },
  { id: 'perspectives', title: 'Perspectives', area: 'Data model', words: 'subset view audience field list tables', steps: ['Add a perspective with the tables a group needs.', 'Pick it above the field list to see only those fields.'], say: ['create a perspective Sales team with the Sales table'], open: 'modelExtras' },
  { id: 'folders', title: 'Display folders', area: 'Data model', words: 'group organise organize fields measures folder', steps: ['Put columns and measures into folders so the field list stays tidy.'], say: ['put Amount in the folder Money'] },
  { id: 'calc-tables', title: 'Calculated tables', area: 'Data model', words: 'dax table summarize summarizecolumns topn distinct new table', steps: ['Model extras, Calculated tables, then a DAX table formula.', 'The table is written to its own sheet. Work it out again when the data changes.'], say: ['add a calculated table Region totals = SUMMARIZECOLUMNS(Sales[Region], "Total", SUM(Sales[Amount]))', 'refresh the calculated tables'], open: 'modelExtras' },
  // Analytics
  { id: 'dashboards', title: 'Build a dashboard', area: 'Analytics', words: 'report recommend auto visual page', steps: ['Go to Analytics and pick Recommend dashboards, or Autopilot to do it all in one click.', 'Drag fields onto the page and resize visuals.'] },
  { id: 'paginated', title: 'Print a paginated report', area: 'Analytics', words: 'report builder pages print pdf subtotal group matrix header footer page numbers', steps: ['Insert, Paginated report (or Page Layout, Paginated report).', 'Pick a table, then Table (every row) or Matrix (totals by group, with measures and an across field). Add row groups for headings and subtotals.', 'Set the page header and footer; &[Page] of &[Pages] numbers the pages. Column headings repeat on every page.', 'Save report keeps it in the workbook. Print / Save as PDF prints it.'], open: 'paginated' },
  { id: 'pdf-data', title: 'Get a table from a PDF', area: 'Data model', words: 'pdf import extract table statement invoice', steps: ['Data, From PDF, then pick the file.', 'MeeBI lines up the PDF\'s text into rows and columns and lists every table it finds. Pick one and check the preview.', 'Load puts it in a table; Transform data opens the query editor first. Scanned PDFs have no text to read.'] },
  { id: 'smartart', title: 'Draw a SmartArt diagram', area: 'Sheets', words: 'diagram org chart organisation hierarchy process cycle list flow', steps: ['Insert, SmartArt, then List, Process, Cycle or Hierarchy.', 'Type one item per line. Tab moves an item a level down (for the hierarchy, a level down the chart).', 'Change the layout and colours from the small toolbar on the diagram.'] },
  { id: 'camera', title: 'Insert a linked picture (camera)', area: 'Sheets', words: 'camera linked picture snapshot live image range dashboard', steps: ['Insert, Camera, then type the cells to picture (another sheet is fine, like Summary!A1:D8).', 'The picture changes whenever those cells change. Double-click it to go to the cells.'] },
  { id: 'cross-filter', title: 'Cross-filter and slicers', area: 'Analytics', words: 'click filter interact slicer', steps: ['Click a bar or a slice to filter the rest of the page.', 'Add a slicer to filter by a column.'] },
  { id: 'view-as', title: 'View a report as a role', area: 'Analytics', words: 'rls test security role user', steps: ['In Analytics, pick a role in View as.', 'For roles that use the viewer\'s email, type the email too. Pick No role to see everything again.'], say: ['view as North team'] },
  { id: 'export-report', title: 'Export a report', area: 'Analytics', words: 'pdf png power bi pbip download', steps: ['In Analytics use Export for PDF, PNG or a Power BI project.'] },
  // Automate
  { id: 'automations', title: 'Automations', area: 'Automate', words: 'trigger when workbook opens timer button schedule rule workflow power automate apps script', steps: ['Open Automations from the command palette or say what should happen.', 'Pick a trigger (workbook opens, a cell or column changes, a query you refresh, a button, every few minutes) and the steps.', 'Turn each one on or off, run it now, and read the run log. Data only refreshes when you put a refresh step in an automation.'], say: ['when Status changes to Done, copy the row to Archive', 'every 30 minutes, send me a reminder to check stock', 'open my automations'], open: 'automations' },
  { id: 'button', title: 'A button on the sheet', area: 'Automate', words: 'click run button macro', steps: ['Say what the button should do. It appears beside your data; click it to run the steps.'], say: ['add a button called Archive done that copies rows where Status is Done to Archive'] },
  { id: 'export-auto', title: 'Export on a schedule', area: 'Automate', words: 'pdf csv excel xlsx folder save backup', steps: ['Add an export step to an automation. In the desktop app it saves into the folder you name; on the web it downloads.'], say: ['every 60 minutes, export a csv'] },
  { id: 'macros', title: 'Macros', area: 'Automate', words: 'script record vba javascript python', steps: ['Developer, Macros: record your steps, write JavaScript or Python, or describe the steps in English.', 'Give a macro a shortcut to run it with the keyboard.'] },
  { id: 'english', title: 'Plain English commands', area: 'Ask and English', words: 'natural language say type words sentence', steps: ['Open Macros, English, and type what you want, one step per line.', 'Read the steps MeeBI understood, then run them. Each one can be undone.'], say: ['sort by Amount descending'] },
  { id: 'ask', title: 'Ask your data', area: 'Ask and English', words: 'question chart nlq answer why', steps: ['Click Ask and type a question such as total Amount by Region.', 'You get an answer and a chart you can add to a report.'] },
  { id: 'help-search', title: 'Search the help', area: 'Ask and English', words: 'how do i help centre center guide', steps: ['Press the Help button or type how do I and the task.'], say: ['how do I make a pivot table'], open: 'help' },
  // Files
  { id: 'open', title: 'Open and import files', area: 'Files', words: 'excel csv xlsx parquet json import', steps: ['Press Ctrl + O or drag a file onto the window.', 'Excel, CSV, Parquet and .meebi files open. Huge files open in Big data.'], keys: 'Ctrl + O' },
  { id: 'save', title: 'Save and export', area: 'Files', words: 'download xlsx csv meebi backup', steps: ['Press Ctrl + S to save a .meebi file. Use File, Export for Excel or CSV.'], keys: 'Ctrl + S' },
  { id: 'backup', title: 'Back up, restore and recover work', area: 'Files', words: 'backup back up restore recover crash autosave lost work folder usb onedrive storage offline', steps: ['Every change is autosaved on this device. If MeeBI closes unexpectedly, the start screen offers to recover the workbook.', 'Use Backups on the start screen (or Settings) to save one file with every workbook, restore it on any computer, or back up to a folder every day.'] },
  { id: 'get-data', title: 'Get data from databases and the web', area: 'Files', words: 'connector sql api web link google sheets refresh query', steps: ['Use Get data to connect a source. It refreshes only when you click Refresh.'] },
  // Accessibility
  { id: 'contrast', title: 'High contrast', area: 'Accessibility', words: 'contrast colours colors vision low vision theme accessibility', steps: ['Turn on high contrast from Help, or say it. It stays on for this device.'], say: ['turn on high contrast', 'turn off high contrast'] },
  { id: 'keyboard', title: 'Use MeeBI with the keyboard', area: 'Accessibility', words: 'screen reader tab focus arrow keys menus accessibility', steps: ['Tab moves between controls and stays inside an open dialog. Esc closes it.', 'In a menu, the arrow keys move between items and Enter picks one.'] },
];

/** Topics that match a search, best first. Every word must appear somewhere in the topic. */
export function searchHelp(query: string, topics: HelpTopic[] = HELP_TOPICS): HelpTopic[] {
  const words = query.toLowerCase().replace(/^(?:how\s+(?:do|can|would)\s+i|help\s+(?:me\s+)?(?:with|on)?|what\s+is|show\s+me)\s+/i, '').replace(/[?.!,]/g, ' ').split(/\s+/)
    .filter(w => w && !STOP.has(w));
  if (!words.length) return topics;
  const scored = topics.map(t => {
    const title = t.title.toLowerCase(), body = `${t.words} ${t.area} ${t.steps.join(' ')} ${(t.say ?? []).join(' ')}`.toLowerCase();
    let score = 0, hits = 0;
    for (const w of words) {
      const stem = w.length > 4 ? w.replace(/(?:ing|es|s|ed)$/, '') : w;
      if (title.includes(stem)) { score += 5; hits++; } else if (t.words.toLowerCase().includes(stem)) { score += 3; hits++; } else if (body.includes(stem)) { score += 1; hits++; }
    }
    return { t, score, hits };
  }).filter(x => x.hits > 0 && x.hits >= Math.ceil(words.length / 2));
  return scored.sort((a, b) => b.hits - a.hits || b.score - a.score).map(x => x.t);
}

const STOP = new Set(['a', 'an', 'the', 'to', 'i', 'my', 'do', 'how', 'can', 'of', 'in', 'on', 'for', 'and', 'or', 'with', 'is', 'it', 'me', 'make', 'add', 'use']);
