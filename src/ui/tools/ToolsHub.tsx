import { useState, type ReactNode } from 'react';
import { BarChart3, Bug, ClipboardPaste, FileDiff, GitCompareArrows, ImagePlus, Languages, Paintbrush, Sigma, Wand2 } from 'lucide-react';
import { Modal, Btn, cx } from '../common';
import { ReconcileTool } from './ReconcileTool';
import { ImageTool } from './ImageTool';
import { AnalyzeTool, EnglishFormulaTool, FixerTool, FormatTool, FormulaDebugTool, TranslateTool, VersionCompareTool } from './OtherTools';
import { ToolHead } from './shared';

export type ToolId = 'reconcile' | 'image' | 'fixer' | 'debug' | 'format' | 'english' | 'analyze' | 'versions' | 'paste' | 'translate';

export const TOOLS: { id: ToolId; label: string; short: string; icon: ReactNode }[] = [
  { id: 'reconcile', label: 'File Reconciliation', short: 'Compare files, columns, rows or sheets: missing, duplicate and mismatched items', icon: <GitCompareArrows className="h-4 w-4" /> },
  { id: 'image', label: 'Image / Screenshot to Excel', short: 'Photo or screenshot of a table to an editable sheet, with OCR', icon: <ImagePlus className="h-4 w-4" /> },
  { id: 'fixer', label: 'AI Excel & Data Fixer', short: 'Clean messy data, remove duplicates, correct errors', icon: <Wand2 className="h-4 w-4" /> },
  { id: 'debug', label: 'Formula Debugger', short: 'Find formula errors and get corrections', icon: <Bug className="h-4 w-4" /> },
  { id: 'format', label: 'Automatic Formatting', short: 'Organise and format a sheet in one click', icon: <Paintbrush className="h-4 w-4" /> },
  { id: 'english', label: 'English to Formula', short: 'Plain words in, Excel formula out', icon: <Sigma className="h-4 w-4" /> },
  { id: 'analyze', label: 'Data Analyzer', short: 'A plain-English summary of any spreadsheet', icon: <BarChart3 className="h-4 w-4" /> },
  { id: 'versions', label: 'Version Comparison', short: 'What changed between two versions of a workbook', icon: <FileDiff className="h-4 w-4" /> },
  { id: 'paste', label: 'Smart Paste Repair', short: 'Badly copied text into a proper table', icon: <ClipboardPaste className="h-4 w-4" /> },
  { id: 'translate', label: 'Format Translator', short: 'CSV, JSON, XML, TSV, HTML, SQL, Markdown and more', icon: <Languages className="h-4 w-4" /> },
];

export function ToolsHub({ initial = 'reconcile', onClose, onOpenPaste }: { initial?: ToolId; onClose: () => void; onOpenPaste: () => void }) {
  const [tool, setTool] = useState<ToolId>(initial);
  const cur = TOOLS.find(t => t.id === tool)!;
  return (
    <Modal width={1180} onClose={onClose} title={<span className="flex items-center gap-2">Excel tools <span className="text-xs font-normal text-slate-500">· {cur.label}</span></span>}>
      <div className="flex min-h-[28rem] flex-col gap-3 md:flex-row">
        <nav aria-label="Excel tools" className="flex shrink-0 gap-1 overflow-x-auto md:w-56 md:flex-col md:overflow-visible">
          {TOOLS.map(t => (
            <button key={t.id} type="button" onClick={() => setTool(t.id)} aria-current={tool === t.id ? 'page' : undefined} title={t.short}
              className={cx('flex shrink-0 items-center gap-2 whitespace-nowrap rounded-lg px-3 py-2 text-left text-sm', tool === t.id ? 'bg-blue-600 text-white shadow-sm' : 'text-slate-700 hover:bg-slate-100')}>
              {t.icon}{t.label}
            </button>
          ))}
        </nav>
        <div className="min-w-0 flex-1 md:max-h-[72vh] md:overflow-y-auto md:pr-1">
          {tool === 'reconcile' && <ReconcileTool />}
          {tool === 'image' && <ImageTool onOpenPaste={onOpenPaste} onDone={onClose} />}
          {tool === 'fixer' && <FixerTool />}
          {tool === 'debug' && <FormulaDebugTool onClose={onClose} />}
          {tool === 'format' && <FormatTool onClose={onClose} />}
          {tool === 'english' && <EnglishFormulaTool />}
          {tool === 'analyze' && <AnalyzeTool />}
          {tool === 'versions' && <VersionCompareTool />}
          {tool === 'translate' && <TranslateTool />}
          {tool === 'paste' && (
            <div>
              <ToolHead title="Smart Paste Repair" text="Paste text that came out wrong (a table with one cell per line, a web table, an email list, columns lined up with spaces) and get a proper table." />
              <ul className="mb-3 list-disc space-y-1 pl-5 text-sm text-slate-700">
                <li>Rebuilds tables where every cell arrived on its own line, even when empty cells were dropped or long cells wrapped.</li>
                <li>Keeps merged headings, titles and dates above the table, and reads web tables cell for cell.</li>
                <li>If it cannot tell which row holds the column names, it asks you instead of guessing.</li>
                <li>Pasting into a sheet with Ctrl+V gives the same repair for text with one cell per line.</li>
              </ul>
              <Btn variant="primary" onClick={onOpenPaste}><ClipboardPaste className="h-4 w-4" />Open Paste Data</Btn>
            </div>
          )}
        </div>
      </div>
    </Modal>
  );
}
