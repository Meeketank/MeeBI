import { useState, useMemo, useEffect } from 'react';
import { useUi } from '../../store/ui';
import { ScanText, ClipboardPaste, Sparkles, CheckCircle2, ArrowRight, Table, X, AlertCircle } from 'lucide-react';
import { Modal, Btn, TextInput, Checkbox } from '../common';
import { useStore } from '../../store/store';
import { parsePastedData, createWorkbookFromPastedData, addSheetFromPastedData, type ParsedTableData } from '../../io/pasteParser';
import { autopilot } from '../insights/Automation';

// Samples to try. The people and figures are made up.
const SAMPLE_EMAIL_ROLES = `Dear Students,
Please find below the shortlist:

Name of the candidate

Role Applied
Preference 1

Asha Verma

Associate Consultant - Analytics

Rohan Mehta

Associate Consultant - Risk Consulting

Neha Kapoor

Associate Consultant - Tech Consulting

Vikram Rao

Associate Consultant - Analytics

Thanks & Regards,
Placement Committee`;

const SAMPLE_ASSESSMENT_LIST = `Profile 1 - Online Assessment Shortlist
Asha Verma
Rohan Mehta
Neha Kapoor
Vikram Rao
Priya Nair
Arjun Iyer
Kavya Menon
Siddharth Joshi`;

const SAMPLE_CSV = `Region,Product,Units,Revenue
North,Laptop,12,"1,44,000"
South,Phone,30,"₹4,50,000"
East,Tablet,8,96000
West,Laptop,15,"1,80,000"`;

export function PasteDataDialog({ onClose, initialText, initialHtml, onImage }: { onClose: () => void; initialText?: string; initialHtml?: string; onImage?: () => void }) {
  const [text, setText] = useState(initialText || '');
  const [customSheetName, setCustomSheetName] = useState<string>('');
  const [customHeaders, setCustomHeaders] = useState<string[]>([]);
  const [makeTable, setMakeTable] = useState(true);
  const [includeProfileCol, setIncludeProfileCol] = useState(false);
  const [clipError, setClipError] = useState<string | null>(null);
  // the clipboard's HTML keeps a copied table's cells exactly; the plain text is only a fallback
  const [html, setHtml] = useState(/<table\b/i.test(initialHtml ?? '') ? initialHtml! : '');
  const [chosen, setChosen] = useState<number | null>(null);

  const started = useStore(s => s.started);

  // Parse whenever text changes
  const base = useMemo<ParsedTableData>(() => parsePastedData(text, html), [text, html]);
  useEffect(() => setChosen(null), [text, html]);
  // when the text can be read more than one way, the person's pick wins; the best guess is shown until then
  const parsed = base.choices && chosen !== null ? { ...base.choices[chosen].result, question: undefined, choices: undefined } : base;

  // Keep sheet name and headers in sync when parsed data changes
  useEffect(() => {
    if (parsed.rowCount > 0) {
      setCustomSheetName(parsed.sheetName);
      setCustomHeaders(parsed.headers);
      if (parsed.detectedFormat === 'Profile Shortlist' && parsed.title) {
        setIncludeProfileCol(false);
      }
    } else {
      setCustomHeaders([]);
    }
  }, [parsed]);

  const activeHeaders = customHeaders.length === parsed.headers.length ? customHeaders : parsed.headers;

  const handlePasteClipboard = async () => {
    setClipError(null);
    try {
      if (navigator.clipboard?.readText) {
        let rich = '';
        try {
          for (const item of await navigator.clipboard.read()) if (item.types.includes('text/html')) rich = await (await item.getType('text/html')).text();
        } catch { /* only plain text is readable */ }
        const clipText = await navigator.clipboard.readText();
        if (clipText?.trim() || rich) {
          setHtml(/<table\b/i.test(rich) ? rich : '');
          setText(clipText);
          return;
        }
      }
      setClipError('Clipboard was empty or inaccessible. Please press Ctrl+V inside the text box.');
    } catch {
      setClipError('Could not access clipboard automatically. Please press Ctrl+V inside the text box.');
    }
  };

  const handleApply = () => {
    if (parsed.rowCount === 0) return;

    let finalHeaders = activeHeaders.map((h, i) => h.trim() || `Column ${i + 1}`);
    let finalRows = parsed.rows;

    // If user wants to include profile column for single profile
    if (includeProfileCol && parsed.detectedFormat === 'Profile Shortlist' && finalHeaders.length === 1) {
      finalHeaders = [finalHeaders[0], 'Profile / Category'];
      finalRows = parsed.rows.map(r => [r[0], parsed.title]);
    }

    const payload: ParsedTableData = {
      ...parsed,
      headers: finalHeaders,
      rows: finalRows,
      sheetName: customSheetName.trim() || parsed.sheetName || 'Data',
      tableName: (customSheetName.trim() || parsed.tableName || 'Shortlist').replace(/[^a-zA-Z0-9_]/g, '') || 'Shortlist'
    };

    if (!started) {
      // Create new workbook
      const wb = createWorkbookFromPastedData(payload, { table: makeTable });
      useStore.getState().openWorkbook(wb, `Loaded pasted data: ${payload.rowCount} rows into "${payload.sheetName}".`);
      useStore.getState().setView('sheet');
      useStore.getState().toast(
        `Created sheet "${payload.sheetName}" with ${payload.rowCount} rows! Table ready for analysis.`,
        'success',
        { label: 'Autopilot Insights', run: () => autopilot() }
      );
    } else {
      // Add sheet to current workbook
      const currentWb = useStore.getState().wb;
      const { wb: nextWb, sheetId } = addSheetFromPastedData(currentWb, payload, { table: makeTable });
      useStore.getState().commit(`Paste data (${payload.sheetName})`, () => nextWb);
      useStore.getState().setActiveSheet(sheetId);
      useStore.getState().setView('sheet');
      useStore.getState().toast(
        `Added sheet "${payload.sheetName}" with ${payload.rowCount} rows!`,
        'success',
        { label: 'Autopilot Insights', run: () => autopilot() }
      );
    }

    onClose();
  };

  const lineCount = text ? text.split('\n').filter(l => l.trim()).length : 0;

  return (
    <Modal
      title={
        <div className="flex items-center gap-2.5">
          <span className="flex h-8 w-8 items-center justify-center rounded-lg bg-blue-600 text-white shadow-sm shadow-blue-500/20">
            <ClipboardPaste className="h-4.5 w-4.5" />
          </span>
          <div>
            <div className="text-base font-semibold text-slate-900 leading-tight">Paste Data into Sheet</div>
            <div className="text-xs text-slate-500">Transform unformatted email shortlists, copied tables, or lists into a clean spreadsheet</div>
          </div>
        </div>
      }
      onClose={onClose}
      width={780}
      footer={
        <div className="flex w-full flex-wrap items-center justify-between gap-x-3 gap-y-2">
          <div className="min-w-0 text-xs text-slate-500">
            {parsed.rowCount > 0 ? (
              <span className="font-medium text-emerald-700">✓ Ready to load {parsed.rowCount} rows across {parsed.colCount} columns</span>
            ) : (
              <span>Paste or type data above to preview</span>
            )}
          </div>
          <div className="ml-auto flex items-center gap-2">
            <Btn onClick={onClose}>Cancel</Btn>
            <Btn
              variant="primary"
              disabled={parsed.rowCount === 0}
              onClick={handleApply}
              className="bg-blue-600 hover:bg-blue-700 text-white shadow-sm"
            >
              <Table className="h-4 w-4" />
              {started ? 'Add to Workbook' : 'Create Sheet & Analyze'}
              <ArrowRight className="h-4 w-4 ml-0.5" />
            </Btn>
          </div>
        </div>
      }
    >
      <div className="space-y-4">
        {/* Quick action bar */}
        <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
          <div className="flex flex-wrap items-center gap-1.5">
            <button
              type="button"
              onClick={handlePasteClipboard}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-2.5 py-1 font-medium text-slate-700 shadow-sm hover:bg-slate-50 active:bg-slate-100"
            >
              <ClipboardPaste className="h-3.5 w-3.5 text-blue-600" />
              Paste from clipboard
            </button>
            <button
              type="button"
              onClick={() => { if (onImage) onImage(); else { onClose(); useUi.getState().open('excelTools', { tool: 'image' }); } }}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-2.5 py-1 font-medium text-slate-700 shadow-sm hover:bg-slate-50 active:bg-slate-100"
            >
              <ScanText className="h-3.5 w-3.5 text-emerald-600" />
              From a picture or camera
            </button>
            <span className="text-slate-300">|</span>
            <span className="text-slate-500 font-medium">Try samples:</span>
            <button
              type="button"
              onClick={() => setText(SAMPLE_EMAIL_ROLES)}
              className="rounded-md bg-blue-50 px-2 py-1 font-medium text-blue-700 hover:bg-blue-100"
            >
              Email Shortlist with Roles
            </button>
            <button
              type="button"
              onClick={() => setText(SAMPLE_ASSESSMENT_LIST)}
              className="rounded-md bg-violet-50 px-2 py-1 font-medium text-violet-700 hover:bg-violet-100"
            >
              Assessment List
            </button>
            <button
              type="button"
              onClick={() => setText(SAMPLE_CSV)}
              className="rounded-md bg-emerald-50 px-2 py-1 font-medium text-emerald-700 hover:bg-emerald-100"
            >
              Sales CSV
            </button>
          </div>
          {text && (
            <button
              type="button"
              onClick={() => setText('')}
              className="text-slate-400 hover:text-red-600 font-medium flex items-center gap-1"
            >
              <X className="h-3.5 w-3.5" /> Clear
            </button>
          )}
        </div>

        {clipError && (
          <div className="flex items-center gap-2 rounded-lg bg-amber-50 border border-amber-200 px-3 py-2 text-xs text-amber-800">
            <AlertCircle className="h-4 w-4 shrink-0 text-amber-600" />
            <span>{clipError}</span>
          </div>
        )}

        {/* Textarea input */}
        <div className="relative">
          <textarea
            value={text}
            onChange={e => { setText(e.target.value); setHtml(''); }}
            onPaste={e => {
              const h = e.clipboardData.getData('text/html');
              if (/<table\b/i.test(h)) { e.preventDefault(); setText(e.clipboardData.getData('text/plain')); setHtml(h); }
            }}
            placeholder="Paste your data here (Ctrl+V)...&#10;&#10;Examples:&#10;• Email shortlists with repeated headers and roles&#10;• Profile assessment candidate lists&#10;• Tables copied from web pages or emails (tabs/spaces)&#10;• CSV, key-value pairs, or dash-separated lists"
            rows={7}
            className="w-full rounded-xl border border-slate-300 bg-slate-50/50 p-3 font-mono text-xs text-slate-800 placeholder:text-slate-400 focus:border-blue-500 focus:bg-white focus:outline-none focus:ring-2 focus:ring-blue-500/20"
          />
          {lineCount > 0 && (
            <span className="absolute bottom-2.5 right-3 rounded bg-white/90 px-1.5 py-0.5 text-[10px] font-medium text-slate-500 shadow-xs border border-slate-200">
              {lineCount} lines pasted
            </span>
          )}
        </div>

        {base.question && base.choices && (
          <div role="group" aria-label={base.question} className="rounded-xl border border-amber-300 bg-amber-50 p-3">
            <div className="mb-2 text-xs font-semibold text-amber-900">{base.question} Pick one and the preview below updates.</div>
            <div className="grid gap-2 sm:grid-cols-2">
              {base.choices.map((c, i) => {
                const on = (chosen ?? 0) === i;
                return (
                  <button key={i} type="button" aria-pressed={on} onClick={() => setChosen(i)}
                    className={`rounded-lg border px-3 py-2 text-left text-xs ${on ? 'border-blue-600 bg-white ring-2 ring-blue-500/30' : 'border-amber-200 bg-white/70 hover:bg-white'}`}>
                    <div className="font-semibold text-slate-800">{c.label}{i === 0 ? ' (best guess)' : ''}</div>
                    <div className="mt-0.5 truncate text-slate-500">{c.detail}</div>
                  </button>
                );
              })}
            </div>
          </div>
        )}

        {/* Parse Detection & Configuration Banner */}
        {parsed.rowCount > 0 && (
          <div className="rounded-xl border border-blue-200/80 bg-gradient-to-r from-blue-50/70 via-indigo-50/40 to-slate-50 p-3.5 shadow-xs">
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-blue-200/50 pb-2.5">
              <div className="flex items-center gap-2">
                <span className="flex h-6 w-6 items-center justify-center rounded-full bg-blue-600 text-white shadow-xs">
                  <Sparkles className="h-3.5 w-3.5" />
                </span>
                <div>
                  <span className="text-xs font-semibold text-blue-950">Detected format: </span>
                  <span className="inline-flex items-center rounded-md bg-blue-100 px-2 py-0.5 text-xs font-semibold text-blue-800">
                    {parsed.detectedFormat}
                  </span>
                </div>
              </div>
              <div className="flex items-center gap-2 text-xs font-medium text-slate-600">
                <span className="inline-flex items-center gap-1 rounded bg-white px-2 py-0.5 border border-slate-200 shadow-2xs">
                  <CheckCircle2 className="h-3.5 w-3.5 text-emerald-600" />
                  <b>{parsed.rowCount}</b> rows
                </span>
                <span className="inline-flex items-center gap-1 rounded bg-white px-2 py-0.5 border border-slate-200 shadow-2xs">
                  <b>{activeHeaders.length}</b> columns
                </span>
              </div>
            </div>

            {/* Customization controls */}
            <div className="mt-3 grid gap-3 sm:grid-cols-2">
              <div>
                <label className="mb-1 block text-[11px] font-medium uppercase tracking-wide text-slate-600">Sheet name</label>
                <TextInput
                  value={customSheetName}
                  onChange={e => setCustomSheetName(e.target.value)}
                  className="h-7 text-xs bg-white"
                  placeholder="Sheet name"
                />
              </div>
              <div className="flex flex-col justify-end space-y-1.5 text-xs text-slate-700">
                <Checkbox
                  checked={makeTable}
                  onChange={setMakeTable}
                  label="Create formatted table (filters, sorting & banding)"
                />
                {parsed.detectedFormat === 'Profile Shortlist' && parsed.title && (
                  <Checkbox
                    checked={includeProfileCol}
                    onChange={setIncludeProfileCol}
                    label="Include 'Profile / Category' column"
                  />
                )}
              </div>
            </div>
          </div>
        )}

        {/* Live Preview Table */}
        {parsed.rowCount > 0 && (
          <div className="space-y-1.5">
            <div className="flex items-center justify-between text-xs text-slate-600">
              <span className="font-semibold text-slate-800">Live Table Preview</span>
              <span className="text-[11px] text-slate-500">Showing first {Math.min(parsed.rows.length, 8)} of {parsed.rowCount} rows · Click header to rename</span>
            </div>
            <div className="max-h-56 overflow-auto rounded-lg border border-slate-200 bg-white shadow-xs">
              <table className="w-full border-collapse text-left text-xs">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-100/90 text-slate-700 sticky top-0 z-10">
                    <th className="w-10 px-2 py-1.5 text-center font-mono text-[10px] text-slate-400">#</th>
                    {activeHeaders.map((h, i) => (
                      <th key={i} className="border-l border-slate-200 px-3 py-1.5 font-semibold text-slate-800">
                        <input
                          type="text"
                          value={h}
                          onChange={e => {
                            const next = [...activeHeaders];
                            next[i] = e.target.value;
                            setCustomHeaders(next);
                          }}
                          className="w-full bg-transparent font-semibold text-slate-800 focus:bg-white focus:outline-none focus:ring-1 focus:ring-blue-500 rounded px-1 -mx-1"
                          title="Click to rename header"
                        />
                      </th>
                    ))}
                    {includeProfileCol && parsed.detectedFormat === 'Profile Shortlist' && activeHeaders.length === 1 && (
                      <th className="border-l border-slate-200 px-3 py-1.5 font-semibold text-slate-800">
                        Profile / Category
                      </th>
                    )}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {parsed.rows.slice(0, 10).map((row, rIdx) => (
                    <tr key={rIdx} className={rIdx % 2 === 1 ? 'bg-slate-50/60' : 'bg-white'}>
                      <td className="px-2 py-1.5 text-center font-mono text-[10px] text-slate-400 select-none">
                        {rIdx + 1}
                      </td>
                      {row.map((cell, cIdx) => (
                        <td key={cIdx} className="border-l border-slate-100 px-3 py-1.5 text-slate-800 truncate max-w-xs">
                          {cell === null || cell === undefined ? (
                            <span className="text-slate-300 italic font-mono text-[10px]">empty</span>
                          ) : (
                            String(cell)
                          )}
                        </td>
                      ))}
                      {includeProfileCol && parsed.detectedFormat === 'Profile Shortlist' && activeHeaders.length === 1 && (
                        <td className="border-l border-slate-100 px-3 py-1.5 text-slate-600 truncate max-w-xs font-medium">
                          {parsed.title}
                        </td>
                      )}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </div>
    </Modal>
  );
}
