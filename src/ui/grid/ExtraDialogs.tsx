import { useEffect, useMemo, useState } from 'react';
import { AutopilotAskDialog } from '../insights/AutopilotPanel';
import { PluginManager } from '../labs/PluginManager';
import type { AddonId } from '../../engine/finance/addonRegistry';
import { Plus, Trash2, Play, Circle, Square, Keyboard } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { Modal, Btn, TextInput, TextArea, Select, Field, Checkbox, cx, dateStamp } from '../common';
import { rangeToA1, parseRange, quoteSheetName, newId } from '../../engine/address';
import { namesFromSelection } from '../../engine/workbook';
import { parse } from '../../engine/formula/parser';
import { validationAt, listOptions, errorStyleOf } from '../../engine/validation';
import type { DataValidation, ValidationRule, NamedRange, Macro } from '../../engine/types';
import { runMacro, MACRO_API_DOC, type MacroResult } from '../../macros/runtime';
import { recordedJs, recordedPython } from '../../macros/recorded';
import { usePython, warmPython, stopPython } from '../../python/run';
import { PY_API_DOC, PY_SAMPLES } from '../../python/docs';
import { translateEnglish } from '../../macros/english';
import { PrepReportView, isPrepOutput } from '../data/PrepReportView';
import { askAssist } from '../../macros/assist';
import { isBusinessQuestion } from '../../engine/analyst';
import { blockHeaders, blockValues } from '../../macros/block';
import { askConfirm } from '../ask';
import { PowerQueryDialog } from '../data/PowerQuery';
import { VersionsDialog, ExplainDialog, AskDialog } from '../insights/Insights';
import { PrintPreviewDialog } from './SheetPrint';
import { RecommendDialog } from '../report/Recommend';
import { InsightsDialog } from '../insights/AutoInsights';
import { AnomalyDialog } from '../insights/AnomalyScan';
import { DoctorDialog, AlertsDialog, WebDataDialog, WebAutoRefresh } from '../insights/Automation';
import { AutoSheetDialog } from '../insights/AutoSheet';
import { CommandPalette } from '../shell/CommandPalette';
import { ExchangeRatesDialog } from './CurrencyDialog';
import { GetDataDialog, QueriesDialog } from '../data/GetData';
import { QueryEditor } from '../data/QueryEditor';
import { BigDataDialog } from '../data/BigData';
import { ToolsHub, type ToolId } from '../tools/ToolsHub';
import { LabsHub } from '../labs/LabsHub';
import { PasteDataDialog } from '../data/PasteDataDialog';
import { WorkbookDocDialog } from '../data/WorkbookDocDialog';
import { ImportReportDialog } from '../data/ImportReportDialog';
import { PaginatedReportDialog } from '../report/PaginatedReport';
import type { SavedQuery } from '../../engine/queries';
import { EvaluateDialog, WatchWindow } from './ExcelTools';
import { DaxEnglishDialog } from '../data/DaxEnglish';
import { SubtotalDialog, ConsolidateDialog, ForecastSheetDialog } from './DataWizards';
import { ProtectSheetDialog, ProtectWorkbookDialog, AllowEditRangesDialog, UnlockRangeDialog, FilterViewsDialog } from './ProtectionDialogs';
import { CustomViewsDialog, AccessibilityPane } from './SheetViewTools';
import { CompareDialog } from './CompareDialog';
import { DerivedKpiDialog } from '../data/DerivedKpiDialog';
import { FullReportDossierDialog } from '../export/FullReportDossierDialog';
import { TrainCustomFormulaDialog } from '../data/TrainCustomFormulaDialog';
import { MaintenanceDialog } from '../shell/MaintenanceDialog';
import { SecurityDialog } from '../shell/SecurityCentre';

const EMPTY: never[] = [];

function ExcelToolsHost({ payload, onClose }: { payload?: { tool?: ToolId }; onClose: () => void }) {
  return <ToolsHub initial={payload?.tool} onClose={onClose} onOpenPaste={() => useUi.getState().open('pasteData')} />;
}

export function ExtraDialogs() {
  const dialog = useUi(s => s.dialog);
  return <><WebAutoRefresh /><WatchWindow />{dialog && <DialogSwitch />}</>;
}

function DialogSwitch() {
  const dialog = useUi(s => s.dialog)!;
  const close = () => useUi.getState().close();
  switch (dialog.kind) {
    case 'note': return <NoteDialog onClose={close} />;
    case 'link': return <LinkDialog onClose={close} />;
    case 'dataValidation': return <ValidationDialog onClose={close} />;
    case 'nameManager': return <NameManager onClose={close} />;
    case 'protect': return <ProtectSheetDialog onClose={close} />;
    case 'protectWorkbook': return <ProtectWorkbookDialog onClose={close} />;
    case 'allowEditRanges': return <AllowEditRangesDialog onClose={close} />;
    case 'unlockRange': return <UnlockRangeDialog onClose={close} rangeId={(dialog.payload as { rangeId: string }).rangeId} />;
    case 'filterViews': return <FilterViewsDialog onClose={close} />;
    case 'powerQuery': return <PowerQueryDialog onClose={close} initialTable={(dialog.payload as { tableId?: string } | undefined)?.tableId} />;
    case 'versions': return <VersionsDialog onClose={close} />;
    case 'explain': return <ExplainDialog onClose={close} />;
    case 'print': return <PrintPreviewDialog onClose={close} />;
    case 'recommend': return <RecommendDialog onClose={close} />;
    case 'autopilot': return <AutopilotAskDialog onClose={close} sheetIds={(dialog.payload as { sheetIds?: string[] } | undefined)?.sheetIds} />;
    case 'insights': return <InsightsDialog onClose={close} />;
    case 'doctor': return <DoctorDialog onClose={close} />;
    case 'autoSheet': return <AutoSheetDialog onClose={close} />;
    case 'palette': return <CommandPalette onClose={close} />;
    case 'alerts': return <AlertsDialog onClose={close} />;
    case 'web': return <WebDataDialog onClose={close} />;
    case 'fx': return <ExchangeRatesDialog onClose={close} />;
    case 'getData': return <GetDataDialog onClose={close} initial={(dialog.payload as { view?: Parameters<typeof GetDataDialog>[0]['initial'] } | undefined)?.view} />;
    case 'queryEditor': return <QueryEditor onClose={close} initial={(dialog.payload as { query: SavedQuery }).query} startAdvanced={(dialog.payload as { advanced?: boolean }).advanced} />;
    case 'bigData': return <BigDataDialog onClose={close} files={(dialog.payload as { files?: File[] } | undefined)?.files} />;
    case 'queries': return <QueriesDialog onClose={close} />;
    case 'anomalies': return <AnomalyDialog onClose={close} />;
    case 'ask': return <AskDialog onClose={close} initial={(dialog.payload as { q?: string } | undefined)?.q} />;
    case 'macros': return <MacroDialog onClose={close} initial={dialog.payload as MacroInitial | undefined} />;
    case 'evaluate': return <EvaluateDialog onClose={close} />;
    case 'daxEnglish': return <DaxEnglishDialog onClose={close} initial={(dialog.payload as { text?: string } | undefined)?.text} />;
    case 'subtotal': return <SubtotalDialog onClose={close} />;
    case 'consolidate': return <ConsolidateDialog onClose={close} />;
    case 'forecastSheet': return <ForecastSheetDialog onClose={close} />;
    case 'customViews': return <CustomViewsDialog onClose={close} />;
    case 'accessibility': return <AccessibilityPane onClose={close} />;
    case 'compare': return <CompareDialog onClose={close} />;
    case 'excelTools': return <ExcelToolsHost payload={dialog.payload as { tool?: ToolId } | undefined} onClose={close} />;
    case 'plugins': return <PluginManager onClose={close} focus={(dialog.payload as { focus?: AddonId } | undefined)?.focus} />;
    case 'meeLabs': return <LabsHub initial={(dialog.payload as { lab?: string } | undefined)?.lab} onClose={close} />;
    case 'pasteData': return <PasteDataDialog onClose={close} initialText={(dialog.payload as { text?: string } | undefined)?.text} />;
    case 'workbookDoc': return <WorkbookDocDialog onClose={close} format={(dialog.payload as { format?: 'xlsx' | 'pdf' | 'md' } | undefined)?.format} />;
    case 'importReport': return <ImportReportDialog onClose={close} id={(dialog.payload as { id?: string } | undefined)?.id} />;
    case 'paginated': return <PaginatedReportDialog onClose={close} reportId={(dialog.payload as { id?: string } | undefined)?.id} />;
    case 'derivedKpi': return <DerivedKpiDialog onClose={close} payload={dialog.payload} />;
    case 'fullReportDossier': return <FullReportDossierDialog onClose={close} />;
    case 'trainFormula': return <TrainCustomFormulaDialog onClose={close} />;
    case 'maintenance': return <MaintenanceDialog onClose={close} />;
    case 'security': return <SecurityDialog onClose={close} />;
    case 'settings': return <MaintenanceDialog onClose={close} initialTab="storage" />;
    case 'about': return <MaintenanceDialog onClose={close} initialTab="security" />;
    default: return null;
  }
}

function useActive() {
  const sheet = useStore(s => s.wb.sheets.find(x => x.id === s.activeSheetId) ?? s.wb.sheets[0]);
  const range = useStore.getState().selectedRange(sheet.id);
  return { sheet, range };
}

function NoteDialog({ onClose }: { onClose: () => void }) {
  const { sheet, range } = useActive();
  const key = `${range.r1}:${range.c1}`;
  const [text, setText] = useState(sheet.notes?.[key] ?? '');
  const save = () => { useStore.getState().setNote(sheet.id, range.r1, range.c1, text.trim() || null); onClose(); };
  return (
    <Modal title={`Note on ${rangeToA1({ r1: range.r1, c1: range.c1, r2: range.r1, c2: range.c1 })}`} onClose={onClose} width={420}
      footer={<>{sheet.notes?.[key] && <Btn variant="ghost" className="mr-auto text-red-600" onClick={() => { useStore.getState().setNote(sheet.id, range.r1, range.c1, null); onClose(); }}>Delete note</Btn>}<Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={save}>Save</Btn></>}>
      <textarea autoFocus rows={5} value={text} onChange={e => setText(e.target.value)} onKeyDown={e => { e.stopPropagation(); if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) save(); }}
        className="w-full rounded-md border border-slate-300 p-2 text-sm focus:border-blue-500 focus:outline-none" placeholder="Write a note for this cell…" />
      <p className="mt-1 text-xs text-slate-500">Cells with notes show a red corner; hover to read them.</p>
    </Modal>
  );
}

function LinkDialog({ onClose }: { onClose: () => void }) {
  const { sheet, range } = useActive();
  const key = `${range.r1}:${range.c1}`;
  const raw = sheet.rows[range.r1]?.[range.c1];
  const [url, setUrl] = useState(sheet.links?.[key] ?? '');
  const [label, setLabel] = useState(raw === null || raw === undefined ? '' : String(raw));
  const save = () => { useStore.getState().setLink(sheet.id, range.r1, range.c1, url.trim() || null, label); onClose(); };
  return (
    <Modal title="Insert link" onClose={onClose} width={440}
      footer={<>{sheet.links?.[key] && <Btn variant="ghost" className="mr-auto text-red-600" onClick={() => { useStore.getState().setLink(sheet.id, range.r1, range.c1, null); onClose(); }}>Remove link</Btn>}<Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={!url.trim()} onClick={save}>OK</Btn></>}>
      <div className="space-y-3">
        <Field label="Address"><TextInput autoFocus value={url} onChange={e => setUrl(e.target.value)} placeholder="https://example.com or mailto:name@example.com" /></Field>
        <Field label="Text to display"><TextInput value={label} onChange={e => setLabel(e.target.value)} /></Field>
        <p className="text-xs text-slate-500">Ctrl+click the cell to open the link. The HYPERLINK() function also works in formulas.</p>
      </div>
    </Modal>
  );
}

const OPS = [['between', 'between'], ['notBetween', 'not between'], ['eq', 'equal to'], ['neq', 'not equal to'], ['gt', 'greater than'], ['lt', 'less than'], ['gte', 'greater than or equal to'], ['lte', 'less than or equal to']] as const;

function ValidationDialog({ onClose }: { onClose: () => void }) {
  const { sheet, range } = useActive();
  const engine = useStore(s => s.engine);
  const existing = validationAt(sheet, range.r1, range.c1);
  const [rangeText, setRangeText] = useState(existing ? rangeToA1(existing.range) : rangeToA1({ ...range, r2: Math.min(range.r2, range.r1 + 100000) }));
  const [kind, setKind] = useState<ValidationRule['kind']>(existing?.rule.kind ?? 'list');
  const [source, setSource] = useState(existing?.rule.kind === 'list' ? existing.rule.source : '');
  const [op, setOp] = useState(existing && 'op' in existing.rule ? existing.rule.op : 'between');
  const [v1, setV1] = useState(existing && 'v1' in existing.rule ? existing.rule.v1 : '');
  const [v2, setV2] = useState(existing && 'v2' in existing.rule ? existing.rule.v2 ?? '' : '');
  const [formula, setFormula] = useState(existing?.rule.kind === 'custom' ? existing.rule.formula : '=');
  const [allowBlank, setAllowBlank] = useState(existing?.allowBlank ?? true);
  const [errorStyle, setErrorStyle] = useState<'stop' | 'warning' | 'information'>(existing ? errorStyleOf(existing) : 'stop');
  const strict = errorStyle === 'stop';
  const [inputTitle, setInputTitle] = useState(existing?.inputTitle ?? '');
  const [inputMessage, setInputMessage] = useState(existing?.inputMessage ?? '');
  const [showInput, setShowInput] = useState(existing?.showInput ?? true);
  const [errorTitle, setErrorTitle] = useState(existing?.errorTitle ?? '');
  const [errorMessage, setErrorMessage] = useState(existing?.errorMessage ?? '');
  const [dropdown, setDropdown] = useState(existing?.dropdown ?? true);
  const [tab, setTab] = useState<'settings' | 'input' | 'error'>('settings');
  const rule: ValidationRule = kind === 'list' ? { kind, source } : kind === 'custom' ? { kind, formula } : { kind, op, v1, v2 };
  const preview = useMemo(() => (kind === 'list' && source ? listOptions({ id: '', range, rule, allowBlank, strict } as DataValidation, engine, sheet.id).slice(0, 12) : []), [kind, source, engine]); // eslint-disable-line react-hooks/exhaustive-deps
  const save = () => {
    const rg = parseRange(rangeText);
    if (!rg) { useStore.getState().toast('Enter a valid range.', 'error'); return; }
    if (kind === 'custom' && !/^=./.test(formula.trim())) { useStore.getState().toast('Write the rule as a formula, like =ISNUMBER(A1).', 'error'); return; }
    useStore.getState().addValidation(sheet.id, {
      range: rg, rule, allowBlank, strict, errorStyle,
      inputTitle: inputTitle || undefined, inputMessage: inputMessage || undefined, showInput: showInput ? undefined : false,
      errorTitle: errorTitle || undefined, errorMessage: errorMessage || undefined, dropdown: kind === 'list' && !dropdown ? false : undefined,
    });
    onClose();
  };
  return (
    <Modal title="Data validation" onClose={onClose} width={520}
      footer={<>{existing && <Btn variant="ghost" className="mr-auto text-red-600" onClick={() => { useStore.getState().removeValidations(sheet.id, existing.range); onClose(); }}>Clear validation</Btn>}<Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={save}>Apply</Btn></>}>
      <div className="mb-3 flex gap-1 border-b border-slate-200">
        {([['settings', 'Settings'], ['input', 'Input message'], ['error', 'Error alert']] as const).map(([k, l]) => (
          <button key={k} type="button" onClick={() => setTab(k)} className={`-mb-px border-b-2 px-3 py-1.5 text-sm ${tab === k ? 'border-blue-600 font-medium text-blue-700' : 'border-transparent text-slate-600 hover:text-slate-900'}`}>{l}</button>
        ))}
      </div>
      {tab === 'input' && (
        <div className="space-y-3">
          <Checkbox checked={showInput} onChange={setShowInput} label="Show this message when the cell is selected" />
          <Field label="Title"><TextInput value={inputTitle} onChange={e => setInputTitle(e.target.value)} placeholder="e.g. Order status" /></Field>
          <Field label="Message"><TextArea rows={3} value={inputMessage} onChange={e => setInputMessage(e.target.value)} placeholder="e.g. Pick one of the statuses from the list." /></Field>
        </div>
      )}
      {tab === 'error' && (
        <div className="space-y-3">
          <Field label="Style">
            <Select value={errorStyle} onChange={v => setErrorStyle(v as typeof errorStyle)} options={[{ value: 'stop', label: 'Stop: reject the entry' }, { value: 'warning', label: 'Warning: ask whether to keep it' }, { value: 'information', label: 'Information: keep it and say so' }]} />
          </Field>
          <Field label="Title"><TextInput value={errorTitle} onChange={e => setErrorTitle(e.target.value)} placeholder="e.g. Not a valid status" /></Field>
          <Field label="Message"><TextArea rows={3} value={errorMessage} onChange={e => setErrorMessage(e.target.value)} placeholder="Shown when an invalid value is entered" /></Field>
        </div>
      )}
      <div className={tab === 'settings' ? 'space-y-3' : 'hidden'}>
        <Field label="Apply to"><TextInput value={rangeText} onChange={e => setRangeText(e.target.value)} className="font-mono" /></Field>
        <Field label="Allow">
          <Select value={kind} onChange={v => setKind(v as ValidationRule['kind'])} options={[{ value: 'list', label: 'List (dropdown)' }, { value: 'whole', label: 'Whole number' }, { value: 'decimal', label: 'Decimal' }, { value: 'date', label: 'Date' }, { value: 'time', label: 'Time' }, { value: 'textLength', label: 'Text length' }, { value: 'custom', label: 'Custom formula' }]} />
        </Field>
        {kind === 'list' && (
          <Field group label="Source" hint={<>Comma-separated values (<code>Open, In progress, Done</code>) or a reference (<code>=Lists!A2:A20</code>, <code>=Products[Product]</code>).</>}>
            <TextInput autoFocus value={source} onChange={e => setSource(e.target.value)} />
            {preview.length > 0 && <div className="mt-2 flex flex-wrap gap-1">{preview.map(p => <span key={p} className="rounded bg-slate-100 px-2 py-0.5 text-xs">{p}</span>)}</div>}
          </Field>
        )}
        {kind === 'custom' && <Field label="Formula (TRUE = valid)" hint="Written for the top-left cell, e.g. =ISNUMBER(A1), or =COUNTIF($A:$A,A2)=1 to forbid duplicates."><TextInput value={formula} onChange={e => setFormula(e.target.value)} className="font-mono" /></Field>}
        {kind !== 'list' && kind !== 'custom' && (
          <div className="grid grid-cols-3 gap-2">
            <Select value={op} onChange={v => setOp(v as typeof op)} options={OPS.map(([value, label]) => ({ value, label }))} />
            <TextInput value={v1} onChange={e => setV1(e.target.value)} placeholder={kind === 'date' ? '2025-01-01' : kind === 'time' ? '09:00' : 'Minimum'} />
            {(op === 'between' || op === 'notBetween') && <TextInput value={v2} onChange={e => setV2(e.target.value)} placeholder={kind === 'date' ? '2025-12-31' : kind === 'time' ? '17:30' : 'Maximum'} />}
          </div>
        )}
        <div className="flex flex-wrap gap-4">
          <Checkbox checked={allowBlank} onChange={setAllowBlank} label="Ignore blank" />
          {kind === 'list' && <Checkbox checked={dropdown} onChange={setDropdown} label="In-cell dropdown" />}
        </div>
      </div>
    </Modal>
  );
}

/** A name Excel accepts: starts with a letter, _ or \, no spaces, not a cell address. */
const nameOk = (n: string) => /^[A-Za-z_\\][A-Za-z0-9_.\\]*$/.test(n) && !/^[A-Za-z]{1,3}\d+$/.test(n) && !/^[RrCc]$/.test(n);

/** The parameter names of a LAMBDA definition, or null when it is not one. */
function lambdaParams(ref: string): string[] | null {
  try {
    const node = parse(ref.replace(/^=/, '').trim());
    if (node.k !== 'call' || node.name.toUpperCase() !== 'LAMBDA') return null;
    return node.args.slice(0, -1).map(a => (a.k === 'name' ? a.v : '?'));
  } catch { return null; }
}

function NameManager({ onClose }: { onClose: () => void }) {
  const names = useStore(s => s.wb.names) ?? EMPTY;
  const engine = useStore(s => s.engine);
  const { sheet, range } = useActive();
  // each row remembers the name it had, so a rename is carried into the formulas that use it
  const [list, setList] = useState<(NamedRange & { was?: string })[]>(() => names.map(n => ({ ...n, was: n.name })));
  const [name, setName] = useState('');
  const [ref, setRef] = useState(`${quoteSheetName(sheet.name)}!${rangeToA1(range).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')}`);
  const [comment, setComment] = useState('');
  const [fromTop, setFromTop] = useState(true);
  const [fromLeft, setFromLeft] = useState(false);
  const taken = (n: string, except = -1) => list.some((x, j) => j !== except && x.name.toLowerCase() === n.toLowerCase());
  const valid = nameOk(name) && !taken(name);
  const bad = list.some((n, i) => !nameOk(n.name) || taken(n.name, i));
  const preview = (r: string) => {
    const params = lambdaParams(r);
    if (params) return `function (${params.join(', ')})`;
    const v = engine.evaluateFormula('=' + r.replace(/^=/, ''), sheet.id);
    if (v && typeof v === 'object' && 'rows' in v) return `${(v as { h: number }).h}×${(v as { w: number }).w} range`;
    return String(v && typeof v === 'object' && 'code' in v ? (v as { code: string }).code : v);
  };
  const createFromSelection = () => {
    const made = namesFromSelection(sheet, range, { top: fromTop, left: fromLeft }, (r, c) => engine.getValue(sheet.id, r, c));
    const fresh = made.filter(m => !taken(m.name));
    if (!fresh.length) { useStore.getState().toast(made.length ? 'Those names are already defined.' : 'Select a block with labels in its top row or left column first.', 'info'); return; }
    setList(l => [...l, ...fresh]);
    useStore.getState().toast(`Added ${fresh.length} name${fresh.length > 1 ? 's' : ''}: ${fresh.slice(0, 4).map(f => f.name).join(', ')}${fresh.length > 4 ? '…' : ''}. Save to keep them.`, 'success');
  };
  const save = () => {
    const renames = list.filter(n => n.was && n.was !== n.name).map(n => ({ from: n.was!, to: n.name }));
    useStore.getState().setNames(list.map(({ was: _was, ...n }) => (n.comment ? n : { name: n.name, ref: n.ref })), renames);
    onClose();
  };
  return (
    <Modal title="Name manager" onClose={onClose} width={720} footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={bad} onClick={save}>Save</Btn></>}>
      <p className="mb-3 text-sm text-slate-600">Names make formulas readable: define <code>TaxRate</code> as <code>0.18</code>, <code>Prices</code> as <code>Sheet1!$B$2:$B$50</code>, or a function such as <code>AddTax</code> as <code>LAMBDA(x, x*(1+TaxRate))</code>, then write <code>=AddTax(SUM(Prices))</code>. Renaming a name here renames it in every formula.</p>
      <div className="mb-3 max-h-72 overflow-auto rounded-lg border border-slate-200">
        <table className="w-full text-sm">
          <thead className="sticky top-0 bg-slate-50 text-left text-xs uppercase text-slate-500"><tr><th className="px-3 py-1.5">Name</th><th className="px-3 py-1.5">Refers to</th><th className="px-3 py-1.5">Value</th><th className="px-3 py-1.5">Comment</th><th /></tr></thead>
          <tbody>
            {list.map((n, i) => {
              const nameBad = !nameOk(n.name) || taken(n.name, i);
              return (
                <tr key={i} className="border-t border-slate-100">
                  <td className="px-2 py-1"><input aria-label={`Name ${i + 1}`} className={cx('w-full rounded border px-1 font-medium hover:border-slate-300 focus:border-blue-500 focus:outline-none', nameBad ? 'border-red-400' : 'border-transparent')} value={n.name} onChange={e => setList(l => l.map((x, j) => (j === i ? { ...x, name: e.target.value.trim() } : x)))} title={nameBad ? 'Use letters, numbers, _ and . only, start with a letter, and pick a name that is not taken or a cell address' : n.was && n.was !== n.name ? `Renamed from ${n.was}` : undefined} /></td>
                  <td className="px-2 py-1"><input aria-label={`Refers to ${i + 1}`} className="w-full rounded border border-transparent px-1 font-mono text-xs hover:border-slate-300 focus:border-blue-500 focus:outline-none" value={n.ref} onChange={e => setList(l => l.map((x, j) => (j === i ? { ...x, ref: e.target.value.replace(/^=/, '') } : x)))} /></td>
                  <td className="max-w-[9rem] truncate px-2 py-1.5 text-xs text-slate-500">{preview(n.ref)}</td>
                  <td className="px-2 py-1"><input aria-label={`Comment ${i + 1}`} className="w-full rounded border border-transparent px-1 text-xs hover:border-slate-300 focus:border-blue-500 focus:outline-none" value={n.comment ?? ''} placeholder="Add a comment" onChange={e => setList(l => l.map((x, j) => (j === i ? { ...x, comment: e.target.value } : x)))} /></td>
                  <td className="px-2"><button type="button" aria-label={`Delete ${n.name}`} className="rounded p-1 text-slate-400 hover:text-red-600" onClick={() => setList(l => l.filter((_, j) => j !== i))}><Trash2 className="h-4 w-4" /></button></td>
                </tr>
              );
            })}
            {!list.length && <tr><td colSpan={5} className="px-3 py-3 text-center text-slate-500">No names defined.</td></tr>}
          </tbody>
        </table>
      </div>
      <div className="grid grid-cols-[9rem_1fr_10rem_auto] gap-2">
        <TextInput value={name} onChange={e => setName(e.target.value.trim())} placeholder="Name" aria-label="New name" />
        <TextInput className="font-mono" value={ref} onChange={e => setRef(e.target.value)} placeholder="Sheet1!$A$1:$A$10, 0.18 or LAMBDA(x, x*2)" aria-label="Refers to" />
        <TextInput value={comment} onChange={e => setComment(e.target.value)} placeholder="Comment (optional)" aria-label="Comment" />
        <Btn disabled={!valid || !ref.trim()} onClick={() => { setList(l => [...l, { name, ref: ref.replace(/^=/, ''), ...(comment.trim() ? { comment: comment.trim() } : {}) }]); setName(''); setComment(''); }}><Plus className="h-4 w-4" />Add</Btn>
      </div>
      {name && !valid && <p className="mt-1 text-xs text-red-600">{taken(name) ? 'That name is already defined.' : 'Use letters, numbers, _ and . only, start with a letter or _, and avoid names that look like a cell (such as Q1).'}</p>}
      <div className="mt-4 flex flex-wrap items-center gap-3 rounded-lg bg-slate-50 px-3 py-2 text-sm">
        <span className="font-medium text-slate-700">Create from selection ({rangeToA1(range)}):</span>
        <Checkbox checked={fromTop} onChange={setFromTop} label="Top row" />
        <Checkbox checked={fromLeft} onChange={setFromLeft} label="Left column" />
        <Btn disabled={!fromTop && !fromLeft} onClick={createFromSelection}>Create names</Btn>
      </div>
    </Modal>
  );
}

const SAMPLE_MACROS: { name: string; code: string }[] = [
  { name: 'Highlight large values', code: `// Colour every number above a threshold in the selected column\nconst limit = Number(await ui.prompt('Highlight values greater than', '100000'));\nconst range = sheet.selection();\nconst col = range.match(/[A-Z]+/)[0];\nconst last = sheet.lastRow(col);\nfor (let r = 2; r <= last; r++) {\n  const v = sheet.getValue(col + r);\n  if (typeof v === 'number' && v > limit) sheet.format(col + r, { fill: '#fee2e2', bold: true });\n}\nui.alert('Done');` },
  { name: 'Summary sheet from a table', code: `// Build a summary of the first table: total of every numeric column\nconst name = await ui.prompt('Table name', 'Sales');\nconst rows = wb.table(name);\nconst out = wb.addSheet(name + ' summary');\nout.setValues('A1', [['Column', 'Total', 'Average']]);\nconst cols = Object.keys(rows[0]).filter(k => typeof rows[0][k] === 'number');\ncols.forEach((c, i) => {\n  const total = rows.reduce((s, r) => s + (Number(r[c]) || 0), 0);\n  out.setValues('A' + (i + 2), [[c, total, total / rows.length]]);\n});\nout.format('A1:C1', { bold: true, fill: '#dbeafe' });\nout.format('B2:C' + (cols.length + 1), { numberFormat: '#,##0.00' });` },
  { name: 'Clean text in selection', code: `// Trim spaces and fix capitalisation in the selected cells\nconst sel = sheet.selection();\nconst [start] = sel.split(':');\nconst values = sheet.getValues(sel);\nconst cleaned = values.map(row => row.map(v => typeof v === 'string' ? v.trim().replace(/\\s+/g, ' ').replace(/\\b\\w/g, ch => ch.toUpperCase()) : v));\nsheet.setValues(start, cleaned);` },
];

type MacroInitial = { code?: string; english?: string; python?: string; recorded?: boolean; lang?: 'python' };
type MacroMode = 'english' | 'code' | 'python';
const modeOf = (m: Macro): MacroMode => (m.english ? 'english' : m.lang === 'python' ? 'python' : 'code');
const PY_START = '# Write Python here. See the reference on the right.\nimport pandas as pd\n\n';

function MacroDialog({ onClose, initial }: { onClose: () => void; initial?: MacroInitial }) {
  const macros = useStore(s => s.wb.macros) ?? EMPTY;
  const recording = useStore(s => s.recording);
  const wbSheets = useStore(s => s.wb.sheets);
  const [selId, setSelId] = useState<string>(initial?.code || initial?.python || initial?.lang || initial?.english !== undefined ? 'new' : macros[0]?.id ?? 'new');
  const sel = macros.find(m => m.id === selId);
  const [name, setName] = useState(sel?.name ?? (initial?.recorded ? 'Recorded macro' : initial?.lang === 'python' ? 'New Python script' : 'New macro'));
  const [code, setCode] = useState(sel && sel.lang !== 'python' ? sel.code : initial?.code ?? '// Write JavaScript here. See the API reference on the right.\n');
  const [pyCode, setPyCode] = useState(sel?.lang === 'python' ? sel.code : initial?.python ?? PY_START);
  const pyState = usePython(st => st.state);
  const [english, setEnglish] = useState(sel?.english ?? initial?.english ?? '');
  const [mode, setModeRaw] = useState<MacroMode>(sel ? modeOf(sel) : initial?.code ? 'code' : initial?.python || initial?.lang === 'python' ? 'python' : 'english');
  const setMode = (m: MacroMode) => { if (m === 'python') void warmPython(); setModeRaw(m); };
  useEffect(() => { if (mode === 'python') void warmPython(); }, []); // eslint-disable-line react-hooks/exhaustive-deps
  const [shortcut, setShortcut] = useState(sel?.shortcut ?? '');
  const [result, setResult] = useState<MacroResult | null>(null);
  // a rewrite of the sentence from the helper (when it is reachable); the built-in reader does the rest
  const [assist, setAssist] = useState<{ for: string; text: string | null } | null>(null);
  const reader = useMemo(() => {
    const s = useStore.getState();
    const find = (sheet: string | null) => sheet ? s.wb.sheets.find(x => x.name.toLowerCase() === sheet.toLowerCase()) : s.wb.sheets.find(x => x.id === s.activeSheetId);
    const headersOf = (sheet: string | null) => { const sh = find(sheet); return sh ? blockHeaders(sh, s.wb.tables) : []; };
    // the values in each sheet's data, so "Pune" or "non-billable" are recognised (worked out once per sheet)
    const seen = new Map<string, ReturnType<typeof blockValues>>();
    const valuesOf = (sheet: string | null) => {
      const sh = find(sheet);
      if (!sh) return {};
      if (!seen.has(sh.id)) seen.set(sh.id, blockValues(sh, s.wb.tables, (r, c) => s.engine.getValue(sh.id, r, c)));
      return seen.get(sh.id)!;
    };
    const names = wbSheets.map(x => x.name);
    return {
      translate: (text: string) => translateEnglish(text, names, headersOf, valuesOf),
      // only names go to the helper, never cell values
      outline: () => names.map(n => ({ name: n, columns: headersOf(n) })),
    };
  }, [wbSheets]);
  // the built-in reading always comes first; the helper is asked only when Run is pressed on a
  // sentence it can't follow (never while typing)
  const own = useMemo(() => (mode === 'english' && english.trim() ? reader.translate(english) : null), [mode, english, reader]);
  const stuck = !!own && (!own.steps.length || own.problems.length > 0);
  const program = useMemo(() => {
    if (!own || !stuck || assist?.for !== english || !assist.text) return own;
    const helped = reader.translate(assist.text);
    return helped.steps.length && !helped.problems.length ? helped : own;
  }, [own, stuck, english, reader, assist]);
  const pick = (m?: Macro) => { setSelId(m?.id ?? 'new'); setName(m?.name ?? 'New macro'); setCode(m && m.lang !== 'python' ? m.code : ''); setPyCode(m?.lang === 'python' ? m.code : PY_START); setEnglish(m?.english ?? ''); setMode(m ? modeOf(m) : 'english'); setShortcut(m?.shortcut ?? ''); setResult(null); };
  const save = (): Macro => {
    const m: Macro = { id: sel?.id ?? newId('mc'), name: name.trim() || 'Macro', code: mode === 'python' ? pyCode : mode === 'english' && program ? program.code : code, shortcut: shortcut || undefined, english: mode === 'english' ? english : undefined, lang: mode === 'python' ? 'python' : undefined };
    useStore.getState().saveMacro(m);
    setSelId(m.id);
    return m;
  };
  const run = async () => {
    if (mode === 'english') {
      // Run on a sentence the built-in reading can't follow: ask the helper once, then go with the best reading
      if (stuck && assist?.for !== english) {
        const text = await askAssist(english, reader.outline(), 4000);
        setAssist({ for: english, text });
        const helped = text ? reader.translate(text) : null;
        if (helped?.steps.length && !helped.problems.length) {
          // the helper's reading came from outside (and column names from a file can steer it): show it before anything runs
          const { askConfirm } = await import('../ask');
          const ok = await askConfirm('Run these steps?', `The online helper read your sentence as:\n${helped.steps.map((st, i) => `${i + 1}. ${st.say}`).join('\n')}\n\nCheck they are what you meant. Undo puts back anything they change.`, { okLabel: 'Run them' });
          if (!ok) { setResult({ ok: false, output: [], error: 'Nothing was run. Rephrase the sentence, or edit the steps in Code.', ms: 0 }); return; }
          const m: Macro = { id: sel?.id ?? newId('mc'), name: name.trim() || 'Macro', code: helped.code, shortcut: shortcut || undefined, english };
          useStore.getState().saveMacro(m);
          setSelId(m.id);
          setResult(await runMacro(m));
          return;
        }
      }
      if (!program || !program.steps.length) { setResult({ ok: false, output: [], error: 'Write what the macro should do, e.g. go to sheet Sales and filter Region is North.', ms: 0 }); return; }
      if (program.problems.length) { setResult({ ok: false, output: [], error: `Fix the highlighted lines first: ${program.problems[0]}`, ms: 0 }); return; }
    }
    const m = save();
    setResult(await runMacro(m));
  };
  const captureShortcut = (e: React.KeyboardEvent) => {
    e.preventDefault(); e.stopPropagation();
    if (['Control', 'Shift', 'Alt', 'Meta'].includes(e.key)) return;
    if (e.key === 'Backspace' || e.key === 'Delete') { setShortcut(''); return; }
    if (!e.ctrlKey && !e.metaKey && !e.altKey) return;
    setShortcut([e.ctrlKey || e.metaKey ? 'Ctrl' : '', e.altKey ? 'Alt' : '', e.shiftKey ? 'Shift' : '', e.key.length === 1 ? e.key.toUpperCase() : e.key].filter(Boolean).join('+'));
  };
  return (
    <Modal title="Macros" onClose={onClose} width={1000}>
      <div className="grid gap-4 md:grid-cols-[200px_1fr_260px]">
        <div>
          <Btn size="sm" variant="primary" className="mb-2 w-full" onClick={() => pick()}><Plus className="h-3.5 w-3.5" />New macro</Btn>
          {recording ? (
            <Btn size="sm" variant="danger" className="mb-2 w-full" onClick={() => { const rec = useStore.getState().stopRecording(); if (rec) { const when = dateStamp(Date.now()); pick(); setMode('code'); setName('Recorded macro'); setCode(recordedJs(rec.steps, rec.startSheet, when)); setPyCode(recordedPython(rec.steps, rec.startSheet, when)); } }}><Square className="h-3.5 w-3.5" />Stop recording ({recording.steps.length})</Btn>
          ) : (
            <Btn size="sm" className="mb-2 w-full" onClick={() => { useStore.getState().startRecording(); onClose(); useStore.getState().toast('Recording… do your steps, then click Stop in the top bar.', 'info'); }}><Circle className="h-3.5 w-3.5 text-red-600" />Record macro</Btn>
          )}
          <div className="max-h-80 overflow-auto">
            {macros.map(m => (
              <button type="button" key={m.id} onClick={() => pick(m)} className={cx('mb-1 flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-sm', m.id === selId ? 'bg-blue-600 text-white' : 'hover:bg-slate-100')}>
                <span className="flex-1 truncate">{m.name}</span>{m.english && <span className="text-[10px] opacity-70">EN</span>}{m.lang === 'python' && <span className="text-[10px] opacity-70">PY</span>}{m.shortcut && <span className="text-[10px] opacity-70">{m.shortcut}</span>}
              </button>
            ))}
          </div>
          {mode === 'code' && <>
            <div className="mt-3 text-[11px] font-semibold uppercase tracking-wide text-slate-500">Examples</div>
            {SAMPLE_MACROS.map(x => <button type="button" key={x.name} className="block w-full truncate rounded px-2 py-1 text-left text-xs text-blue-700 hover:bg-blue-50" onClick={() => { pick(); setMode('code'); setName(x.name); setCode(x.code); }}>{x.name}</button>)}
          </>}
          {mode === 'python' && <>
            <div className="mt-3 text-[11px] font-semibold uppercase tracking-wide text-slate-500">Examples</div>
            {PY_SAMPLES.map(x => <button type="button" key={x.name} className="block w-full truncate rounded px-2 py-1 text-left text-xs text-blue-700 hover:bg-blue-50" onClick={() => { pick(); setMode('python'); setName(x.name); setPyCode(x.code); }}>{x.name}</button>)}
          </>}
        </div>
        <div className="min-w-0">
          <div className="mb-2 flex gap-2">
            <TextInput value={name} onChange={e => setName(e.target.value)} placeholder="Macro name" />
            <div className="relative w-44">
              <Keyboard className="pointer-events-none absolute left-2 top-2 h-4 w-4 text-slate-400" />
              <input readOnly value={shortcut} onKeyDown={captureShortcut} placeholder="Shortcut (press keys)" className="h-8 w-full rounded-md border border-slate-300 pl-8 text-xs focus:border-blue-500 focus:outline-none" />
            </div>
          </div>
          <div className="mb-2 inline-flex rounded-md border border-slate-300 p-0.5 text-xs" role="tablist" aria-label="Macro language">
            {(['english', 'code', 'python'] as const).map(k => (
              <button type="button" role="tab" aria-selected={mode === k} key={k} className={cx('rounded px-3 py-1', mode === k ? 'bg-blue-600 text-white' : 'text-slate-600 hover:bg-slate-100')}
                onClick={() => { if (k === 'code' && mode === 'english' && program?.steps.length) setCode(program.code); setMode(k); setResult(null); }}>
                {k === 'english' ? 'Language Commands' : k === 'code' ? 'JavaScript' : 'Python'}
              </button>
            ))}
          </div>
          {mode === 'english' ? (
            <>
              <textarea value={english} onChange={e => { setEnglish(e.target.value); setResult(null); }} spellCheck rows={6} autoFocus
                onKeyDown={e => { e.stopPropagation(); if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) run(); }}
                placeholder={'Say what to do, step by step. For example:\ngo to sheet Sales, there is a column "Name", add a filter of "Raju" and save the results in a new sheet called Raju'}
                className="w-full rounded-md border border-slate-300 p-3 text-sm leading-6 focus:border-blue-500 focus:outline-none focus:ring-2 focus:ring-blue-500/30" />
              {program && (
                <div className="mt-2 rounded-md border border-slate-200 bg-slate-50 p-2 text-xs">
                  <div className="mb-1 font-semibold text-slate-700">I will:</div>
                  {program.steps.length ? (
                    <ol className="list-decimal space-y-0.5 pl-5 text-slate-700">{program.steps.map((st, i) => <li key={i}>{st.say}</li>)}</ol>
                  ) : <div className="text-slate-500">Nothing yet.</div>}
                  {program.problems.map((p, i) => <div key={i} className="mt-1 rounded bg-amber-50 px-2 py-1 text-amber-800">{p}</div>)}
                  {stuck && isBusinessQuestion(english) && (
                    <button type="button" className="mt-2 rounded bg-blue-600 px-2 py-1 text-white hover:bg-blue-700" onClick={() => { onClose(); useUi.getState().open('ask', { q: english }); }}>
                      This is a question about your data. Answer it
                    </button>
                  )}
                </div>
              )}
            </>
          ) : (
            <CodeArea value={mode === 'python' ? pyCode : code} onChange={mode === 'python' ? setPyCode : setCode} indent={mode === 'python' ? 4 : 2} onRun={run} label={mode === 'python' ? 'Python script' : 'JavaScript macro'} />
          )}
          <div className="mt-2 flex items-center gap-2">
            <Btn variant="primary" onClick={run} disabled={mode === 'python' && pyState === 'running'}><Play className="h-4 w-4" />Run (Ctrl+Enter)</Btn>
            {mode === 'python' && (pyState === 'starting' || pyState === 'running') && <>
              <span className="text-xs text-slate-500">{pyState === 'starting' ? 'Starting Python, only the first run waits for this' : 'Running'}</span>
              <Btn size="sm" variant="ghost" onClick={() => stopPython('Stopped. Nothing was changed.')}><Square className="h-3.5 w-3.5" />Stop</Btn>
            </>}
            <Btn onClick={() => { save(); useStore.getState().toast('Macro saved with the workbook.', 'success'); }}>Save</Btn>
            {sel && <Btn variant="ghost" className="text-red-600" onClick={async () => { if (await askConfirm(`Delete macro "${sel.name}"?`)) { useStore.getState().deleteMacro(sel.id); pick(macros.find(m => m.id !== sel.id)); } }}><Trash2 className="h-4 w-4" />Delete</Btn>}
            {result?.ok && <span className="ml-auto text-xs text-emerald-700">{`Finished in ${Math.round(result.ms).toLocaleString()} ms`}</span>}
          </div>
          {result && !result.ok && <div className="mt-2 rounded border border-red-200 bg-red-50 px-2 py-1.5 text-xs text-red-700">{result.error}</div>}
          {result && result.output.length > 0 && (isPrepOutput(result.output) ? <PrepReportView lines={result.output} /> : <pre className="mt-2 max-h-48 overflow-auto rounded bg-slate-100 p-2 font-mono text-xs">{result.output.join('\n')}</pre>)}
        </div>
        {mode === 'english' ? (
          <div className="max-h-[480px] overflow-auto rounded-md bg-slate-50 p-3 text-[11.5px] leading-5 text-slate-700">
            <div className="mb-1 font-semibold text-slate-800">What you can say</div>
            <ul className="list-disc space-y-0.5 pl-4">
              <li>just say it with values from your data: show only <i>Pune</i> rows · everything except <i>Chennai</i> · older than 60 days · how many <i>critical</i> ones in <i>Pune</i> · delete <i>returned</i> orders</li>
              <li>go to sheet <i>Sales</i></li>
              <li>there is a column "<i>Name</i>"</li>
              <li>filter <i>Name</i> is "<i>Raju</i>" · add a filter of "<i>Raju</i>" · keep rows where <i>Amount</i> &gt; 1000 · <i>Qty</i> between 5 and 10 · <i>City</i> contains "pu" · <i>Notes</i> is empty</li>
              <li>save / copy the results to a new sheet called <i>B</i></li>
              <li>sort by <i>Amount</i> descending</li>
              <li>remove duplicates · delete rows where <i>Status</i> is "Cancelled"</li>
              <li>highlight rows where <i>Amount</i> &gt; 5000 in red</li>
              <li>format column <i>Amount</i> as currency in USD · as percent · as date</li>
              <li>add a total row · what is the average of <i>Amount</i></li>
              <li>median, standard deviation, variance, range or 90th percentile of <i>Amount</i> · number of different <i>Customer</i> · median <i>Amount</i> for each <i>Region</i></li>
              <li>make the header bold · freeze the top row</li>
              <li>create / rename / hide / unhide / delete sheet <i>X</i></li>
              <li>put 100 in B2 · clear A2:C10 · add a line chart</li>
              <li>paste a whole data preparation brief: load <i>Sheet1</i> and rename the query to <i>Orders</i> · <i>Quantity</i> = Whole Number · remove the <i>Postal Code</i> column · set <i>Row ID</i> to Don't summarize · trim <i>Product Name</i> · use the <i>Market</i> → <i>Region</i> hierarchy · then measures and tables in DAX (<i>Total Sales</i> = SUM ( Orders[Sales] )) with // mark as date table; relate ...; sort <i>Month</i> by <i>Month No</i>. Every step is done and reported.</li>
            </ul>
            <p className="mt-2">Separate steps with commas, "and", "then" or new lines. Put names with spaces in quotes. Switch to JavaScript to see or edit the code it runs.</p>
          </div>
        ) : mode === 'python' ? <pre className="max-h-[480px] overflow-auto whitespace-pre rounded-md bg-slate-50 p-3 text-[11px] leading-5 text-slate-700">{PY_API_DOC}</pre>
        : <pre className="max-h-[480px] overflow-auto whitespace-pre rounded-md bg-slate-50 p-3 text-[11px] leading-5 text-slate-700">{MACRO_API_DOC}{'\n\n'}// Every run is a single Undo step (Ctrl+Z).{'\n'}// VBA macros inside .xlsm files can't run here (they are kept{'\n'}// and written back when you export as .xlsm); rewrite them in{'\n'}// Python or JavaScript.</pre>}
      </div>
    </Modal>
  );
}

/** Code editor: Tab indents, Enter keeps the indent (and adds one after a ":" in Python), Ctrl+Enter runs. */
function CodeArea({ value, onChange, indent, onRun, label }: { value: string; onChange: (v: string) => void; indent: number; onRun: () => void; label: string }) {
  const pad = ' '.repeat(indent);
  const edit = (t: HTMLTextAreaElement, text: string, from: number, to: number) => {
    onChange(value.slice(0, from) + text + value.slice(to));
    requestAnimationFrame(() => t.setSelectionRange(from + text.length, from + text.length));
  };
  return (
    <textarea value={value} onChange={e => onChange(e.target.value)} spellCheck={false} rows={18} aria-label={label}
      onKeyDown={e => {
        e.stopPropagation();
        const t = e.currentTarget, p = t.selectionStart;
        if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); onRun(); return; }
        if (e.key === 'Tab') { e.preventDefault(); edit(t, pad, p, t.selectionEnd); return; }
        if (e.key === 'Enter' && !e.shiftKey && p === t.selectionEnd) {
          const line = value.slice(value.lastIndexOf('\n', p - 1) + 1, p);
          const lead = /^\s*/.exec(line)![0] + (indent === 4 && /:\s*$/.test(line) ? pad : '');
          if (lead) { e.preventDefault(); edit(t, '\n' + lead, p, p); }
        }
      }}
      className="w-full rounded-md border border-slate-300 bg-slate-950 p-3 font-mono text-[12px] leading-5 text-slate-100 focus:outline-none focus:ring-2 focus:ring-blue-500/40" />
  );
}
