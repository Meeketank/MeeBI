// Review tab: Protect Sheet (password and Excel's list of what stays allowed),
// Unprotect Sheet, Protect Workbook, Allow Edit Ranges, and the password
// prompt for an edit range. Data tab: managing filter views.

import { useState } from 'react';
import { Trash2, Plus, Copy, Eye, Lock } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { Modal, Btn, TextInput, Field, Checkbox } from '../common';
import { rangeToA1, parseRange, newId } from '../../engine/address';
import {
  PROTECTION_OPTION_LABELS, DEFAULT_PROTECTION_OPTIONS, hashPassword, checkPassword, openAllowRange, protectionOptions,
  type SheetProtectionOptions, type AllowEditRange,
} from '../../engine/protection';
import { filterViewsOf } from '../../engine/filterViews';

const s = useStore.getState;
const activeSheet = () => s().wb.sheets.find(x => x.id === s().activeSheetId) ?? s().wb.sheets[0];

/** Hashing a password takes Excel's 100,000 rounds (about a second): let the dialog show it's working first. */
function later(fn: () => void, setBusy: (b: boolean) => void) {
  setBusy(true);
  setTimeout(() => { try { fn(); } finally { setBusy(false); } }, 30);
}

/** Review > Protect Sheet / Unprotect Sheet. */
export function ProtectSheetDialog({ onClose }: { onClose: () => void }) {
  const sheet = useStore(st => st.wb.sheets.find(x => x.id === st.activeSheetId) ?? st.wb.sheets[0]);
  const range = s().selectedRange(sheet.id);
  const [pw, setPw] = useState('');
  const [pw2, setPw2] = useState('');
  const [busy, setBusy] = useState(false);
  const [allow, setAllow] = useState<SheetProtectionOptions>(() => ({ ...DEFAULT_PROTECTION_OPTIONS, ...(sheet.protection?.allow ?? {}) }));

  if (sheet.protected) {
    const needs = !!sheet.protection?.password;
    const unprotect = () => later(() => { if (s().unprotectSheet(sheet.id, pw)) { s().toast(`${sheet.name} is no longer protected.`, 'success'); onClose(); } }, setBusy);
    const o = protectionOptions(sheet);
    return (
      <Modal title="Unprotect Sheet" onClose={onClose} width={420}
        footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={busy} onClick={unprotect}>{busy ? 'Checking…' : 'Unprotect'}</Btn></>}>
        {needs
          ? <Field label="Password"><TextInput type="password" autoFocus value={pw} onChange={e => setPw(e.target.value)} onKeyDown={e => { if (e.key === 'Enter') unprotect(); }} autoComplete="off" /></Field>
          : <p className="text-sm text-slate-600">This sheet has no password. Unprotect it to change locked cells.</p>}
        <p className="mt-3 text-xs text-slate-500">Allowed while protected: {PROTECTION_OPTION_LABELS.filter(x => o[x.key]).map(x => x.label.toLowerCase()).join(', ') || 'nothing'}.{sheet.allowRanges?.length ? ` ${sheet.allowRanges.length} edit range(s).` : ''}</p>
      </Modal>
    );
  }

  const protect = () => {
    if (pw !== pw2) { s().toast('The passwords don\'t match.', 'error'); return; }
    later(() => {
      s().protectSheet(sheet.id, true, { password: hashPassword(pw), allow });
      s().toast(`${sheet.name} is protected${pw ? ' with a password' : ''}.`, 'success');
      onClose();
    }, setBusy);
  };
  return (
    <Modal title="Protect Sheet" onClose={onClose} width={460}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={busy || pw !== pw2} onClick={protect}>{busy ? 'Protecting…' : 'OK'}</Btn></>}>
      <p className="mb-3 text-sm text-slate-600">Protect the worksheet and contents of locked cells. Cells are locked unless you unlock them (Format Cells &gt; Protection, or the buttons below).</p>
      <div className="grid grid-cols-2 gap-2">
        <Field label="Password to unprotect (optional)"><TextInput type="password" value={pw} onChange={e => setPw(e.target.value)} autoComplete="new-password" /></Field>
        <Field label="Reenter password"><TextInput type="password" value={pw2} onChange={e => setPw2(e.target.value)} autoComplete="new-password" /></Field>
      </div>
      <p className="mt-1 text-xs text-slate-500">Only a hash of the password is saved. If you lose it, the sheet can't be unprotected.</p>
      <div className="mt-3 text-sm font-medium text-slate-700">Allow all users of this worksheet to:</div>
      <div className="mt-1 max-h-56 overflow-auto rounded border border-slate-200 p-2">
        {PROTECTION_OPTION_LABELS.map(o => (
          <div key={o.key}><Checkbox checked={allow[o.key]} onChange={b => setAllow(a => ({ ...a, [o.key]: b }))} label={o.label} /></div>
        ))}
      </div>
      <div className="mt-3 flex flex-wrap gap-2">
        <Btn size="sm" onClick={() => { s().setUnlocked(sheet.id, range, true); s().toast(`Unlocked ${rangeToA1(range)} for editing.`, 'success'); }}>Unlock selected cells ({rangeToA1(range)})</Btn>
        <Btn size="sm" variant="ghost" onClick={() => s().setUnlocked(sheet.id, range, false)}>Lock them again</Btn>
        <Btn size="sm" variant="ghost" onClick={() => useUi.getState().open('allowEditRanges')}>Allow Edit Ranges…</Btn>
      </div>
      <p className="mt-2 text-xs text-slate-500">{Object.keys(sheet.unlocked ?? {}).length} unlocked cell(s) on this sheet.</p>
    </Modal>
  );
}

/** Review > Protect Workbook: the structure (sheets can't be added, deleted, renamed, moved or hidden). */
export function ProtectWorkbookDialog({ onClose }: { onClose: () => void }) {
  const prot = useStore(st => st.wb.protection);
  const [pw, setPw] = useState('');
  const [pw2, setPw2] = useState('');
  const [busy, setBusy] = useState(false);
  if (prot?.structure) {
    const go = () => later(() => { if (s().protectWorkbook(false, pw)) { s().toast('The workbook structure is no longer protected.', 'success'); onClose(); } }, setBusy);
    return (
      <Modal title="Unprotect Workbook" onClose={onClose} width={400}
        footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={busy} onClick={go}>{busy ? 'Checking…' : 'OK'}</Btn></>}>
        {prot.password
          ? <Field label="Password"><TextInput type="password" autoFocus value={pw} onChange={e => setPw(e.target.value)} onKeyDown={e => { if (e.key === 'Enter') go(); }} autoComplete="off" /></Field>
          : <p className="text-sm text-slate-600">The workbook structure is protected without a password.</p>}
      </Modal>
    );
  }
  const go = () => {
    if (pw !== pw2) { s().toast('The passwords don\'t match.', 'error'); return; }
    later(() => { s().protectWorkbook(true, pw); s().toast('Workbook structure protected: sheets can\'t be added, deleted, renamed, moved or hidden.', 'success'); onClose(); }, setBusy);
  };
  return (
    <Modal title="Protect Structure and Windows" onClose={onClose} width={420}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={busy || pw !== pw2} onClick={go}>{busy ? 'Protecting…' : 'OK'}</Btn></>}>
      <Checkbox checked onChange={() => undefined} label="Structure" />
      <p className="mb-3 mt-1 text-xs text-slate-500">Sheets can't be added, deleted, renamed, moved, hidden or unhidden.</p>
      <div className="grid grid-cols-2 gap-2">
        <Field label="Password (optional)"><TextInput type="password" value={pw} onChange={e => setPw(e.target.value)} autoComplete="new-password" /></Field>
        <Field label="Reenter password"><TextInput type="password" value={pw2} onChange={e => setPw2(e.target.value)} autoComplete="new-password" /></Field>
      </div>
    </Modal>
  );
}

/** Review > Allow Edit Ranges: ranges people may change while the sheet is protected. */
export function AllowEditRangesDialog({ onClose }: { onClose: () => void }) {
  const sheet = useStore(st => st.wb.sheets.find(x => x.id === st.activeSheetId) ?? st.wb.sheets[0]);
  const [list, setList] = useState<AllowEditRange[]>(sheet.allowRanges ?? []);
  const [name, setName] = useState(`Range${(sheet.allowRanges?.length ?? 0) + 1}`);
  const [ref, setRef] = useState(rangeToA1(s().selectedRange(sheet.id)));
  const [pw, setPw] = useState('');
  const [busy, setBusy] = useState(false);
  const locked = !!sheet.protected;
  const add = () => {
    const range = parseRange(ref.replace(/^=/, '').replace(/\$/g, '').trim());
    if (!range) { s().toast('Type a range like B2:D10.', 'error'); return; }
    later(() => {
      setList(l => [...l, { id: newId('er'), name: name.trim() || 'Range', range, ...(pw ? { password: hashPassword(pw) } : {}) }]);
      setName(`Range${list.length + 2}`); setPw('');
    }, setBusy);
  };
  return (
    <Modal title="Allow Users to Edit Ranges" onClose={onClose} width={520}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={locked || busy} onClick={() => { s().setAllowRanges(sheet.id, list); onClose(); }}>OK</Btn></>}>
      {locked && <p className="mb-2 rounded bg-amber-50 px-2 py-1 text-xs text-amber-800">Unprotect the sheet to change its edit ranges.</p>}
      <p className="mb-2 text-sm text-slate-600">Ranges unlocked by a password (or by none) when the sheet is protected.</p>
      <div className="mb-3 max-h-40 overflow-auto rounded border border-slate-200">
        {!list.length && <div className="px-2 py-3 text-xs text-slate-400">No ranges yet.</div>}
        {list.map(a => (
          <div key={a.id} className="flex items-center gap-2 border-b border-slate-100 px-2 py-1 text-sm last:border-b-0">
            <span className="flex-1 truncate">{a.name}</span>
            <span className="font-mono text-xs text-slate-500">{rangeToA1(a.range)}</span>
            {a.password && <Lock className="h-3.5 w-3.5 text-slate-400" aria-label="Has a password" />}
            <button type="button" aria-label={`Delete ${a.name}`} disabled={locked} className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600 disabled:opacity-30" onClick={() => setList(l => l.filter(x => x.id !== a.id))}><Trash2 className="h-3.5 w-3.5" /></button>
          </div>
        ))}
      </div>
      <div className="grid grid-cols-[1fr_1fr_1fr_auto] items-end gap-2">
        <Field label="Title"><TextInput value={name} onChange={e => setName(e.target.value)} disabled={locked} /></Field>
        <Field label="Refers to cells"><TextInput value={ref} onChange={e => setRef(e.target.value)} className="font-mono" disabled={locked} /></Field>
        <Field label="Range password"><TextInput type="password" value={pw} onChange={e => setPw(e.target.value)} disabled={locked} autoComplete="new-password" /></Field>
        <Btn disabled={locked || busy} onClick={add}><Plus className="h-4 w-4" />New</Btn>
      </div>
    </Modal>
  );
}

/** Typing into a protected cell of an edit range with a password: ask for it once. */
export function UnlockRangeDialog({ onClose, rangeId }: { onClose: () => void; rangeId: string }) {
  const sheet = activeSheet();
  const a = sheet.allowRanges?.find(x => x.id === rangeId);
  const [pw, setPw] = useState('');
  const [busy, setBusy] = useState(false);
  if (!a) return null;
  const go = () => later(() => {
    if (!checkPassword(pw, a.password)) { s().toast('The password you supplied is not correct.', 'error'); return; }
    openAllowRange(a.id);
    s().toast(`${a.name} (${rangeToA1(a.range)}) can be edited now.`, 'success');
    onClose();
  }, setBusy);
  return (
    <Modal title="Unlock Range" onClose={onClose} width={380}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={busy} onClick={go}>OK</Btn></>}>
      <p className="mb-2 text-sm text-slate-600">A range you are trying to change ({a.name}, {rangeToA1(a.range)}) requires a password.</p>
      <Field label="Password"><TextInput type="password" autoFocus value={pw} onChange={e => setPw(e.target.value)} onKeyDown={e => { if (e.key === 'Enter') go(); }} autoComplete="off" /></Field>
    </Modal>
  );
}

/** Data > Filter views > Manage: show, rename, duplicate and delete the sheet's filter views. */
export function FilterViewsDialog({ onClose }: { onClose: () => void }) {
  const sheet = useStore(st => st.wb.sheets.find(x => x.id === st.activeSheetId) ?? st.wb.sheets[0]);
  const views = filterViewsOf(sheet);
  const [names, setNames] = useState<Record<string, string>>({});
  return (
    <Modal title="Filter views" onClose={onClose} width={520}
      footer={<><Btn onClick={() => s().createFilterView()}><Plus className="h-4 w-4" />New from the current filter</Btn><span className="flex-1" />{sheet.activeFilterView && <Btn onClick={() => s().showFilterView(null)}>Close filter view</Btn>}<Btn variant="primary" onClick={onClose}>Done</Btn></>}>
      <p className="mb-2 text-sm text-slate-600">Each view keeps its own filters and sort. Showing one leaves the sheet's own filter as it is.</p>
      {!views.length && <div className="rounded border border-dashed border-slate-300 px-3 py-6 text-center text-sm text-slate-500">No filter views on {sheet.name} yet.</div>}
      <div className="space-y-1">
        {views.map(v => {
          const shown = sheet.activeFilterView === v.id;
          const n = names[v.id] ?? v.name;
          const conds = Object.keys(v.filter.criteria).length;
          return (
            <div key={v.id} className={'flex items-center gap-2 rounded border px-2 py-1.5 ' + (shown ? 'border-blue-300 bg-blue-50' : 'border-slate-200')}>
              <TextInput aria-label="Filter view name" value={n} className="h-7 flex-1" onChange={e => setNames(m => ({ ...m, [v.id]: e.target.value }))}
                onBlur={() => { if (n.trim() && n !== v.name) s().renameFilterView(v.id, n); setNames(m => { const x = { ...m }; delete x[v.id]; return x; }); }}
                onKeyDown={e => { if (e.key === 'Enter') (e.target as HTMLInputElement).blur(); }} />
              <span className="w-28 shrink-0 text-xs text-slate-500">{rangeToA1(v.filter.range)} · {conds} filter{conds === 1 ? '' : 's'}{v.sort?.length ? ' · sorted' : ''}</span>
              <Btn size="sm" variant={shown ? 'primary' : 'secondary'} onClick={() => s().showFilterView(shown ? null : v.id)}><Eye className="h-3.5 w-3.5" />{shown ? 'Shown' : 'Show'}</Btn>
              <button type="button" aria-label={`Duplicate ${v.name}`} className="rounded p-1 text-slate-500 hover:bg-slate-100" onClick={() => s().duplicateFilterView(v.id)}><Copy className="h-3.5 w-3.5" /></button>
              <button type="button" aria-label={`Delete ${v.name}`} className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600" onClick={() => s().deleteFilterView(v.id)}><Trash2 className="h-3.5 w-3.5" /></button>
            </div>
          );
        })}
      </div>
    </Modal>
  );
}
