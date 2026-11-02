// Trust & security: the open workbook's code and connections (trusted or not), what MeeBI's
// encryption and passwords do and do not protect, where data is kept, every way MeeBI uses the
// network, and the CSV export mode. Also the bar shown over a restricted workbook.

import { useState } from 'react';
import { ShieldAlert, ShieldCheck, Lock, Globe, HardDrive, FileDown, Code2 } from 'lucide-react';
import { Modal, Btn, Checkbox, cx } from '../common';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import {
  useTrust, trustWorkbook, distrustWorkbook, forgetAllTrust, trustedCount, activeContent,
  CAPABILITY_LABEL, SCRIPT_ISOLATION, type ActiveItem, type Capability,
} from '../../security/trust';
import { csvMode, setCsvMode, CSV_MODE_LABEL, type CsvMode } from '../../security/csvSafety';
import { assistAllowed, setAssistAllowed } from '../../macros/assist';
import { isDesktop } from '../../desktop';

const KIND_LABEL: Record<ActiveItem['kind'], string> = {
  macro: 'JavaScript macro', 'python-macro': 'Python macro', 'python-cells': 'Python cells', 'python-visual': 'Python visual',
  'python-script': 'Code studio Python', automation: 'Automation', query: 'Data connection', 'web-table': 'Web table', 'web-images': 'Web pictures',
};

const CAP_TONE: Record<Capability, string> = {
  read: 'bg-slate-100 text-slate-700', change: 'bg-blue-100 text-blue-800', network: 'bg-amber-100 text-amber-800',
  files: 'bg-violet-100 text-violet-800', storage: 'bg-red-100 text-red-800', page: 'bg-red-100 text-red-800',
};

const BAR_LABEL: Record<ActiveItem['kind'], string> = {
  macro: 'macros', 'python-macro': 'Python', 'python-cells': 'Python', 'python-visual': 'Python', 'python-script': 'Python',
  automation: 'automations', query: 'data connections', 'web-table': 'web tables', 'web-images': 'web pictures',
};

/** The bar over a workbook whose code and connections are off until trusted. */
export function TrustBar() {
  const restricted = useTrust(t => t.restricted);
  const items = useTrust(t => t.items);
  if (!restricted) return null;
  const kinds = [...new Set(items.map(i => BAR_LABEL[i.kind]))];
  return (
    <div role="status" className="flex flex-wrap items-center gap-2 border-b border-amber-200 bg-amber-50 px-3 py-1.5 text-xs text-amber-900">
      <ShieldAlert className="h-4 w-4 shrink-0 text-amber-600" aria-hidden="true" />
      <span className="min-w-0 flex-1">
        <strong>Restricted:</strong> this workbook came from a file. Its {kinds.slice(0, 3).join(', ')}{kinds.length > 3 ? ' and more' : ''} stay off until you trust it. Data, formulas and reports work as usual.
      </span>
      <Btn size="sm" variant="ghost" onClick={() => useUi.getState().open('security')}>Review</Btn>
      <Btn size="sm" variant="primary" onClick={() => trustWorkbook(useStore.getState().wb)}>Trust this workbook</Btn>
    </div>
  );
}

function Section({ icon, title, children }: { icon: React.ReactNode; title: string; children: React.ReactNode }) {
  return (
    <section className="space-y-1.5 rounded-xl border border-slate-200 bg-white p-3.5">
      <h3 className="flex items-center gap-2 text-xs font-bold text-slate-800">{icon}{title}</h3>
      <div className="space-y-1.5 text-[11px] leading-relaxed text-slate-600">{children}</div>
    </section>
  );
}

export function SecurityDialog({ onClose }: { onClose: () => void }) {
  const wb = useStore(s => s.wb);
  const trust = useTrust();
  const items = trust.wbId === wb.id ? trust.items : activeContent(wb);
  const [mode, setMode] = useState<CsvMode>(() => csvMode());
  const [assist, setAssist] = useState(() => assistAllowed());
  const [count, setCount] = useState(() => trustedCount());
  const web = !isDesktop();

  return (
    <Modal title="Trust & security" onClose={onClose} width={680}>
      <div className="space-y-3">
        <Section icon={trust.restricted ? <ShieldAlert className="h-4 w-4 text-amber-600" /> : <ShieldCheck className="h-4 w-4 text-emerald-600" />} title="This workbook's code and connections">
          {!items.length ? (
            <p>This workbook has no macros, Python, automations or web connections. Nothing in it runs code or contacts the internet by itself.</p>
          ) : (
            <>
              <p>
                {trust.restricted
                  ? 'Restricted: the workbook came from a file, so everything below stays off until you trust it. Trust is remembered on this device for this exact code; if the file changes, MeeBI asks again.'
                  : 'Allowed to run: you made this workbook here, or you trusted it.'}
              </p>
              <ul className="divide-y divide-slate-100 rounded-lg border border-slate-200">
                {items.map((it, i) => (
                  <li key={i} className="flex flex-wrap items-center gap-1.5 px-2.5 py-1.5">
                    <span className="font-semibold text-slate-800">{it.name}</span>
                    <span className="text-slate-400">{KIND_LABEL[it.kind]}</span>
                    <span className="flex-1" />
                    {it.can.map(c => <span key={c} className={cx('rounded px-1.5 py-0.5 text-[10px] font-semibold', CAP_TONE[c])}>{CAPABILITY_LABEL[c]}</span>)}
                    {it.hosts?.length ? <span className="w-full text-[10px] text-slate-500">Contacts: {it.hosts.join(', ')}</span> : null}
                  </li>
                ))}
              </ul>
              <p className="text-slate-500">What each item can do is worked out by reading its code. {SCRIPT_ISOLATION.js} {SCRIPT_ISOLATION.python}</p>
              <div className="flex flex-wrap gap-2 pt-1">
                {trust.restricted
                  ? <Btn variant="primary" size="sm" onClick={() => { trustWorkbook(wb); setCount(trustedCount()); }}>Trust this workbook</Btn>
                  : <Btn size="sm" onClick={() => { distrustWorkbook(wb); setCount(trustedCount()); }}>Turn its code off again</Btn>}
              </div>
            </>
          )}
          <div className="flex flex-wrap items-center gap-2 border-t border-slate-100 pt-2">
            <span>{count ? `${count} trusted workbook${count === 1 ? '' : 's'} remembered on this device.` : 'No trusted workbooks remembered on this device.'}</span>
            {count > 0 && <Btn size="sm" variant="ghost" onClick={() => { forgetAllTrust(); setCount(0); }}>Forget all</Btn>}
          </div>
        </Section>

        <Section icon={<Lock className="h-4 w-4 text-blue-600" />} title="Passwords and encryption">
          <p><strong>Encrypted files.</strong> File &gt; Save copy with a password, Backups &gt; Back up with a password, and encrypted .tank formula files use AES-256-GCM with a key made from your password (PBKDF2-SHA-256, 600,000 rounds, a new random salt and nonce for every file). Without the password nobody can read them, MeeBI included, and a file changed after saving is refused. <strong>A lost password cannot be recovered.</strong></p>
          <p><strong>Not encryption.</strong> A .tank file exported without a password is only scrambled: anyone with MeeBI can open it. Sheet and workbook protection, hidden sheets and hidden columns stop accidental edits in MeeBI and Excel, but the data is still in the file. None of these is access control: someone who has the file or this device can read the data.</p>
        </Section>

        <Section icon={<HardDrive className="h-4 w-4 text-violet-600" />} title="Where your work is kept">
          <p>Workbooks you open are saved automatically in this {web ? "browser's" : "app's"} storage on this device. That copy is <strong>not encrypted</strong>: anyone who can use this {web ? 'browser profile, or a browser extension with access to this site,' : 'computer account'} can read it. Browser storage is also <strong>not a backup</strong>: clearing site data, a full disk, or losing the device removes it. Keep backups somewhere else (Storage &amp; backups).</p>
        </Section>

        <Section icon={<Globe className="h-4 w-4 text-amber-600" />} title="When MeeBI uses the network">
          <ul className="list-disc space-y-1 pl-4">
            <li>MeeBI&apos;s own files (the app, Python and its packages) load from {web ? 'the MeeBI website' : 'inside the desktop app'}. Your workbooks are never uploaded.</li>
            {web && <li><strong>Usage statistics:</strong> the website counts page views and measures loading speed (Vercel Analytics and Speed Insights): the page address, browser, device type and country. No workbook content, file names or sheet data.</li>}
            {web && (
              <li>
                <strong>English helper:</strong> when the built-in English reader can&apos;t follow a sentence, the sentence and your sheet and column names (never cell values) go to MeeBI&apos;s server, which asks Google&apos;s Gemini model to rephrase it.
                <Checkbox className="mt-1" checked={assist} onChange={b => { setAssistAllowed(b); setAssist(b); }} label="Let MeeBI send sentences it can't follow to the English helper (off unless you turn it on)" />
              </li>
            )}
            <li><strong>Data connections you set up</strong> (web files, REST, OData, databases) contact their address only when you refresh them. In a workbook from a file they wait until you trust it.</li>
            <li><strong>Currency rates</strong> come from open.er-api.com or frankfurter.app when you refresh them.</li>
            <li><strong>Pictures from web addresses</strong> (=IMAGE) are loaded from their address, which tells that server the workbook was opened. Off in a restricted workbook.</li>
            <li><strong>A local AI model</strong> (Ollama) is contacted only if you turn it on, at the address you give.</li>
          </ul>
        </Section>

        <Section icon={<FileDown className="h-4 w-4 text-emerald-600" />} title="CSV exports">
          <p>Text starting with = + - or @ runs as a formula when a CSV opens in Excel, Google Sheets or LibreOffice, which a crafted value can use to leak data. Choose how MeeBI writes such text:</p>
          {(['protect', 'raw'] as CsvMode[]).map(m => (
            <label key={m} className="flex cursor-pointer items-start gap-2">
              <input type="radio" name="csv-mode" className="mt-0.5" checked={mode === m} onChange={() => { setCsvMode(m); setMode(m); }} />
              <span>{CSV_MODE_LABEL[m]}</span>
            </label>
          ))}
          <p className="text-slate-500">Applies to sheet and visual CSV downloads and automation exports. Big tables (DuckDB) are written exactly as they are.</p>
        </Section>

        <Section icon={<Code2 className="h-4 w-4 text-slate-600" />} title="Limits of these protections">
          <p>MeeBI refuses archive files that unpack to more than 3 GB or hold more than 20,000 parts, opens only web, email and phone links from cells, and {web ? 'sets a Content Security Policy that stops pages from framing it and blocks scripts from other sites' : 'runs inside the desktop app'}. These lower the risk from files you open; they have not been independently audited. See docs/SECURITY.md in the MeeBI repository for the details.</p>
        </Section>
      </div>
    </Modal>
  );
}

/** A "Privacy & security" link that opens the panel by itself (the start screen has no dialog host). */
export function PrivacyLink({ className }: { className?: string }) {
  const [open, setOpen] = useState(false);
  return (
    <>
      <button type="button" className={className} onClick={() => setOpen(true)}>Privacy &amp; security</button>
      {open && <SecurityDialog onClose={() => setOpen(false)} />}
    </>
  );
}
