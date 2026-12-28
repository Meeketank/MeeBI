import { useEffect, useState } from 'react';
import { create } from 'zustand';
import { ArrowLeft, BarChart3, ExternalLink, HardDrive, LogOut, ShieldCheck, Trash2, AlertTriangle, Loader2, Check, LayoutGrid } from 'lucide-react';
import { account, useAccount } from '../../cloud/account/account';
import { meeApps } from '../../cloud/account/config';
import { isDesktop } from '../../desktop';
import { useStore } from '../../store/store';
import { Btn, Modal, TextInput, cx } from '../common';
import { Avatar, ProfileFields, useProfileForm, signOutWithToast } from './profileParts';

// The MeeBuilds profile: its own page (address #meegroup), not a dialog. MeeBuilds is the one account behind
// MeeBI, MeeForms, MeeSite and every MeeBuilds Application, so this page shows the shared details and is where the account is deleted.

const HASH = '#meegroup';
const usePage = create<{ open: boolean }>(() => ({ open: typeof location !== 'undefined' && location.hash.toLowerCase() === HASH }));

/** Opens the MeeBuilds profile page; `section: 'delete'` scrolls to the Delete MeeBuilds account card. */
export function openMeeGroupPage(section?: 'delete') {
  if (!usePage.getState().open) {
    try { history.pushState({ meegroup: true }, '', HASH); } catch { /* sandboxed */ }
    usePage.setState({ open: true });
  }
  if (section === 'delete') {
    // the page mounts on the next render; wait for the card, then bring it into view
    let tries = 0;
    const go = () => {
      const el = document.getElementById('mg-delete');
      if (el) el.scrollIntoView({ block: 'center', behavior: 'smooth' });
      else if (++tries < 20) requestAnimationFrame(go);
    };
    requestAnimationFrame(go);
  }
}
function closeMeeGroupPage() {
  if (!usePage.getState().open) return;
  usePage.setState({ open: false });
  try {
    if ((history.state as { meegroup?: boolean } | null)?.meegroup) history.back();
    else history.replaceState(null, '', location.pathname + location.search);
  } catch { /* sandboxed */ }
}
if (typeof window !== 'undefined') {
  window.addEventListener('popstate', () => usePage.setState({ open: location.hash.toLowerCase() === HASH }));
  window.addEventListener('hashchange', () => usePage.setState({ open: location.hash.toLowerCase() === HASH }));
}

/** Mounted once, in App. */
export function MeeGroupPage() {
  const open = usePage(s => s.open);
  const a = useAccount();
  useEffect(() => {
    if (!open) return;
    const k = (e: KeyboardEvent) => { if (e.key === 'Escape' && !document.querySelector('[role="dialog"]')) closeMeeGroupPage(); };
    document.addEventListener('keydown', k);
    return () => document.removeEventListener('keydown', k);
  }, [open]);
  if (!open || isDesktop()) return null;
  return (
    <div role="region" aria-label="MeeBuilds profile" className="anim-fade fixed inset-0 z-[800] overflow-y-auto bg-slate-50">
      <div className="sticky top-0 z-10 border-b border-slate-200/80 bg-white/85 backdrop-blur">
        <div className="mx-auto flex h-12 max-w-3xl items-center gap-2 px-4">
          <Btn variant="ghost" onClick={closeMeeGroupPage}><ArrowLeft aria-hidden className="h-4 w-4" />Back to MeeBI</Btn>
          <span className="ml-auto text-xs font-semibold tracking-wide text-slate-500">MeeBuilds</span>
        </div>
      </div>
      {a.user && a.status !== 'off' ? <Profile /> : <SignedOut busy={a.status === 'signingIn' || a.status === 'restoring'} />}
    </div>
  );
}

function SignedOut({ busy }: { busy: boolean }) {
  return (
    <div className="mx-auto max-w-md px-4 py-16 text-center">
      <span className="mx-auto mb-4 flex h-14 w-14 items-center justify-center rounded-2xl bg-gradient-to-br from-blue-500 to-violet-600 text-white shadow-lg"><ShieldCheck aria-hidden className="h-7 w-7" /></span>
      <h1 className="text-xl font-bold text-slate-900">Your MeeBuilds profile</h1>
      <p className="mt-1 text-sm text-slate-600">One Google sign-in for MeeBI, MeeForms, MeeSite and every MeeBuilds Application. Sign in to see your details.</p>
      <Btn variant="primary" className="mt-5" disabled={busy} onClick={() => void account.signIn()}>{busy ? <Loader2 aria-hidden className="h-4 w-4 animate-spin" /> : null}Sign in with Google</Btn>
    </div>
  );
}

const card = 'rounded-2xl bg-white p-4 shadow-sm ring-1 ring-slate-200/80 sm:p-5';

function Profile() {
  const a = useAccount();
  const u = a.user!;
  const form = useProfileForm();
  const [deleting, setDeleting] = useState(false);
  return (
    <main className="mb-stagger mx-auto max-w-3xl space-y-4 px-3 py-4 pb-16 sm:px-4">
      <header className="relative overflow-hidden rounded-2xl px-4 py-3 text-white shadow-lg sm:px-5 sm:py-4"
        style={{ background: 'radial-gradient(70% 130% at 0% 0%,rgba(59,130,246,.55),rgba(59,130,246,0) 60%),radial-gradient(60% 140% at 100% 100%,rgba(139,92,246,.45),rgba(139,92,246,0) 60%),#0b1220' }}>
        <div aria-hidden className="pointer-events-none absolute -right-10 -top-12 h-44 w-44 rounded-full bg-cyan-400/20 blur-2xl" />
        <div className="relative flex items-center gap-3">
          <Avatar name={u.name} picture={u.picture} size="h-11 w-11" text="text-lg" className="ring-2 ring-white/30" />
          <div className="min-w-0 flex-1">
            <h1 className="truncate text-lg font-bold tracking-tight">{u.name || u.email}</h1>
            <p className="truncate text-xs text-slate-300">{u.email}{(u.jobTitle || u.organization) ? ` · ${[u.jobTitle, u.organization].filter(Boolean).join(' · ')}` : ''}</p>
          </div>
          <span className="hidden shrink-0 items-center gap-1 rounded-full bg-white/10 px-2.5 py-1 text-[11px] font-semibold ring-1 ring-white/15 sm:inline-flex"><ShieldCheck aria-hidden className="h-3.5 w-3.5 text-cyan-300" />MeeBuilds account</span>
        </div>
      </header>

      <section className={card} aria-labelledby="mg-details">
        <div className="mb-4 flex flex-wrap items-start justify-between gap-2">
          <div><h2 id="mg-details" className="text-base font-semibold text-slate-900">Your details</h2>
            <p className="text-sm text-slate-600">The same in all eleven MeeBuilds Applications: MeeBI, MeeForms, MeeSite, MeeCut, MeePDF, MeeBG, MeeDwell, MeePic, MeeDoc, MeeSlide and MeeDraw. Change them here or in any MeeBuilds Application.</p></div>
          {a.profile === 'shared' && <span className="inline-flex items-center gap-1 rounded-full bg-emerald-50 px-2.5 py-1 text-[11px] font-medium text-emerald-700 ring-1 ring-emerald-200"><Check aria-hidden className="h-3 w-3" />Shared across MeeBuilds Applications</span>}
        </div>
        <ProfileFields form={form} />
        <div className="mt-4 flex flex-wrap items-center justify-end gap-2">
          <Btn onClick={() => { closeMeeGroupPage(); signOutWithToast(); }}><LogOut aria-hidden className="h-4 w-4" />Sign out</Btn>
          <Btn variant="primary" disabled={form.busy || !form.name.trim() || !(form.dirty || form.saved)} onClick={() => void form.save()}>{form.busy ? 'Saving…' : form.saved && !form.dirty ? <><Check aria-hidden className="h-4 w-4" />Saved</> : 'Save details'}</Btn>
        </div>
      </section>

      <div className="grid gap-5 sm:grid-cols-2">
        <section className={card} aria-labelledby="mg-apps">
          <h2 id="mg-apps" className="mb-3 text-base font-semibold text-slate-900">Your MeeBuilds Applications</h2>
          <ul className="space-y-2">
            <li className="flex items-center gap-3 rounded-xl bg-blue-50/70 p-3 ring-1 ring-blue-100">
              <span className="flex h-9 w-9 items-center justify-center rounded-lg bg-blue-600 text-white"><BarChart3 aria-hidden className="h-4 w-4" /></span>
              <span className="min-w-0 flex-1"><span className="block text-sm font-semibold text-slate-800">MeeBI</span><span className="block text-xs text-slate-500">You are here</span></span>
            </li>
            {meeApps().filter(a => a.id !== 'meebi').map(a => (
              <li key={a.id}>{a.soon
                ? <div className="flex items-center gap-3 rounded-xl p-3 ring-1 ring-slate-200"><span className="flex h-9 w-9 items-center justify-center rounded-lg bg-slate-400 text-white"><LayoutGrid aria-hidden className="h-4 w-4" /></span><span className="min-w-0 flex-1"><span className="block text-sm font-semibold text-slate-800">{a.name}</span><span className="block text-xs text-slate-500">Coming soon</span></span></div>
                : <a href={a.url} target="_blank" rel="noopener" className="flex items-center gap-3 rounded-xl p-3 ring-1 ring-slate-200 transition hover:bg-slate-50 hover:ring-violet-200">
                  <span className="flex h-9 w-9 items-center justify-center rounded-lg bg-violet-600 text-white"><LayoutGrid aria-hidden className="h-4 w-4" /></span>
                  <span className="min-w-0 flex-1"><span className="block text-sm font-semibold text-slate-800">{a.name}</span><span className="block text-xs text-slate-500">{a.blurb}</span></span>
                  <ExternalLink aria-hidden className="h-4 w-4 text-slate-400" /></a>}</li>
            ))}
          </ul>
        </section>
        <section className={card} aria-labelledby="mg-data">
          <h2 id="mg-data" className="mb-1 text-base font-semibold text-slate-900">Where your data lives</h2>
          <p className="flex gap-2 text-sm text-slate-600"><HardDrive aria-hidden className="mt-0.5 h-4 w-4 shrink-0 text-slate-400" />MeeBuilds keeps only your sign-in and these details. Your workbooks stay on this device or in your own Google Drive, and are never sent to MeeBuilds.</p>
        </section>
      </div>

      <section className="rounded-2xl border border-red-200 bg-gradient-to-br from-red-50 to-white p-4 sm:p-5" aria-labelledby="mg-delete">
        <h2 id="mg-delete" className="text-base font-semibold text-red-800">Delete MeeBuilds account</h2>
        <p className="mt-1 text-sm text-red-900/80">Deletes your one account for every MeeBuilds Application, with everything MeeBuilds holds for you. Files in your Google Drive and on this device stay yours.</p>
        <Btn variant="danger" className="mt-4" onClick={() => setDeleting(true)}><Trash2 aria-hidden className="h-4 w-4" />Delete MeeBuilds account…</Btn>
      </section>
      {deleting && <DeleteDialog email={u.email} onClose={() => setDeleting(false)} />}
    </main>
  );
}

function DeleteDialog({ email, onClose }: { email: string; onClose: () => void }) {
  const [typed, setTyped] = useState('');
  const [busy, setBusy] = useState(false);
  const [err, setErr] = useState('');
  const match = typed.trim().toLowerCase() === email.toLowerCase();
  const go = async () => {
    setBusy(true); setErr('');
    try {
      await account.deleteAccount(typed);
      closeMeeGroupPage();
      useStore.getState().toast('Your MeeBuilds account was deleted from every MeeBuilds Application. Your workbooks and Drive files are still yours.', 'success', undefined, 9000);
    } catch (e) { setErr((e as Error).message); setBusy(false); }
  };
  return (
    <Modal title={<span className="flex items-center gap-2"><AlertTriangle aria-hidden className="h-4 w-4 text-red-600" />Delete your MeeBuilds account?</span>} onClose={() => { if (!busy) onClose(); }} width={540}
      footer={<><Btn onClick={onClose} disabled={busy}>Keep my account</Btn><Btn variant="danger" disabled={!match || busy} onClick={() => void go()}>{busy ? <><Loader2 aria-hidden className="h-4 w-4 animate-spin" />Deleting…</> : 'Confirm with Google and delete'}</Btn></>}>
      <div className="space-y-4">
        <p className="text-sm text-slate-700">This is the one account you use for MeeBI, MeeForms, MeeSite and every MeeBuilds Application. Deleting it here deletes it everywhere, and it cannot be undone.</p>
        <div className="grid gap-3 sm:grid-cols-2">
          <div className="rounded-xl bg-red-50 p-3 ring-1 ring-red-100"><p className="mb-1.5 text-[11px] font-bold uppercase tracking-wide text-red-700">Deleted for good</p>
            <ul className="space-y-1 text-xs leading-relaxed text-slate-700">
              <li>• Your MeeBuilds sign-in for every MeeBuilds Application</li>
              <li>• Your MeeBuilds profile (name, phone, organisation, role)</li>
              <li>• Your MeeForms forms, published links and responses kept on MeeForms</li>
              <li>• Team spaces you own in MeeForms</li>
            </ul></div>
          <div className="rounded-xl bg-emerald-50 p-3 ring-1 ring-emerald-100"><p className="mb-1.5 text-[11px] font-bold uppercase tracking-wide text-emerald-700">Stays yours</p>
            <ul className="space-y-1 text-xs leading-relaxed text-slate-700">
              <li>• Every file in your Google Drive, including MeeBI workbooks and the “MeeForms” folder</li>
              <li>• Workbooks saved on this device</li>
              <li>• Your Google account itself</li>
            </ul></div>
        </div>
        <label className="block text-sm"><span className="mb-1 block font-medium text-slate-700">Type <span className="font-mono text-slate-900">{email}</span> to confirm</span>
          <TextInput value={typed} onChange={e => setTyped(e.target.value)} autoComplete="off" autoCapitalize="none" spellCheck={false} disabled={busy} autoFocus /></label>
        <p className="text-xs text-slate-500">Next, Google asks you to sign in once more, to be sure it is you.</p>
        {err && <p role="alert" className={cx('rounded-lg bg-red-50 px-3 py-2 text-sm text-red-700')}>{err}</p>}
      </div>
    </Modal>
  );
}
