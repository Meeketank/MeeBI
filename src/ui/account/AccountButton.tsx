import { useEffect, useState } from 'react';
import { LogOut, UserRound, ExternalLink, Loader2, ClipboardList } from 'lucide-react';
import { account, useAccount } from '../../cloud/account/account';
import { meeFormsUrl } from '../../cloud/account/config';
import { isDesktop } from '../../desktop';
import { useStore } from '../../store/store';
import { Menu, Modal, Btn, Field, TextInput, cx, inputCls } from '../common';
import { dialCountries, splitPhone, joinPhone, defaultCountry } from '../../cloud/account/phone';

// Sign in with the Meeket account (the same one MeeForms uses). Web only: the desktop app keeps working
// without an account, as before.

function Avatar({ name, picture, size = 'h-6 w-6' }: { name: string; picture: string | null; size?: string }) {
  const [bad, setBad] = useState(false);
  if (picture && !bad) return <img src={picture} alt="" referrerPolicy="no-referrer" onError={() => setBad(true)} className={cx(size, 'shrink-0 rounded-full object-cover')} />;
  return <span aria-hidden className={cx(size, 'flex shrink-0 items-center justify-center rounded-full bg-gradient-to-br from-blue-500 to-violet-600 text-[11px] font-semibold text-white')}>{(name || '?').slice(0, 1).toUpperCase()}</span>;
}

/** The sign-in button, or the signed-in person's menu. `tone="dark"` for the navy home screen. */
export function AccountButton({ tone = 'light', className }: { tone?: 'light' | 'dark'; className?: string }) {
  const a = useAccount();
  const [profileOpen, setProfileOpen] = useState(false);
  useEffect(() => { if (a.error) { useStore.getState().toast(a.error, 'error', undefined, 9000); account.clearError(); } }, [a.error]);
  if (isDesktop()) return null;
  const dark = tone === 'dark';

  if (!a.user || a.status === 'off') {
    const busy = a.status === 'signingIn';
    return (
      <button type="button" disabled={busy} onClick={() => void account.signIn()} title="Sign in with your Meeket account (the same Google login as MeeForms)"
        className={cx('inline-flex h-8 shrink-0 items-center gap-1.5 whitespace-nowrap rounded-full border px-2.5 text-xs font-medium shadow-sm transition-colors focus:outline-none focus-visible:ring-2 focus-visible:ring-blue-500 disabled:opacity-60',
          dark ? 'border-white/15 bg-white/10 text-white hover:bg-white/20' : 'border-slate-200 bg-white text-slate-700 hover:border-blue-300 hover:bg-blue-50 hover:text-blue-700', className)}>
        {busy ? <Loader2 aria-hidden className="h-3.5 w-3.5 animate-spin" /> : <GoogleMark />}
        <span className="max-sm:sr-only">{busy ? 'Signing in…' : 'Sign in'}</span>
      </button>
    );
  }

  const u = a.user;
  return (
    <>
      <Menu align="end" className={className} trigger={() => (
        <button type="button" aria-label={`Meeket account: ${u.name || u.email}`} title={`${u.name}${u.email ? ` (${u.email})` : ''}`}
          className={cx('flex h-8 shrink-0 items-center gap-1.5 rounded-full p-1 pr-1 transition-colors sm:pr-2.5', dark ? 'bg-white/10 text-white hover:bg-white/20' : 'text-slate-700 hover:bg-slate-100')}>
          {a.status === 'restoring' || a.status === 'signingIn' ? <Loader2 aria-hidden className="h-6 w-6 animate-spin p-1 text-slate-400" /> : <Avatar name={u.name} picture={u.picture} />}
          <span className="hidden max-w-[9rem] truncate text-xs font-medium lg:inline">{u.name.split(' ')[0] || 'Account'}</span>
        </button>
      )} items={() => [
        { header: u.name || u.email },
        { label: 'Your Meeket profile…', icon: <UserRound className="h-4 w-4 text-blue-600" />, onClick: () => setProfileOpen(true) },
        { label: 'Open MeeForms', icon: <ClipboardList className="h-4 w-4 text-violet-600" />, onClick: () => window.open(meeFormsUrl(), '_blank', 'noopener') },
        { divider: true },
        { label: 'Sign out', icon: <LogOut className="h-4 w-4" />, onClick: () => { void account.signOut().then(() => useStore.getState().toast('Signed out of your Meeket account. Your workbooks stay on this device.', 'success')); } },
      ]} />
      {profileOpen && <ProfileDialog welcome={false} onClose={() => setProfileOpen(false)} />}
    </>
  );
}

/** Shown once, right after a first sign-in when there is no shared profile yet (mounted once, in App). */
export function AccountWelcome() {
  const a = useAccount();
  if (isDesktop() || a.status !== 'signedIn' || !a.needsProfile || !a.user) return null;
  return <ProfileDialog welcome onClose={() => account.skipProfile()} />;
}

/** Name, phone, organisation and role, shared with MeeForms and the other Meeket apps. */
function ProfileDialog({ welcome, onClose }: { welcome: boolean; onClose: () => void }) {
  const a = useAccount();
  const u = a.user!;
  const [name, setName] = useState(u.name);
  const [initialPhone] = useState(() => splitPhone(u.phone, defaultCountry()));
  const [cc, setCc] = useState(initialPhone.country);
  const [num, setNum] = useState(u.phone ? initialPhone.national : '');
  const [org, setOrg] = useState(u.organization);
  const [title, setTitle] = useState(u.jobTitle);
  const [busy, setBusy] = useState(false);
  const [err, setErr] = useState('');
  const save = async () => {
    setBusy(true); setErr('');
    try {
      const r = await account.saveProfile({ name, phone: joinPhone(cc, num), organization: org, jobTitle: title });
      useStore.getState().toast(r.shared ? 'Saved to your Meeket profile. MeeForms shows the same details.' : 'Saved in MeeBI. Your profile could not be shared right now, so try again later.', r.shared ? 'success' : 'info', undefined, 7000);
      onClose();
    } catch (e) { setErr((e as Error).message); }
    setBusy(false);
  };
  return (
    <Modal title={welcome ? `Welcome${u.name ? `, ${u.name.split(' ')[0]}` : ''}!` : 'Your Meeket profile'} onClose={onClose} width={460}
      footer={<><Btn onClick={onClose}>{welcome ? 'Not now' : 'Cancel'}</Btn><Btn variant="primary" disabled={busy || !name.trim()} onClick={() => void save()}>{busy ? 'Saving…' : welcome ? 'Save and continue' : 'Save'}</Btn></>}>
      <form className="space-y-3" onSubmit={e => { e.preventDefault(); void save(); }}>
        <div className="flex items-center gap-3 rounded-xl bg-slate-50 p-3">
          <Avatar name={u.name} picture={u.picture} size="h-10 w-10" />
          <p className="text-xs leading-relaxed text-slate-600"><span className="block font-semibold text-slate-800">Welcome to MeeGroup: one sign-in for all MeeApps.</span>Your details are kept in your Meeket profile, so every MeeApp shows the same. Your workbooks are never sent there.</p>
        </div>
        <Field label="Full name"><TextInput value={name} onChange={e => setName(e.target.value)} maxLength={100} autoComplete="name" required /></Field>
        <Field label="Email (from Google)"><TextInput value={u.email} readOnly className="bg-slate-50" /></Field>
        <Field label="Phone (optional)" group>
          <div className="flex gap-2">
            <select aria-label="Country calling code" value={cc} onChange={e => setCc(e.target.value)} className={cx(inputCls, 'w-[6.75rem] flex-none pr-6')}
              title={dialCountries().find(c => c.code === cc)?.name}>
              {dialCountries().map(c => <option key={c.code} value={c.code} title={c.name}>{c.flag} {c.dial}</option>)}
            </select>
            <TextInput aria-label="Phone number" type="tel" inputMode="tel" value={num} onChange={e => setNum(e.target.value.replace(/[^0-9 ()\-.]/g, ''))} maxLength={20} autoComplete="tel-national" placeholder="98765 43210" className="min-w-0 flex-1" />
          </div>
        </Field>
        <div className="grid gap-3 sm:grid-cols-2">
          <Field label="Organisation (optional)"><TextInput value={org} onChange={e => setOrg(e.target.value)} maxLength={100} autoComplete="organization" /></Field>
          <Field label="Role (optional)"><TextInput value={title} onChange={e => setTitle(e.target.value)} maxLength={100} autoComplete="organization-title" /></Field>
        </div>
        {a.profile === 'unavailable' && <p className="text-xs text-amber-700">Your shared profile could not be read just now, so details saved in MeeForms may not show yet.</p>}
        {err && <p role="alert" className="text-sm text-red-600">{err}</p>}
        <button type="submit" hidden aria-hidden tabIndex={-1} />
        <p className="text-xs text-slate-500">The same sign-in works in <a className="font-medium text-blue-700 hover:underline" href={meeFormsUrl()} target="_blank" rel="noopener">MeeForms <ExternalLink aria-hidden className="inline h-3 w-3 align-[-2px]" /></a></p>
      </form>
    </Modal>
  );
}

function GoogleMark() {
  return (
    <svg aria-hidden viewBox="0 0 48 48" className="h-3.5 w-3.5 shrink-0 rounded-full bg-white p-px">
      <path fill="#EA4335" d="M24 9.5c3.5 0 6.6 1.2 9.1 3.6l6.8-6.8C35.8 2.4 30.3 0 24 0 14.6 0 6.6 5.4 2.7 13.3l7.9 6.1C12.5 13.6 17.8 9.5 24 9.5z" />
      <path fill="#4285F4" d="M46.1 24.5c0-1.6-.1-3.1-.4-4.5H24v9h12.4c-.5 2.9-2.2 5.3-4.6 6.9l7.4 5.7c4.3-4 6.9-9.9 6.9-17.1z" />
      <path fill="#FBBC05" d="M10.6 28.6c-.5-1.4-.8-3-.8-4.6s.3-3.2.8-4.6l-7.9-6.1C1 16.6 0 20.2 0 24s1 7.4 2.7 10.7l7.9-6.1z" />
      <path fill="#34A853" d="M24 48c6.5 0 11.9-2.1 15.9-5.8l-7.4-5.7c-2.1 1.4-4.8 2.3-8.5 2.3-6.2 0-11.5-4.1-13.4-9.9l-7.9 6.1C6.6 42.6 14.6 48 24 48z" />
    </svg>
  );
}
