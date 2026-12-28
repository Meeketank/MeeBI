import { useEffect } from 'react';
import { LogOut, UserRound, Loader2, LayoutGrid, Trash2, ChevronDown } from 'lucide-react';
import { account, useAccount } from '../../cloud/account/account';
import { meeApps } from '../../cloud/account/config';
import { isDesktop } from '../../desktop';
import { useStore } from '../../store/store';
import { Menu, Modal, Btn, cx } from '../common';
import { Avatar, ProfileFields, useProfileForm, signOutWithToast } from './profileParts';
import { openMeeGroupPage } from './MeeGroupPage';

// Sign in with the MeeBuilds account (one sign-in for MeeBI, MeeForms, MeeSite and every MeeBuilds Application). Web only: the
// desktop app keeps working without an account, as before. The profile itself is its own page: MeeGroupPage.

/** The sign-in button, or the signed-in person's menu. `tone="dark"` for the navy home screen. */
function AccountButtonInner({ tone = 'light', className }: { tone?: 'light' | 'dark'; className?: string }) {
  const a = useAccount();
  useEffect(() => { if (a.error) { useStore.getState().toast(a.error, 'error', undefined, 9000); account.clearError(); } }, [a.error]);
  if (isDesktop()) return null;
  const dark = tone === 'dark';

  if (!a.user || a.status === 'off') {
    const busy = a.status === 'signingIn';
    return (
      <button type="button" disabled={busy} onClick={() => void account.signIn()} title="Sign in with your MeeBuilds account: one Google sign-in for MeeBI, MeeForms, MeeSite and every MeeBuilds Application"
        className={cx('inline-flex shrink-0 items-center whitespace-nowrap rounded-full border font-semibold shadow-sm transition-colors focus:outline-none focus-visible:ring-2 disabled:opacity-60',
          dark ? 'h-9 gap-2 border-white bg-white px-3.5 text-sm text-slate-800 hover:bg-blue-50 focus-visible:ring-cyan-300' : 'h-8 gap-1.5 border-slate-200 bg-white px-2.5 text-xs font-medium text-slate-700 hover:border-blue-300 hover:bg-blue-50 hover:text-blue-700 focus-visible:ring-blue-500', className)}>
        {busy ? <Loader2 aria-hidden className="h-4 w-4 animate-spin" /> : <GoogleMark className={dark ? 'h-4 w-4' : undefined} />}
        <span className={dark ? undefined : 'max-sm:sr-only'}>{busy ? 'Signing in…' : 'Sign in'}</span>
      </button>
    );
  }

  const u = a.user;
  return (
    <>
      <Menu align="end" className={className} trigger={() => (
        <button type="button" aria-label={`MeeBuilds account: ${u.name || u.email}`} title={`${u.name}${u.email ? ` (${u.email})` : ''}`}
          className={cx('flex shrink-0 items-center gap-1.5 rounded-full transition-colors focus:outline-none focus-visible:ring-2',
            dark ? 'h-9 border border-white/15 bg-white/10 p-1 pr-2.5 text-white hover:bg-white/20 focus-visible:ring-cyan-300' : 'h-8 p-1 pr-1 text-slate-700 hover:bg-slate-100 focus-visible:ring-blue-500 sm:pr-2.5')}>
          {a.status === 'restoring' || a.status === 'signingIn' ? <Loader2 aria-hidden className="h-6 w-6 animate-spin p-1 text-slate-400" /> : <Avatar name={u.name} picture={u.picture} />}
          <span className={cx('truncate font-medium', dark ? 'max-w-[6.5rem] text-sm' : 'hidden max-w-[9rem] text-xs lg:inline')}>{u.name.split(' ')[0] || 'Account'}</span>
          {dark && <ChevronDown aria-hidden className="h-3.5 w-3.5 shrink-0 text-slate-300" />}
        </button>
      )} items={() => [
        { header: u.name || u.email },
        { label: 'MeeBuilds profile', icon: <UserRound className="h-4 w-4 text-blue-600" />, onClick: () => openMeeGroupPage() },
        { label: 'Delete MeeBuilds account', icon: <Trash2 className="h-4 w-4" />, danger: true, onClick: () => openMeeGroupPage('delete') },
        { divider: true },
        { label: 'Sign out', icon: <LogOut className="h-4 w-4" />, onClick: () => signOutWithToast() },
      ]} />
    </>
  );
}

/** Shown once, right after a first sign-in when there is no shared profile yet (mounted once, in App). */
export function AccountWelcome() {
  const a = useAccount();
  if (isDesktop() || a.status !== 'signedIn' || !a.needsProfile || !a.user) return null;
  return <WelcomeDialog onClose={() => account.skipProfile()} />;
}

/** The first-sign-in welcome: confirm the details once. Later changes happen on the MeeBuilds profile page. */
function WelcomeDialog({ onClose }: { onClose: () => void }) {
  const u = useAccount().user!;
  const form = useProfileForm(onClose);
  return (
    <Modal title={`Welcome${u.name ? `, ${u.name.split(' ')[0]}` : ''}!`} onClose={onClose} width={460}
      footer={<><Btn onClick={onClose}>Not now</Btn><Btn variant="primary" disabled={form.busy || !form.name.trim()} onClick={() => void form.save()}>{form.busy ? 'Saving…' : 'Save and continue'}</Btn></>}>
      <div className="mb-3 flex items-center gap-3 rounded-xl bg-slate-50 p-3">
        <Avatar name={u.name} picture={u.picture} size="h-10 w-10" />
        <p className="text-xs leading-relaxed text-slate-600"><span className="block font-semibold text-slate-800">Welcome to MeeBuilds: one sign-in for all MeeBuilds Applications.</span>Your details are kept in your MeeBuilds profile, so every MeeBuilds Application shows the same. Your workbooks are never sent there.</p>
      </div>
      <ProfileFields form={form} />
    </Modal>
  );
}
export function GoogleMark({ className }: { className?: string }) {
  return (
    <svg aria-hidden viewBox="0 0 48 48" className={cx('h-3.5 w-3.5 shrink-0 rounded-full bg-white p-px', className)}>
      <path fill="#EA4335" d="M24 9.5c3.5 0 6.6 1.2 9.1 3.6l6.8-6.8C35.8 2.4 30.3 0 24 0 14.6 0 6.6 5.4 2.7 13.3l7.9 6.1C12.5 13.6 17.8 9.5 24 9.5z" />
      <path fill="#4285F4" d="M46.1 24.5c0-1.6-.1-3.1-.4-4.5H24v9h12.4c-.5 2.9-2.2 5.3-4.6 6.9l7.4 5.7c4.3-4 6.9-9.9 6.9-17.1z" />
      <path fill="#FBBC05" d="M10.6 28.6c-.5-1.4-.8-3-.8-4.6s.3-3.2.8-4.6l-7.9-6.1C1 16.6 0 20.2 0 24s1 7.4 2.7 10.7l7.9-6.1z" />
      <path fill="#34A853" d="M24 48c6.5 0 11.9-2.1 15.9-5.8l-7.4-5.7c-2.1 1.4-4.8 2.3-8.5 2.3-6.2 0-11.5-4.1-13.4-9.9l-7.9 6.1C6.6 42.6 14.6 48 24 48z" />
    </svg>
  );
}

/** All MeeBuilds Applications in one menu, so a person can jump between them signed in or not. */
export function MeeAppsMenu({ tone = 'light' }: { tone?: 'light' | 'dark' }) {
  const dark = tone === 'dark';
  return (
    <Menu align="end" trigger={() => (
      <button type="button" aria-label="MeeBuilds Applications" title="MeeBuilds Applications: MeeBI, MeeForms, MeeSite, MeeCut, MeePDF, MeeBG, MeeDwell, MeePic, MeeDoc, MeeSlide, MeeDraw"
        className={cx('inline-flex shrink-0 items-center justify-center rounded-full transition-colors focus:outline-none focus-visible:ring-2',
          dark ? 'h-9 w-9 border border-white/15 bg-white/10 text-white hover:bg-white/20 focus-visible:ring-cyan-300' : 'h-8 w-8 text-slate-600 hover:bg-slate-100 focus-visible:ring-blue-500 max-sm:hidden')}>
        <LayoutGrid aria-hidden className="h-4 w-4" />
      </button>
    )} items={() => [
      { header: 'MeeBuilds Applications' },
      ...meeApps().map(app => app.id === 'meebi'
        ? { label: 'MeeBI (you are here)', disabled: true }
        : { label: app.soon ? `${app.name} (coming soon)` : `${app.name}: ${app.blurb}`, onClick: () => window.open(app.url, '_blank', 'noopener') }),
    ]} />
  );
}

export function AccountButton(p: { tone?: 'light' | 'dark'; className?: string }) {
  if (isDesktop()) return null;
  return <span className={cx('inline-flex items-center gap-1', p.className)}><MeeAppsMenu tone={p.tone} /><AccountButtonInner tone={p.tone} /></span>;
}
