import { useEffect, useRef } from 'react';
import { createPortal } from 'react-dom';
import { Ban } from 'lucide-react';
import { BANNED_MESSAGE, useAccount } from '../../cloud/account/account';

// A banned MeeBuilds account (marked by MeeSite or an admin on the shared profile) can't be used in any MeeBuilds Application.
// The account is already signed out (account.ts); this covers MeeBI with a notice that has no close button, no
// Escape and no click-outside, and everything behind it is made inert so it can't be reached with the keyboard either.

/** Mounted once, in App. */
export function BannedWall() {
  const banned = useAccount(s => s.banned);
  const host = useRef<HTMLDivElement | null>(null);
  const box = useRef<HTMLDivElement>(null);
  useEffect(() => {
    if (!banned) return;
    const mine = host.current;
    const lock = () => { for (const el of Array.from(document.body.children)) if (el !== mine && !el.hasAttribute('inert')) { el.setAttribute('inert', ''); el.setAttribute('aria-hidden', 'true'); } };
    lock();
    const mo = new MutationObserver(lock); // menus, toasts and dialogs opened later are locked too
    mo.observe(document.body, { childList: true });
    document.documentElement.style.overflow = 'hidden';
    box.current?.focus();
    return () => mo.disconnect();
  }, [banned]);
  if (!banned) return null;
  if (!host.current) { host.current = document.createElement('div'); document.body.appendChild(host.current); }
  return createPortal(
    <div className="fixed inset-0 z-[2147483647] grid place-items-center bg-slate-950/60 p-5 backdrop-blur-md" role="alertdialog" aria-modal="true" aria-labelledby="mg-ban-title" aria-describedby="mg-ban-text"
      onKeyDown={e => { if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); } }}>
      <div ref={box} tabIndex={-1} className="anim-fade w-full max-w-md rounded-3xl bg-white p-7 text-center shadow-2xl outline-none">
        <span aria-hidden className="mx-auto mb-4 flex h-14 w-14 items-center justify-center rounded-full bg-red-50 text-red-600 ring-1 ring-red-200"><Ban className="h-7 w-7" /></span>
        <h2 id="mg-ban-title" className="text-xl font-bold text-red-700">Account banned</h2>
        <p id="mg-ban-text" className="mt-2 text-slate-700">{BANNED_MESSAGE}</p>
        <p className="mt-2 text-sm text-slate-500">This account can no longer be used in MeeBI, MeeForms, MeeSite or any MeeBuilds Application, and it has been signed out.</p>
        <a href="https://meeket.in" className="mt-5 inline-flex items-center justify-center rounded-xl bg-red-600 px-4 py-2.5 text-sm font-semibold text-white shadow-sm hover:bg-red-700 focus:outline-none focus-visible:ring-2 focus-visible:ring-red-500 focus-visible:ring-offset-2">Leave MeeBI</a>
      </div>
    </div>,
    host.current,
  );
}
