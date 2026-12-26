import { useState } from 'react';
import { account, useAccount } from '../../cloud/account/account';
import { useStore } from '../../store/store';
import { Field, TextInput, cx, inputCls } from '../common';
import { dialCountries, splitPhone, joinPhone, defaultCountry } from '../../cloud/account/phone';

// Pieces shared by the first-sign-in welcome and the MeeBuilds profile page.

export function Avatar({ name, picture, size = 'h-6 w-6', className, text = 'text-[11px]' }: { name: string; picture: string | null; size?: string; className?: string; text?: string }) {
  const [bad, setBad] = useState(false);
  if (picture && !bad) return <img src={picture} alt="" referrerPolicy="no-referrer" onError={() => setBad(true)} className={cx(size, 'shrink-0 rounded-full object-cover', className)} />;
  return <span aria-hidden className={cx(size, 'flex shrink-0 items-center justify-center rounded-full bg-gradient-to-br from-blue-500 to-violet-600 font-semibold text-white', text, className)}>{(name || '?').slice(0, 1).toUpperCase()}</span>;
}

export const signOutWithToast = () => void account.signOut().then(() => useStore.getState().toast('Signed out of MeeBuilds. Your workbooks stay on this device.', 'success'));

/** The name, phone, organisation and role being edited, and saving them to the shared MeeBuilds profile. */
export function useProfileForm(onSaved?: () => void) {
  const u = useAccount().user!;
  const [name, setName] = useState(u.name);
  const [initialPhone] = useState(() => splitPhone(u.phone, defaultCountry()));
  const [cc, setCc] = useState(initialPhone.country);
  const [num, setNum] = useState(u.phone ? initialPhone.national : '');
  const [org, setOrg] = useState(u.organization);
  const [title, setTitle] = useState(u.jobTitle);
  const [busy, setBusy] = useState(false);
  const [err, setErr] = useState('');
  const [saved, setSaved] = useState(false);
  const phone = joinPhone(cc, num);
  const dirty = name.trim() !== u.name || phone !== u.phone || org.trim() !== u.organization || title.trim() !== u.jobTitle;
  const save = async () => {
    setBusy(true); setErr('');
    try {
      const r = await account.saveProfile({ name, phone, organization: org, jobTitle: title });
      useStore.getState().toast(r.shared ? 'Saved to your MeeBuilds profile. MeeForms and every MeeBuilds Application show the same details.' : 'Saved in MeeBI. Your MeeBuilds profile could not be reached right now, so try again later.', r.shared ? 'success' : 'info', undefined, 7000);
      onSaved?.();
      setSaved(true); setTimeout(() => setSaved(false), 2200); // a short "Saved" tick on the button
    } catch (e) { setErr((e as Error).message); }
    setBusy(false);
  };
  return { u, name, setName, cc, setCc, num, setNum, org, setOrg, title, setTitle, busy, err, dirty, saved, save };
}
export type ProfileFormState = ReturnType<typeof useProfileForm>;

export function ProfileFields({ form: f }: { form: ProfileFormState }) {
  const profile = useAccount().profile;
  return (
    <form className="space-y-3" onSubmit={e => { e.preventDefault(); void f.save(); }}>
      <div className="grid gap-3 sm:grid-cols-2">
      <Field label="Full name"><TextInput value={f.name} onChange={e => f.setName(e.target.value)} maxLength={100} autoComplete="name" required /></Field>
      <Field label="Email (from Google)"><TextInput value={f.u.email} readOnly className="bg-slate-50" /></Field>
      <div className="sm:col-span-2"><Field label="Phone (optional)" group>
        <div className="flex gap-2">
          <select aria-label="Country calling code" value={f.cc} onChange={e => f.setCc(e.target.value)} className={cx(inputCls, 'pr-6')} style={{ width: '6.75rem', flex: 'none' }}
            title={dialCountries().find(c => c.code === f.cc)?.name}>
            {dialCountries().map(c => <option key={c.code} value={c.code} title={c.name}>{c.flag} {c.dial}</option>)}
          </select>
          <TextInput aria-label="Phone number" type="tel" inputMode="tel" value={f.num} onChange={e => f.setNum(e.target.value.replace(/[^0-9 ()\-.]/g, ''))} maxLength={20} autoComplete="tel-national" placeholder="98765 43210" className="min-w-0" style={{ flex: '1 1 0%', width: 'auto' }} />
        </div>
      </Field></div>
        <Field label="Organisation (optional)"><TextInput value={f.org} onChange={e => f.setOrg(e.target.value)} maxLength={100} autoComplete="organization" /></Field>
        <Field label="Role (optional)"><TextInput value={f.title} onChange={e => f.setTitle(e.target.value)} maxLength={100} autoComplete="organization-title" /></Field>
      </div>
      {profile === 'unavailable' && <p className="text-xs text-amber-700">Your MeeBuilds profile could not be read just now, so details saved in MeeForms may not show yet.</p>}
      {f.err && <p role="alert" className="text-sm text-red-600">{f.err}</p>}
      <button type="submit" hidden aria-hidden tabIndex={-1} />
    </form>
  );
}
