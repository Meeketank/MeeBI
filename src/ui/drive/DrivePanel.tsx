// Google Drive and "Collab and work" on screen: the card in the start screen's files area, the
// status chip in the workbook bar, the sharing dialog and the "changed on Drive" choice. None of it
// renders in the desktop app, where Google sign-in is not available.

import { useEffect, useState, type ReactNode } from 'react';
import { Cloud, CloudOff, UploadCloud, Users, UserPlus, LogOut, RefreshCw, Copy, ExternalLink, Loader2, Eye, Pencil, Trash2, AlertCircle, FolderOpen, Lock } from 'lucide-react';
import { Btn, Modal, cx } from '../common';
import { useStore } from '../../store/store';
import {
  useDrive, connectDrive, disconnectDrive, openFromDrive, saveToDrive, saveAsNewOnDrive, resolveConflict, setLiveSync,
  openCollab, shareWith, changeRole, removeAccess, inviteLink, dismissInvite, hasUnsyncedEdits, relinkAvailable, dismissRevoked, accessRevokedMessage, type DriveState,
} from '../../store/drive';
import { driveAvailable } from '../../cloud/google/config';
import { registerCloudService } from '../../cloud/services';
import { isDesktop } from '../../desktop';
import { looksLikeEmail, type DrivePermission } from '../../cloud/google/driveApi';

const GoogleMark = () => (
  <svg aria-hidden viewBox="0 0 24 24" className="h-4 w-4"><path fill="#4285F4" d="M22.6 12.2c0-.8-.1-1.5-.2-2.2H12v4.2h6a5.1 5.1 0 0 1-2.2 3.4v2.8h3.6c2-1.9 3.2-4.7 3.2-8.2z" /><path fill="#34A853" d="M12 23c3 0 5.5-1 7.4-2.7l-3.6-2.8c-1 .7-2.3 1.1-3.8 1.1-2.9 0-5.4-2-6.3-4.6H2v2.9A11 11 0 0 0 12 23z" /><path fill="#FBBC05" d="M5.7 14c-.2-.7-.4-1.4-.4-2s.1-1.4.4-2V7.1H2A11 11 0 0 0 1 12c0 1.8.4 3.4 1.2 4.9L5.7 14z" /><path fill="#EA4335" d="M12 5.4c1.6 0 3.1.6 4.2 1.7l3.2-3.2A11 11 0 0 0 2 7.1L5.7 10C6.6 7.4 9 5.4 12 5.4z" /></svg>
);

const roleLabel = (r: DrivePermission['role']) => (r === 'owner' ? 'Owner' : r === 'writer' || r === 'organizer' || r === 'fileOrganizer' ? 'View and edit' : r === 'commenter' ? 'View and comment' : 'View only');

function ErrorLine({ text }: { text?: string }) {
  if (!text) return null;
  return <p role="alert" className="mt-2 flex items-start gap-1.5 rounded-md bg-red-50 px-2.5 py-2 text-xs text-red-700"><AlertCircle aria-hidden className="mt-0.5 h-3.5 w-3.5 shrink-0" />{text}</p>;
}

function Account({ d }: { d: DriveState }) {
  return (
    <div className="flex min-w-0 items-center gap-2">
      {d.account?.picture ? <img src={d.account.picture} alt="" referrerPolicy="no-referrer" className="h-6 w-6 rounded-full" /> : <span aria-hidden className="flex h-6 w-6 items-center justify-center rounded-full bg-blue-100 text-xs font-semibold text-blue-700">{(d.account?.name || d.account?.email || '?').slice(0, 1).toUpperCase()}</span>}
      <span className="min-w-0 truncate text-xs text-slate-600" title={d.account?.email}>{d.account?.email ?? 'Google account'}</span>
    </div>
  );
}

/** Start screen, files area: connect Google Drive, open a workbook from it, and the Collab and work box. */
export function DriveHomeCard() {
  const d = useDrive();
  if (!driveAvailable()) return null;
  const connected = d.status === 'connected';
  const working = d.status === 'connecting' || d.busy === 'opening';
  return (
    <section aria-labelledby="drive-home-title" className="mt-6 grid gap-4 md:grid-cols-2">
      <div className="rounded-xl border border-slate-200 bg-white p-4">
        <div className="flex items-center justify-between gap-2">
          <h2 id="drive-home-title" className="flex items-center gap-2 text-sm font-semibold text-slate-800"><GoogleMark />Google Drive</h2>
          {connected && <Account d={d} />}
        </div>
        <p className="mt-1 text-xs text-slate-500">Open and save .meebi workbooks in your Drive. MeeBI only sees files you pick or create with it. You stay signed in on this browser until you disconnect.</p>
        <div className="mt-3 flex flex-wrap gap-2" aria-busy={working}>
          {!connected && (
            <Btn variant="primary" size="sm" onClick={() => { void connectDrive(); }} disabled={d.status === 'connecting'}>
              {d.status === 'connecting' ? <Loader2 aria-hidden className="h-3.5 w-3.5 animate-spin" /> : <Cloud aria-hidden className="h-3.5 w-3.5" />}
              {d.status === 'connecting' ? 'Connecting…' : d.status === 'expired' ? 'Reconnect Google Drive' : 'Connect Google Drive'}
            </Btn>
          )}
          {connected && (
            <>
              <Btn variant="primary" size="sm" onClick={() => { void openFromDrive(); }} disabled={working}>
                {d.busy === 'opening' ? <Loader2 aria-hidden className="h-3.5 w-3.5 animate-spin" /> : <FolderOpen aria-hidden className="h-3.5 w-3.5" />}Open from Drive
              </Btn>
              <Btn size="sm" onClick={() => { void disconnectDrive(); }}><LogOut aria-hidden className="h-3.5 w-3.5" />Disconnect</Btn>
            </>
          )}
        </div>
        <p role="status" className="sr-only">{d.status === 'connecting' ? 'Connecting to Google Drive' : connected ? `Connected to Google Drive as ${d.account?.email ?? 'your account'}` : ''}</p>
        <ErrorLine text={d.status !== 'connected' ? d.error : undefined} />
      </div>
      <div className="rounded-xl border border-violet-200 bg-gradient-to-br from-violet-50/70 to-white p-4">
        <h2 className="flex items-center gap-2 text-sm font-semibold text-slate-800"><Users aria-hidden className="h-4 w-4 text-violet-600" />Collab and work</h2>
        {d.invite ? (
          <>
            <p className="mt-1 text-xs text-slate-600">Someone shared a MeeBI workbook with you. Sign in with the Google account it was shared with to open it.</p>
            <div className="mt-3 flex flex-wrap gap-2">
              <Btn variant="primary" size="sm" onClick={() => { void openFromDrive(d.invite); }} disabled={working}><GoogleMark />Sign in and open</Btn>
              <Btn variant="ghost" size="sm" onClick={dismissInvite}>Not now</Btn>
            </div>
          </>
        ) : (
          <>
            <p className="mt-1 text-xs text-slate-600">Share a Drive workbook with someone by email, choose <b>View only</b> or <b>View and edit</b>, and work on it at the same time. Each person signs in with their own Google account; edits show up for the others within a couple of seconds.</p>
            <div className="mt-3 flex flex-wrap gap-2">
              <Btn size="sm" onClick={() => { void openFromDrive(); }} disabled={working}><Users aria-hidden className="h-3.5 w-3.5" />Open a shared workbook</Btn>
            </div>
            <p className="mt-2 text-[11px] text-slate-500">To share one of yours, open it, then use File &gt; Collab and work.</p>
          </>
        )}
      </div>
    </section>
  );
}

/** The File menu's "Google services" section: Open and Save submenus, then sharing. */
registerCloudService({
  id: 'google',
  title: 'Google services',
  icon: <GoogleMark />,
  available: driveAvailable,
  unavailableReason: isDesktop()
    ? 'Google services work in MeeBI on the web. Google sign-in does not accept the desktop app yet.'
    : 'Google services are not set up on this site (no Google client ID).',
  open: () => [
    { label: 'Open from Google Drive…', icon: <FolderOpen className="h-4 w-4" />, onClick: () => { void openFromDrive(); } },
    { label: 'Open a workbook shared with me…', icon: <Users className="h-4 w-4 text-violet-600" />, onClick: () => { void openFromDrive(); } },
  ],
  save: () => {
    const linked = useDrive.getState().link?.wbId === useStore.getState().wb.id;
    return [
      ...(linked ? [{ label: 'Save to Google Drive', icon: <UploadCloud className="h-4 w-4 text-blue-600" />, onClick: () => { void saveToDrive(); } }] : []),
      { label: linked ? 'Save to Google Drive as a new file…' : 'Save to Google Drive…', icon: <UploadCloud className="h-4 w-4" />, onClick: () => { void saveAsNewOnDrive(); } },
      { label: 'Save to Google Drive encrypted…', icon: <Lock className="h-4 w-4 text-blue-600" />, onClick: () => { void saveAsNewOnDrive(undefined, { encrypt: true }); } },
    ];
  },
  more: () => [{ label: 'Collab and work (share)…', icon: <Users className="h-4 w-4 text-violet-600" />, onClick: () => openCollab() }],
});

/** Workbook bar: where the Drive copy stands, who else is here, and the dialogs. */
export function DriveStatusChip() {
  const d = useDrive();
  const wbId = useStore(s => s.wb.id);
  useStore(s => s.wb); // re-render on edits, for the "unsaved" state
  const [tick, setTick] = useState(0);
  useEffect(() => { const t = setInterval(() => setTick(x => x + 1), 30_000); return () => clearInterval(t); }, []);
  if (!driveAvailable()) return null;
  void tick;
  const linked = d.link?.wbId === wbId ? d.link : undefined;
  const remembered = !linked && relinkAvailable(wbId);
  let label: string, icon: ReactNode, tone = 'text-slate-600';
  if (!linked && !remembered) return <>{d.collabOpen && <CollabDialog />}</>;
  // a dropped connection or a run-out sign-in is picked up again by itself (see store/drive.ts)
  if (d.reconnecting || (d.status === 'expired' && d.account) || d.status === 'connecting') { label = 'Reconnecting…'; icon = <Loader2 aria-hidden className="h-3.5 w-3.5 animate-spin" />; tone = 'text-slate-500'; }
  else if (d.status === 'expired' || (remembered && d.status !== 'connected')) { label = 'Reconnect Drive'; icon = <CloudOff aria-hidden className="h-3.5 w-3.5" />; tone = 'text-amber-700'; }
  else if (d.busy === 'saving') { label = 'Saving to Drive…'; icon = <Loader2 aria-hidden className="h-3.5 w-3.5 animate-spin" />; }
  else if (d.conflict) { label = 'Changed on Drive'; icon = <AlertCircle aria-hidden className="h-3.5 w-3.5" />; tone = 'text-amber-700'; }
  else if (linked && !linked.canEdit) { label = 'Drive: view only'; icon = <Eye aria-hidden className="h-3.5 w-3.5" />; }
  else if (hasUnsyncedEdits()) { label = d.liveSync ? 'Syncing soon' : 'Not saved to Drive'; icon = <UploadCloud aria-hidden className="h-3.5 w-3.5" />; }
  else { label = 'Saved to Drive'; icon = <Cloud aria-hidden className="h-3.5 w-3.5 text-emerald-600" />; }
  const onClick = () => { if (label === 'Reconnect Drive' || (label === 'Reconnecting…' && d.status !== 'connected')) void connectDrive(); else openCollab(); };
  return (
    <>
      <button type="button" onClick={onClick} className={cx('hidden shrink-0 items-center gap-1.5 rounded-full border border-slate-200 px-2 py-1 text-xs hover:bg-slate-50 md:flex', tone)}
        title={linked ? `${linked.name} on Google Drive${linked.lastModifiedBy?.name ? `. Last change by ${linked.lastModifiedBy.me ? 'you' : linked.lastModifiedBy.name}` : ''}` : 'Linked to a Google Drive file'}>
        {icon}<span>{label}</span>
        {d.others.length > 0 && (
          <span className="ml-1 flex -space-x-1" aria-label={`Also here: ${d.others.map(o => o.name).join(', ')}`}>
            {d.others.slice(0, 4).map(o => <span key={o.key} aria-hidden title={o.name} style={{ background: o.color }} className="flex h-4 w-4 items-center justify-center rounded-full text-[9px] font-semibold text-white ring-1 ring-white">{o.name.slice(0, 1).toUpperCase()}</span>)}
          </span>
        )}
      </button>
      <span role="status" className="sr-only">{label}</span>
      {d.conflict && <ConflictDialog />}
      {d.collabOpen && <CollabDialog />}
    </>
  );
}

function ConflictDialog() {
  const d = useDrive();
  const c = d.conflict!;
  const who = c.latest.lastModifiedBy?.me ? 'you, in another window or device' : c.latest.lastModifiedBy?.name || c.latest.lastModifiedBy?.email || 'someone else';
  const when = c.latest.modifiedTime ? new Date(c.latest.modifiedTime).toLocaleString() : '';
  const canEdit = d.link?.canEdit ?? false;
  return (
    <Modal title="This workbook changed on Google Drive" onClose={() => { void resolveConflict('later'); }} width={520}
      footer={<Btn variant="ghost" onClick={() => { void resolveConflict('later'); }}>Decide later</Btn>}>
      <div className="space-y-3 text-sm text-slate-700">
        <p><b>{c.latest.name}</b> was saved on Drive by <b>{who}</b>{when ? ` at ${when}` : ''}, and you have changes that are not on Drive yet. Nothing has been overwritten.</p>
        <div className="grid gap-2">
          <ChoiceBtn onClick={() => { void resolveConflict('copy'); }} title="Save mine as a new file" text="Keeps both: your version becomes a new .meebi file in your Drive, theirs stays as it is." primary />
          <ChoiceBtn onClick={() => { void resolveConflict('reload'); }} title="Load their version" text="Opens the Drive version here. Your unsaved changes are replaced (an earlier copy stays in Version history)." />
          {canEdit && <ChoiceBtn onClick={() => { void resolveConflict('overwrite'); }} title="Keep mine and overwrite Drive" text="Replaces the Drive file with your version. Their latest changes are lost unless they are in Drive's version history." danger />}
        </div>
      </div>
    </Modal>
  );
}

function ChoiceBtn({ title, text, onClick, primary, danger }: { title: string; text: string; onClick: () => void; primary?: boolean; danger?: boolean }) {
  return (
    <button type="button" onClick={onClick} className={cx('rounded-lg border px-3 py-2 text-left hover:shadow-sm focus:outline-none focus-visible:ring-2 focus-visible:ring-blue-500', primary ? 'border-blue-300 bg-blue-50' : danger ? 'border-red-200 bg-white hover:bg-red-50' : 'border-slate-200 bg-white hover:bg-slate-50')}>
      <span className={cx('block text-sm font-semibold', danger ? 'text-red-700' : 'text-slate-800')}>{title}</span>
      <span className="block text-xs text-slate-500">{text}</span>
    </button>
  );
}

function CollabDialog() {
  const d = useDrive();
  const wb = useStore(s => s.wb);
  const linked = d.link?.wbId === wb.id ? d.link : undefined;
  const [email, setEmail] = useState('');
  const [role, setRole] = useState<'reader' | 'writer'>('writer');
  const [note, setNote] = useState('');
  const close = () => openCollab(false);
  const connected = d.status === 'connected';
  const emailOk = looksLikeEmail(email);
  const share = async () => { if (emailOk && (await shareWith(email, role, note.trim() || undefined))) { setEmail(''); setNote(''); } };
  const copyInvite = async () => {
    if (!linked) return;
    try { await navigator.clipboard.writeText(inviteLink(linked.fileId)); useStore.getState().toast('Invite link copied. The person opens it, signs in with Google and the workbook opens.', 'success'); }
    catch { useStore.getState().toast(inviteLink(linked.fileId), 'info', undefined, 20_000); }
  };
  return (
    <Modal title={<span className="flex items-center gap-2"><Users aria-hidden className="h-4 w-4 text-violet-600" />Collab and work</span>} onClose={close} width={560} footer={<Btn onClick={close}>Done</Btn>}>
      <div className="space-y-4 text-sm text-slate-700">
        {!connected ? (
          <div>
            <p>Sign in with Google to share this workbook through your Drive. MeeBI asks only for your name, email and access to files you open or create with it.</p>
            <Btn className="mt-3" variant="primary" onClick={() => { void connectDrive(); }} disabled={d.status === 'connecting'}><GoogleMark />{d.status === 'connecting' ? 'Connecting…' : d.status === 'expired' ? 'Reconnect Google Drive' : 'Connect Google Drive'}</Btn>
            <ErrorLine text={d.error} />
          </div>
        ) : !linked ? (
          <div>
            <p>To work on <b>{wb.name}</b> with someone, it first needs to be a file in your Google Drive. It is saved there as a native .meebi workbook, not converted.</p>
            <Btn className="mt-3" variant="primary" onClick={() => { void saveAsNewOnDrive(); }} disabled={!!d.busy}>{d.busy === 'saving' ? <Loader2 aria-hidden className="h-3.5 w-3.5 animate-spin" /> : <UploadCloud aria-hidden className="h-3.5 w-3.5" />}Save to my Drive and share</Btn>
            <ErrorLine text={d.error} />
          </div>
        ) : (
          <>
            <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg bg-slate-50 px-3 py-2">
              <div className="min-w-0">
                <div className="truncate font-medium text-slate-800">{linked.name}</div>
                <div className="text-xs text-slate-500">{linked.canEdit ? 'You can edit' : 'You can view only'}{linked.lastModifiedBy?.name ? ` · last change by ${linked.lastModifiedBy.me ? 'you' : linked.lastModifiedBy.name}` : ''}</div>
              </div>
              <div className="flex gap-1">
                {linked.webViewLink && <a className="inline-flex h-7 items-center gap-1 rounded-md px-2 text-xs text-slate-600 hover:bg-slate-200" href={linked.webViewLink} target="_blank" rel="noopener noreferrer"><ExternalLink aria-hidden className="h-3.5 w-3.5" />Drive</a>}
                <Btn size="sm" variant="ghost" onClick={() => { void saveToDrive(); }} disabled={!linked.canEdit || !!d.busy}><RefreshCw aria-hidden className={cx('h-3.5 w-3.5', d.busy === 'saving' && 'animate-spin')} />Save now</Btn>
              </div>
            </div>
            {d.others.length > 0 && (
              <p className="flex flex-wrap items-center gap-x-3 gap-y-1 text-xs text-slate-700" role="status">
                <span>Working here now:</span>
                {d.others.map(o => <span key={o.key} className="inline-flex items-center gap-1"><span aria-hidden className="h-2.5 w-2.5 rounded-full" style={{ background: o.color }} />{o.name}</span>)}
              </p>
            )}
            <label className="flex items-start gap-2 text-sm">
              <input type="checkbox" className="mt-1" checked={d.liveSync} onChange={e => setLiveSync(e.target.checked)} />
              <span><b>Live sync</b><span className="block text-xs text-slate-500">Saves your edits to Drive a moment after you stop typing and brings in others' changes every couple of seconds, quietly in the background. Edits to different cells are put together; nothing is overwritten.</span></span>
            </label>
            {linked.canShare ? (
              <form className="space-y-2" onSubmit={e => { e.preventDefault(); void share(); }}>
                <div className="text-xs font-semibold uppercase tracking-wide text-slate-500">Invite someone</div>
                <div className="flex flex-wrap gap-2">
                  <label className="min-w-[200px] flex-1"><span className="sr-only">Their Google email</span>
                    <input type="email" required value={email} onChange={e => setEmail(e.target.value)} placeholder="name@gmail.com" autoComplete="email" aria-invalid={email.length > 0 && !emailOk}
                      className="h-8 w-full rounded-md border border-slate-300 px-2 text-sm focus:border-blue-500 focus:outline-none" />
                  </label>
                  <label><span className="sr-only">Access</span>
                    <select value={role} onChange={e => setRole(e.target.value as 'reader' | 'writer')} className="h-8 rounded-md border border-slate-300 bg-white px-2 text-sm">
                      <option value="reader">View only</option>
                      <option value="writer">View and edit</option>
                    </select>
                  </label>
                  <Btn type="submit" variant="primary" disabled={!emailOk || d.busy === 'sharing'}><UserPlus aria-hidden className="h-3.5 w-3.5" />Share</Btn>
                </div>
                <label className="block"><span className="sr-only">Message (optional)</span>
                  <input value={note} onChange={e => setNote(e.target.value)} maxLength={300} placeholder="Message (optional)" className="h-8 w-full rounded-md border border-slate-300 px-2 text-sm focus:border-blue-500 focus:outline-none" />
                </label>
                <p className="text-[11px] text-slate-500">Google emails them a link. They open MeeBI on the web, sign in with that Google account and pick the file, or use your invite link.</p>
              </form>
            ) : <p className="text-xs text-slate-500">Only people the owner allows to share can invite others to this file.</p>}
            <div>
              <div className="mb-1 flex items-center justify-between">
                <div className="text-xs font-semibold uppercase tracking-wide text-slate-500">People with access</div>
                <Btn size="sm" variant="ghost" onClick={() => { void copyInvite(); }}><Copy aria-hidden className="h-3.5 w-3.5" />Copy invite link</Btn>
              </div>
              {!d.permissions ? <p className="text-xs text-slate-500">{linked.canShare ? 'Loading…' : 'Not available with your access.'}</p> : (
                <ul className="divide-y divide-slate-100 rounded-lg border border-slate-200" aria-busy={d.busy === 'sharing'}>
                  {d.permissions.map(p => (
                    <li key={p.id} className="flex flex-wrap items-center gap-2 px-3 py-2">
                      <div className="min-w-0 flex-1">
                        <div className="truncate text-sm text-slate-800">{p.displayName || p.emailAddress || (p.type === 'anyone' ? 'Anyone with the link' : p.type)}</div>
                        {p.emailAddress && p.displayName && <div className="truncate text-xs text-slate-500">{p.emailAddress}</div>}
                      </div>
                      {p.role === 'owner' || !linked.canShare || p.type !== 'user' ? <span className="text-xs text-slate-500">{roleLabel(p.role)}</span> : (
                        <>
                          <label><span className="sr-only">Access for {p.emailAddress ?? p.displayName}</span>
                            <select value={p.role === 'reader' || p.role === 'commenter' ? 'reader' : 'writer'} onChange={e => { void changeRole(p.id, e.target.value as 'reader' | 'writer'); }} disabled={d.busy === 'sharing'} className="h-7 rounded-md border border-slate-300 bg-white px-1.5 text-xs">
                              <option value="reader">View only</option>
                              <option value="writer">View and edit</option>
                            </select>
                          </label>
                          <button type="button" aria-label={`Remove access for ${p.emailAddress ?? p.displayName}`} title="Remove access" onClick={() => { void removeAccess(p.id); }} disabled={d.busy === 'sharing'} className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600"><Trash2 aria-hidden className="h-4 w-4" /></button>
                        </>
                      )}
                    </li>
                  ))}
                </ul>
              )}
            </div>
            <p className="flex items-center gap-1.5 text-[11px] text-slate-500"><Pencil aria-hidden className="h-3 w-3" />Each person has their own colour, and the cells they have selected show in that colour on your sheet.</p>
            <ErrorLine text={d.error} />
          </>
        )}
      </div>
    </Modal>
  );
}

/** The owner of a shared workbook took this person's access away: say so plainly. */
export function DriveRevokedNotice() {
  const name = useDrive(d => d.revoked);
  if (!name) return null;
  return (
    <Modal title={<span className="flex items-center gap-2"><Lock aria-hidden className="h-4 w-4 text-amber-600" />Access updated</span>} onClose={dismissRevoked} width={460}
      footer={<Btn variant="primary" onClick={dismissRevoked}>OK</Btn>}>
      <p role="alert" className="text-sm text-slate-700">{accessRevokedMessage(name)}</p>
    </Modal>
  );
}
