// "Give feedback": the person writes a subject and a message, and MeeBI opens their mail app with
// a ready draft to the developer. Nothing is sent by MeeBI itself.

import { useState } from 'react';
import { MessageSquare, Send } from 'lucide-react';
import { Btn, Modal, cx } from '../common';

export const FEEDBACK_EMAIL = 'meeketketantank@gmail.com';

/** The mailto: link for a draft: the subject as typed, and the message after "Dear Developer,". */
export function feedbackMailto(subject: string, message: string): string {
  const body = `Dear Developer,\n\n${message.trim()}\n`;
  return `mailto:${FEEDBACK_EMAIL}?subject=${encodeURIComponent(subject.trim() || 'MeeBI feedback')}&body=${encodeURIComponent(body)}`;
}

export function FeedbackDialog({ onClose }: { onClose: () => void }) {
  const [subject, setSubject] = useState('');
  const [message, setMessage] = useState('');
  const ready = subject.trim().length > 0 && message.trim().length > 0;
  const send = () => {
    if (!ready) return;
    window.location.href = feedbackMailto(subject, message);
    onClose();
  };
  return (
    <Modal title={<span className="flex items-center gap-2"><MessageSquare aria-hidden className="h-4 w-4 text-blue-600" />Give feedback</span>} onClose={onClose} width={520}
      footer={<><Btn variant="ghost" onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={send} disabled={!ready}><Send aria-hidden className="h-3.5 w-3.5" />Send</Btn></>}>
      <form className="space-y-3" onSubmit={e => { e.preventDefault(); send(); }}>
        <p className="text-sm text-slate-600">Tell us what to fix or add. <b>Send</b> opens your mail app with the email ready to {FEEDBACK_EMAIL}; check it and press send there.</p>
        <label className="block">
          <span className="mb-1 block text-xs font-medium text-slate-600">Subject</span>
          <input autoFocus value={subject} onChange={e => setSubject(e.target.value)} maxLength={150} placeholder="e.g. Pivot totals look wrong"
            className="h-9 w-full rounded-md border border-slate-300 px-2.5 text-sm focus:border-blue-500 focus:outline-none" />
        </label>
        <label className="block">
          <span className="mb-1 block text-xs font-medium text-slate-600">Message</span>
          <textarea value={message} onChange={e => setMessage(e.target.value)} rows={6} maxLength={4000} placeholder="What happened, what you expected, or your idea…"
            className="w-full rounded-md border border-slate-300 px-2.5 py-2 text-sm focus:border-blue-500 focus:outline-none" />
        </label>
        <p className="text-[11px] text-slate-500">The email starts with "Dear Developer," followed by your message. Don't include passwords or private data.</p>
      </form>
    </Modal>
  );
}

/** The home screen's "Give feedback" button, with its dialog. */
export function FeedbackButton({ className }: { className?: string }) {
  const [open, setOpen] = useState(false);
  return (
    <>
      <button type="button" onClick={() => setOpen(true)}
        className={cx('inline-flex shrink-0 items-center gap-1.5 rounded-full border border-slate-200 bg-white px-3 py-1.5 text-sm font-medium text-slate-700 shadow-sm hover:border-blue-300 hover:bg-blue-50 hover:text-blue-700 focus:outline-none focus-visible:ring-2 focus-visible:ring-blue-500', className)}>
        <MessageSquare aria-hidden className="h-4 w-4 text-blue-600" />Give feedback
      </button>
      {open && <FeedbackDialog onClose={() => setOpen(false)} />}
    </>
  );
}
