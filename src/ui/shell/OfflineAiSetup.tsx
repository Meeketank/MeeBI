// Desktop only: when the installer was told "set up offline Q&A now", the first time MeeBI opens
// this shows the one-time download with a progress bar. It can be sent to the background at any
// time; MeeBI keeps working meanwhile, with its built-in understanding.

import { useEffect, useRef } from 'react';
import { Sparkles } from 'lucide-react';
import { Modal, Btn } from '../common';
import { useStore } from '../../store/store';
import { isDesktop } from '../../desktop';
import { useOfflineAi, offlineStatus, startOfflineSetup, watchOfflineSetup, percent } from '../../store/offlineAi';

export function OfflineAiSetup() {
  const status = useOfflineAi(s => s.status);
  const dismissed = useOfflineAi(s => s.dismissed);
  const asked = useRef(false);
  const told = useRef(false);
  useEffect(() => {
    if (!isDesktop() || asked.current) return;
    asked.current = true;
    // the desktop bridge connects a moment after the page loads
    const t = setTimeout(async () => {
      const s = await offlineStatus();
      if (s && s.choice === 'now' && s.state !== 'ready') { await startOfflineSetup(); watchOfflineSetup(); }
      else if (s && (s.state === 'downloading' || s.state === 'verifying')) watchOfflineSetup();
    }, 1500);
    return () => clearTimeout(t);
  }, []);
  useEffect(() => {
    if (status?.state === 'ready' && asked.current && !told.current && (status.choice === 'now' || status.total > 0)) {
      told.current = true;
      useStore.getState().toast('Offline Q&A is ready: Ask now understands requests on this computer, even without the internet.', 'success');
    }
  }, [status]);
  const showing = !!status && status.choice === 'now' && !dismissed && status.state !== 'ready' && status.state !== '';
  if (!showing) return null;
  const pct = percent(status);
  const gb = (n: number) => (n / 1e9).toFixed(2);
  const close = () => useOfflineAi.setState({ dismissed: true });
  return (
    <Modal title={<span className="flex items-center gap-2"><Sparkles className="h-4 w-4 text-blue-600" />Setting up offline Q&A</span>} onClose={close} width={460}
      footer={<Btn variant="primary" onClick={close}>Continue in the background</Btn>}>
      <p className="text-sm text-slate-600">MeeBI is getting ready to answer questions about your data on this computer, even without the internet. This happens once.</p>
      <div className="mt-4 h-2 overflow-hidden rounded-full bg-slate-200" role="progressbar" aria-valuenow={pct} aria-valuemin={0} aria-valuemax={100}>
        <div className="h-full bg-blue-600 transition-all" style={{ width: `${status.state === 'verifying' ? 100 : pct}%` }} />
      </div>
      <p className="mt-2 text-xs text-slate-500">
        {status.state === 'verifying' ? 'Checking the download…'
          : status.state === 'failed' ? `Paused: ${status.error ?? 'the connection dropped'}. It will try again on its own.`
          : status.total ? `${pct}% (${gb(status.done)} of ${gb(status.total)} GB)` : 'Starting…'}
      </p>
      <p className="mt-3 text-xs text-slate-500">You can keep working while this finishes. Your data stays on this computer.</p>
    </Modal>
  );
}
