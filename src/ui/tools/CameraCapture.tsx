import { useCallback, useEffect, useRef, useState } from 'react';
import { Camera, RefreshCw, SwitchCamera, Upload, X } from 'lucide-react';
import { Btn } from '../common';

type State = 'asking' | 'live' | 'denied' | 'none' | 'insecure' | 'error';

/** Words for what went wrong, in the person's terms. */
export function cameraProblem(e: unknown): { state: State; message: string } {
  const name = (e as { name?: string })?.name ?? '';
  if (!window.isSecureContext) return { state: 'insecure', message: 'The camera only works on a secure (https) page or in the desktop app. Open MeeBI from its https address, or take a photo and upload it instead.' };
  if (name === 'NotAllowedError' || name === 'SecurityError') return { state: 'denied', message: 'Camera access is blocked. Click the camera icon in the address bar (or the site settings) and choose Allow, then press Try again. You can also take a photo and upload it.' };
  if (name === 'NotFoundError' || name === 'OverconstrainedError' || name === 'DevicesNotFoundError') return { state: 'none', message: 'No camera was found on this device. Upload a photo or screenshot instead.' };
  if (name === 'NotReadableError' || name === 'TrackStartError') return { state: 'error', message: 'The camera is in use by another app. Close that app and press Try again.' };
  return { state: 'error', message: `The camera could not start${(e as Error)?.message ? ` (${(e as Error).message})` : ''}. You can upload a photo instead.` };
}

/** A live camera view with a capture button; the photo comes back as a Blob. */
export function CameraCapture({ onCapture, onClose }: { onCapture: (b: Blob) => void; onClose: () => void }) {
  const video = useRef<HTMLVideoElement>(null);
  const stream = useRef<MediaStream | null>(null);
  const [state, setState] = useState<State>('asking');
  const [message, setMessage] = useState('');
  const [facing, setFacing] = useState<'environment' | 'user'>('environment');
  const [devices, setDevices] = useState(0);

  const stop = useCallback(() => { stream.current?.getTracks().forEach(t => t.stop()); stream.current = null; }, []);
  const start = useCallback(async (mode: 'environment' | 'user') => {
    stop(); setState('asking'); setMessage('');
    if (!navigator.mediaDevices?.getUserMedia) { const p = cameraProblem(new Error('unsupported')); setState(window.isSecureContext ? 'none' : p.state); setMessage(window.isSecureContext ? 'This browser cannot use the camera. Upload a photo instead.' : p.message); return; }
    try {
      let s: MediaStream;
      try { s = await navigator.mediaDevices.getUserMedia({ video: { facingMode: { ideal: mode }, width: { ideal: 1920 }, height: { ideal: 1080 } }, audio: false }); }
      catch (e) { if ((e as { name?: string }).name === 'OverconstrainedError') s = await navigator.mediaDevices.getUserMedia({ video: true, audio: false }); else throw e; }
      stream.current = s;
      const v = video.current;
      if (v) { v.srcObject = s; v.setAttribute('playsinline', 'true'); await v.play().catch(() => undefined); }
      setState('live');
      try { setDevices((await navigator.mediaDevices.enumerateDevices()).filter(d => d.kind === 'videoinput').length); } catch { /* ignore */ }
    } catch (e) { const p = cameraProblem(e); setState(p.state); setMessage(p.message); }
  }, [stop]);

  useEffect(() => { void start(facing); return stop; }, []); // eslint-disable-line react-hooks/exhaustive-deps

  const snapping = useRef(false);
  const snap = () => {
    const v = video.current;
    if (!v || !v.videoWidth || snapping.current) return;
    snapping.current = true;
    const c = document.createElement('canvas');
    c.width = v.videoWidth; c.height = v.videoHeight;
    c.getContext('2d')!.drawImage(v, 0, 0);
    c.toBlob(b => { if (b) { stop(); onCapture(b); } else snapping.current = false; }, 'image/jpeg', 0.95);
  };

  return (
    <div className="rounded-xl border border-slate-300 bg-slate-900 p-3 text-white">
      <div className="mb-2 flex items-center justify-between text-sm font-semibold"><span className="flex items-center gap-2"><Camera className="h-4 w-4" />Take a photo of the table</span><button type="button" aria-label="Close camera" onClick={() => { stop(); onClose(); }} className="rounded p-2 hover:bg-white/10 sm:p-1"><X className="h-4 w-4" /></button></div>
      <div className="relative overflow-hidden rounded-lg bg-black">
        <video ref={video} muted playsInline className={state === 'live' ? 'mx-auto max-h-[55vh] w-full object-contain' : 'hidden'} />
        {state === 'asking' && <div className="p-10 text-center text-sm text-slate-300">Starting the camera… allow access if your browser asks.</div>}
        {state !== 'live' && state !== 'asking' && <div role="alert" className="p-6 text-center text-sm text-amber-200">{message}</div>}
      </div>
      <div className="mt-2 flex flex-wrap items-center justify-center gap-2">
        {state === 'live' && <Btn variant="primary" className="h-11 px-5 text-base sm:h-8 sm:px-3 sm:text-sm" onClick={snap}><Camera className="h-4 w-4" />Take photo</Btn>}
        {state === 'live' && devices > 1 && <Btn onClick={() => { const m = facing === 'environment' ? 'user' : 'environment'; setFacing(m); void start(m); }}><SwitchCamera className="h-4 w-4" />Switch camera</Btn>}
        {(state === 'denied' || state === 'error') && <Btn onClick={() => void start(facing)}><RefreshCw className="h-4 w-4" />Try again</Btn>}
        {/* on a phone this opens the camera app itself, which works even where the live view cannot */}
        <label className="inline-flex cursor-pointer items-center gap-1.5 rounded-md border border-slate-500 bg-slate-800 px-3 py-1.5 text-sm hover:bg-slate-700"><Upload className="h-4 w-4" />Use the phone's camera app<input type="file" accept="image/*" capture="environment" className="hidden" onChange={e => { const f = e.target.files?.[0]; if (f) { stop(); onCapture(f); } e.target.value = ''; }} /></label>
      </div>
    </div>
  );
}
