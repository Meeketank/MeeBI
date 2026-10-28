import { useState } from 'react';
import { clearAIAccessKey, hasAIAccessKey, setAIAccessKey } from '../../engine/ai/access';

/** Private-preview access: never saved to localStorage or included in the frontend build. */
export function AIAccessControl() {
  const [input,setInput]=useState('');
  const [unlocked,setUnlocked]=useState(()=>hasAIAccessKey());
  const [message,setMessage]=useState('');
  const save=()=>{
    if(input.trim().length<32){setMessage('Ask the MeeBI administrator for the private AI access code (at least 32 characters).');return;}
    setAIAccessKey(input);
    setInput('');setUnlocked(true);setMessage('Access code held in browser-tab memory. The server will validate it for each request.');
  };
  const clear=()=>{clearAIAccessKey();setUnlocked(false);setInput('');setMessage('Access code cleared.');};
  return <div className="rounded-lg border bg-slate-50 p-2 text-xs text-slate-700 space-y-2">
    <p className="font-medium">Private online AI access</p>
    {unlocked
      ? <div className="flex flex-wrap items-center gap-2"><span>Access code entered. It stays in this tab's memory.</span>
          <button type="button" onClick={clear} className="rounded border px-2 py-1">Clear access code</button></div>
      : <div className="flex flex-wrap items-center gap-2">
          <input aria-label="MeeBI private AI access code" className="min-w-0 flex-1 rounded border p-2"
            type="password" autoComplete="off" placeholder="Enter private AI access code"
            value={input} onChange={e=>setInput(e.target.value)}/>
          <button type="button" className="rounded border px-3 py-2" onClick={save}>Use code</button>
        </div>}
    {message&&<p role="status">{message}</p>}
  </div>;
}
