// Optional: a language model running on this computer (Ollama, with Llama 3,
// Mistral or any model pulled into it) can explain a formula in its own words.
// Off unless the person turns it on. Only the formula text and its error code
// are sent, never cell values or sheet data, and only to the address they gave.

export interface LocalModelSettings { enabled: boolean; url: string; model: string }

const KEY = 'meebi.localModel';
export const LOCAL_MODEL_DEFAULTS: LocalModelSettings = { enabled: false, url: 'http://localhost:11434', model: 'llama3' };

export function loadLocalModel(): LocalModelSettings {
  try { return { ...LOCAL_MODEL_DEFAULTS, ...(JSON.parse(localStorage.getItem(KEY) ?? '{}') as Partial<LocalModelSettings>) }; } catch { return { ...LOCAL_MODEL_DEFAULTS }; }
}

export function saveLocalModel(s: LocalModelSettings) {
  try { localStorage.setItem(KEY, JSON.stringify(s)); } catch { /* private window: settings last for this visit */ }
}

/** The prompt sent to the model: the formula and its error, nothing from the sheet. */
export function formulaPrompt(formula: string, error?: string | null): string {
  return [
    'Explain this spreadsheet formula in plain English for someone who is not an expert. Keep it short.',
    error ? `It currently shows ${error}. Say the most likely cause and give a corrected formula on its own line starting with "Fix: =".` : '',
    'Do not use em dashes.',
    '',
    formula,
  ].filter(Boolean).join('\n');
}

const LONG_DASH = new RegExp(`\\s*[${String.fromCharCode(8211, 8212)}]\\s*`, 'g');

export async function askLocalModel(s: LocalModelSettings, formula: string, error?: string | null, timeoutMs = 60_000): Promise<string> {
  const url = s.url.replace(/\/+$/, '') + '/api/generate';
  const res = await fetch(url, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ model: s.model, prompt: formulaPrompt(formula, error), stream: false }),
    signal: AbortSignal.timeout(timeoutMs),
  });
  if (!res.ok) throw new Error(`the model answered ${res.status}`);
  const data = await res.json() as { response?: string };
  // the app's text rule: no long dashes, even in what the model writes
  return (data.response ?? '').replace(LONG_DASH, ', ').trim();
}
