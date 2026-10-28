// One list of the app's own commands and the keys that run them. The shortcuts sheet, the menus, the
// command palette, the views bar and the key handler all read the keys from here, so a key shown
// anywhere is the key that works. Anyone can change these keys on the shortcuts sheet; the change is
// remembered on this device.

import { useSyncExternalStore } from 'react';

/** A key combination written as "Ctrl+Shift+P": Ctrl, then Alt, then Shift, then the key. */
export type Combo = string;

export interface AppCommandDef {
  /** The same id the command palette uses for the command. */
  id: string;
  label: string;
  group: 'General' | 'Go to' | 'Help';
  /** The keys it has until someone changes them. */
  keys: Combo[];
  /** Runs even while a dialog is open (the others wait until it is closed). */
  overDialogs?: boolean;
}

export const APP_COMMANDS: AppCommandDef[] = [
  { id: 'palette', label: 'Search, run a command or ask a question', group: 'General', keys: ['Ctrl+Shift+P'], overDialogs: true },
  { id: 'ask', label: 'Ask a question about the data', group: 'General', keys: ['Alt+Shift+A'] },
  { id: 'areas:next', label: 'Move to the next area (views bar, top bar, ribbon, sheet, sheet tabs)', group: 'General', keys: ['F6'] },
  { id: 'areas:prev', label: 'Move to the previous area', group: 'General', keys: ['Shift+F6'] },
  { id: 'view:sheet', label: 'Go to Sheets', group: 'Go to', keys: ['Alt+Shift+1'] },
  { id: 'view:data', label: 'Go to the data model', group: 'Go to', keys: ['Alt+Shift+2'] },
  { id: 'view:pivot', label: 'Go to pivot tables', group: 'Go to', keys: ['Alt+Shift+3'] },
  { id: 'view:report', label: 'Go to Analytics (dashboards)', group: 'Go to', keys: ['Alt+Shift+4'] },
  { id: 'view:consolidated', label: 'Go to the consolidated report', group: 'Go to', keys: ['Alt+Shift+5'] },
  { id: 'view:code', label: 'Go to the code studio', group: 'Go to', keys: ['Alt+Shift+6'] },
  { id: 'shortcuts', label: 'Keyboard shortcuts (this list)', group: 'Help', keys: ['F1', 'Ctrl+/'], overDialogs: true },
  { id: 'help', label: 'Help centre', group: 'Help', keys: ['Shift+F1'] },
  { id: 'history', label: 'Undo history', group: 'Help', keys: ['Alt+Shift+Z'] },
  { id: 'contrast', label: 'Turn high contrast on or off', group: 'Help', keys: ['Alt+Shift+C'] },
];

/**
 * Keys that already do something everyone relies on (the browser, the sheet, editing text), so they
 * cannot be given to a command. The sheet's other keys are only warned about, since they are many.
 */
const RESERVED: Record<Combo, string> = {
  'Ctrl+C': 'Copy', 'Ctrl+X': 'Cut', 'Ctrl+V': 'Paste', 'Ctrl+Z': 'Undo', 'Ctrl+Y': 'Redo', 'Ctrl+A': 'Select all',
  'Ctrl+S': 'Save', 'Ctrl+O': 'Open', 'Ctrl+P': 'Print', 'Ctrl+F': 'Find', 'Ctrl+W': 'Close the browser tab',
  'Ctrl+T': 'Create table', 'Ctrl+N': 'New browser window', 'Ctrl+L': 'Browser address bar', 'Ctrl+R': 'Find and replace',
  'Ctrl+Shift+R': 'Recalculate and refresh workbook', 'Ctrl+Shift+T': 'Table total row', 'Ctrl+Shift+N': 'New private window',
  Tab: 'Move between controls', 'Shift+Tab': 'Move between controls', Escape: 'Close a menu or dialog', Enter: 'Run or confirm',
  F5: 'Go to', F12: 'Save as', 'Alt+F4': 'Close the window',
};

/** Keys the sheet uses. A command can take one, but the sheet then stops doing it, so the person is told. */
const SHEET_KEYS: Record<Combo, string> = {
  F2: 'Edit the active cell', 'Shift+F2': 'Add or edit a note', F3: 'Names', 'Shift+F3': 'Insert function', F4: 'Repeat last action',
  F7: 'Data Doctor', F8: 'Extend selection', 'Shift+F8': 'Add to selection', F9: 'Recalculate', F10: 'Go to the ribbon',
  F11: 'Chart on a new sheet', 'Shift+F11': 'New sheet', 'Alt+F1': 'Insert a chart', 'Ctrl+F1': 'Show or hide the ribbon',
  'Ctrl+Shift+F1': 'Full screen', 'Alt+Shift+F1': 'New sheet', 'Alt+F5': 'Refresh all queries', 'Alt+F8': 'Macros', 'Alt+F11': 'Macros',
  'Alt+F12': 'Power Query editor', 'Ctrl+F12': 'Open', 'Ctrl+Q': 'Quick analysis', 'Ctrl+Shift+G': 'Workbook statistics',
  'Ctrl+Shift+L': 'Toggle filter', 'Ctrl+Shift+F': 'Format cells', 'Ctrl+Shift+O': 'Select cells with notes', 'Ctrl+D': 'Fill down',
  'Ctrl+E': 'Flash Fill', 'Ctrl+K': 'Insert link', 'Ctrl+G': 'Go to', 'Ctrl+H': 'Find and replace', 'Ctrl+B': 'Bold', 'Ctrl+I': 'Italic',
  'Ctrl+U': 'Underline', 'Ctrl+1': 'Format cells', 'Alt+=': 'AutoSum', 'Alt+Q': 'Search for a command', 'Alt+H': 'Home tab',
  'Alt+N': 'Insert tab', 'Alt+P': 'Page Layout tab', 'Alt+M': 'Formulas tab', 'Alt+A': 'Data tab', 'Alt+R': 'Review tab',
  'Alt+W': 'View tab', 'Alt+L': 'Developer tab', 'Alt+Y': 'Auto tab', 'Ctrl+Alt+H': 'Style all headers', 'Ctrl+Alt+D': 'Style all data cells',
};

const STORE_KEY = 'meebi.shortcuts';
type Overrides = Record<string, Combo[]>;

function readOverrides(): Overrides {
  try {
    const raw = JSON.parse(localStorage.getItem(STORE_KEY) ?? '{}');
    return raw && typeof raw === 'object' && !Array.isArray(raw) ? raw as Overrides : {};
  } catch { return {}; }
}

let overrides: Overrides = readOverrides();
const listeners = new Set<() => void>();
let version = 0;

function save() {
  try { localStorage.setItem(STORE_KEY, JSON.stringify(overrides)); } catch { /* private window: lasts until the page closes */ }
  version++;
  listeners.forEach(l => l());
}

export const commandById = (id: string) => APP_COMMANDS.find(c => c.id === id);

/** The keys that run a command now: the person's own, or the defaults. */
export function keysFor(id: string): Combo[] {
  return overrides[id] ?? commandById(id)?.keys ?? [];
}

export const isCustomised = (id: string) => !!overrides[id];

/** Give a command new keys. An empty list turns its shortcut off. */
export function setKeys(id: string, keys: Combo[]) {
  if (!commandById(id)) return;
  overrides = { ...overrides, [id]: [...new Set(keys.map(normaliseCombo).filter(Boolean))] };
  save();
}

/** Put one command's keys back to the defaults, or every command's when no id is given. */
export function resetKeys(id?: string) {
  if (id) { const { [id]: _drop, ...rest } = overrides; overrides = rest; } else overrides = {};
  save();
}

/** Re-render when someone changes a key. */
export function useShortcutVersion(): number {
  return useSyncExternalStore(cb => { listeners.add(cb); return () => listeners.delete(cb); }, () => version, () => version);
}

/** Load the saved keys again (tests, and another window that changed them). */
export function reloadShortcuts() { overrides = readOverrides(); version++; listeners.forEach(l => l()); }

const MODS = ['Ctrl', 'Alt', 'Shift'] as const;
const KEY_NAMES: Record<string, string> = { esc: 'Escape', ' ': 'Space', spacebar: 'Space', del: 'Delete', up: 'ArrowUp', down: 'ArrowDown', left: 'ArrowLeft', right: 'ArrowRight' };

/** Writes a combo the one way the app compares them: "ctrl + shift + p" becomes "Ctrl+Shift+P". */
export function normaliseCombo(combo: string): Combo {
  const parts = combo.split(/\s*\+\s*(?=.)/).map(p => p.trim()).filter(Boolean);
  if (!parts.length) return '';
  const mods = new Set<string>();
  let key = '';
  for (const p of parts) {
    const low = p.toLowerCase();
    if (low === 'ctrl' || low === 'control' || low === 'cmd' || low === 'meta' || low === '⌘') mods.add('Ctrl');
    else if (low === 'alt' || low === 'option' || low === '⌥') mods.add('Alt');
    else if (low === 'shift' || low === '⇧') mods.add('Shift');
    else key = p;
  }
  if (!key) return '';
  key = KEY_NAMES[key.toLowerCase()] ?? key;
  if (key.length === 1) key = key.toUpperCase();
  else if (/^f\d{1,2}$/i.test(key)) key = key.toUpperCase();
  else key = key[0].toUpperCase() + key.slice(1);
  return [...MODS.filter(m => mods.has(m)), key].join('+');
}

interface KeyLike { key: string; code?: string; ctrlKey: boolean; metaKey: boolean; altKey: boolean; shiftKey: boolean }

/**
 * The combo a key press makes. The physical key is used for letters and digits, so Alt+Shift+1 is
 * "Alt+Shift+1" and not "Alt+!" (and Option on a Mac, which types other characters, still works).
 */
export function comboFromEvent(e: KeyLike): Combo | null {
  if (['Control', 'Shift', 'Alt', 'Meta', 'AltGraph', 'CapsLock', 'Dead', 'Unidentified'].includes(e.key)) return null;
  let key = e.key;
  const code = e.code ?? '';
  if (/^Key[A-Z]$/.test(code)) key = code.slice(3);
  else if (/^Digit\d$/.test(code)) key = code.slice(5);
  else if (code === 'Slash') key = '/';
  else if (code === 'Backslash') key = '\\';
  else if (code === 'Comma') key = ',';
  else if (code === 'Period') key = '.';
  else if (code === 'Semicolon') key = ';';
  else if (code === 'Quote') key = "'";
  else if (code === 'BracketLeft') key = '[';
  else if (code === 'BracketRight') key = ']';
  else if (code === 'Backquote') key = '`';
  else if (code === 'Minus') key = '-';
  else if (code === 'Equal') key = '=';
  return normaliseCombo([e.ctrlKey || e.metaKey ? 'Ctrl' : '', e.altKey ? 'Alt' : '', e.shiftKey ? 'Shift' : '', key].filter(Boolean).join('+'));
}

const isMac = () => typeof navigator !== 'undefined' && /Mac|iPhone|iPad/.test(navigator.platform || navigator.userAgent || '');

/** How a combo is shown: "Ctrl + Shift + P" (⌘ ⇧ P on a Mac). */
export function formatCombo(combo: Combo, mac = isMac()): string {
  const parts = normaliseCombo(combo).split('+');
  if (mac) return parts.map(p => (p === 'Ctrl' ? '⌘' : p === 'Alt' ? '⌥' : p === 'Shift' ? '⇧' : p)).join(' ');
  return parts.join(' + ');
}

/** A command's keys as one label, e.g. "F1 or Ctrl + /". Empty when it has none. */
export function shortcutLabel(id: string, mac?: boolean): string {
  return keysFor(id).map(k => formatCombo(k, mac)).join(' or ');
}

/** The value for aria-keyshortcuts, which screen readers announce: "Control+Shift+P F1". */
export function ariaKeys(id: string): string | undefined {
  const keys = keysFor(id);
  return keys.length ? keys.map(k => k.replace(/^Ctrl\b/, 'Control')).join(' ') : undefined;
}

/** The command a key press runs, if any. */
export function commandForCombo(combo: Combo | null): AppCommandDef | undefined {
  if (!combo) return undefined;
  return APP_COMMANDS.find(c => keysFor(c.id).includes(combo));
}

export interface KeyProblem { kind: 'blocked' | 'taken'; message: string; by?: string }

/**
 * Whether a combo can be given to a command. "blocked" cannot be used; "taken" means another command
 * or macro has it, and it moves to this command if the person goes ahead.
 */
export function checkCombo(combo: Combo, forId: string, macros: { name: string; shortcut?: string }[] = []): KeyProblem | null {
  const c = normaliseCombo(combo);
  const parts = c.split('+');
  const key = parts[parts.length - 1];
  const fKey = /^F\d{1,2}$/.test(key);
  if (!c) return { kind: 'blocked', message: 'Press a key.' };
  if (parts.length === 1 && !fKey) return { kind: 'blocked', message: 'Add Ctrl or Alt, so typing in a cell or box is not taken over. Function keys (F1 to F12) work on their own.' };
  if (parts.length === 2 && parts[0] === 'Shift' && !fKey) return { kind: 'blocked', message: 'Shift with a letter types a capital. Add Ctrl or Alt.' };
  if (RESERVED[c]) return { kind: 'blocked', message: `${formatCombo(c)} is kept for ${RESERVED[c]}.` };
  const other = APP_COMMANDS.find(x => x.id !== forId && keysFor(x.id).includes(c));
  if (other) return { kind: 'taken', by: other.id, message: `${formatCombo(c)} now runs "${other.label}". Saving moves it here.` };
  const macro = macros.find(m => m.shortcut && normaliseCombo(m.shortcut) === c);
  if (macro) return { kind: 'taken', message: `${formatCombo(c)} runs the macro "${macro.name}", which would no longer run from the keyboard.` };
  if (SHEET_KEYS[c]) return { kind: 'taken', message: `The sheet uses ${formatCombo(c)} for ${SHEET_KEYS[c]}. Saving makes it run this command instead.` };
  return null;
}

/** Give a combo to a command, taking it off any other command that had it. */
export function assignCombo(id: string, combo: Combo, replace?: Combo) {
  const c = normaliseCombo(combo);
  for (const other of APP_COMMANDS) {
    if (other.id !== id && keysFor(other.id).includes(c)) setKeys(other.id, keysFor(other.id).filter(k => k !== c));
  }
  const now = keysFor(id).filter(k => k !== c && k !== replace);
  setKeys(id, replace === undefined ? [...now, c] : [c, ...now]);
}

/** While the shortcuts sheet is listening for new keys, no shortcut runs. */
export const keyCapture = { active: false };
