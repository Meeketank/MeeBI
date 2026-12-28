// The browser's own right-click menu (Search Google, Inspect, Print, Translate) never shows. MeeBI's own menus
// (grid, pivot, visuals, tabs…) handle their right-click first; anything left over comes here: a text field
// gets Cut, Copy, Paste and Select all, selected text gets Copy, and everywhere else nothing opens.
import { useEffect, useState } from 'react';
import { Scissors, Copy, ClipboardPaste, TextSelect } from 'lucide-react';
import { ContextMenu, type MenuItem } from '../common';

type Field = HTMLInputElement | HTMLTextAreaElement;
const TEXT_TYPES = new Set(['text', 'search', 'url', 'tel', 'email', 'password', 'number', '']);
const fieldOf = (t: EventTarget | null): Field | null => {
  const f = (t as HTMLElement | null)?.closest?.('input, textarea') as Field | null;
  return f && !f.hasAttribute('data-grid-keys') && (f.tagName === 'TEXTAREA' || TEXT_TYPES.has((f as HTMLInputElement).type)) ? f : null;
};

export function AppContextMenu() {
  const [menu, setMenu] = useState<{ x: number; y: number; items: MenuItem[] } | null>(null);
  useEffect(() => {
    const onMenu = (e: MouseEvent) => {
      if (!fieldOf(e.target)) {
        // dialogs and menus stop their events from bubbling, so those never reach the bubble listener below
        if (!e.defaultPrevented && (e.target as HTMLElement | null)?.closest?.('[role=dialog], [role=menu], [role=listbox], [role=tooltip]')) e.preventDefault();
        return;
      }
      e.preventDefault();
      const field = fieldOf(e.target)!;
      const selected = field ? field.value.slice(field.selectionStart ?? 0, field.selectionEnd ?? 0) : '';
      const editable = !field.readOnly && !field.disabled;
      field.focus();
      const items: MenuItem[] = [
        { label: 'Cut', icon: <Scissors className="h-4 w-4" />, shortcut: 'Ctrl+X', disabled: !editable || !selected, onClick: () => { document.execCommand('cut'); } },
        { label: 'Copy', icon: <Copy className="h-4 w-4" />, shortcut: 'Ctrl+C', disabled: !selected, onClick: () => { document.execCommand('copy'); } },
        { label: 'Paste', icon: <ClipboardPaste className="h-4 w-4" />, shortcut: 'Ctrl+V', disabled: !editable, onClick: () => { field.focus(); void navigator.clipboard?.readText().then(t => { if (t) document.execCommand('insertText', false, t); }, () => undefined); } },
        { divider: true },
        { label: 'Select all', icon: <TextSelect className="h-4 w-4" />, shortcut: 'Ctrl+A', onClick: () => { field.focus(); field.select(); } },
      ];
      setMenu({ x: e.clientX, y: e.clientY, items });
    };
    // capture: a text field's menu is ours alone (no app menu sits on a field), and dialogs would hide it from a bubble listener
    document.addEventListener('contextmenu', onMenu, true);
    // bubble: whatever no app menu took (they call preventDefault first) shows nothing, or Copy for selected text
    const leftover = (e: MouseEvent) => {
      if (e.defaultPrevented) return;
      e.preventDefault();
      const selected = window.getSelection()?.toString() ?? '';
      if (selected) setMenu({ x: e.clientX, y: e.clientY, items: [{ label: 'Copy', icon: <Copy className="h-4 w-4" />, shortcut: 'Ctrl+C', onClick: () => { document.execCommand('copy'); } }] });
    };
    document.addEventListener('contextmenu', leftover);
    return () => { document.removeEventListener('contextmenu', onMenu, true); document.removeEventListener('contextmenu', leftover); };
  }, []);
  return menu ? <ContextMenu x={menu.x} y={menu.y} items={menu.items} onClose={() => setMenu(null)} /> : null;
}
