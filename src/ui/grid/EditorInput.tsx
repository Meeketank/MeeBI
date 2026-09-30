import React, { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { useEdit, canInsertRef } from './edit';
import { useStore } from '../../store/store';
import { useSuggestions, SuggestionList, SignatureHint, type Suggestion } from './autocomplete';
import { tokenize, refToString } from '../../engine/formula/parser';
import { cx } from '../common';

/** Cycle $ anchoring of the reference at the caret (Excel's F4). */
function toggleAbsolute(text: string, caret: number): { text: string; caret: number } | null {
  if (!text.startsWith('=')) return null;
  let toks;
  try { toks = tokenize(text.slice(1)); } catch { return null; }
  let pos = 1;
  for (const t of toks) {
    const start = pos, end = pos + t.s.length;
    pos = end;
    if (t.t !== 'ref' || caret < start || caret > end) continue;
    const cyc = (p: typeof t.ref.a) => {
      const state = (p.colAbs ? 2 : 0) + (p.rowAbs ? 1 : 0); // 0 A1, 3 $A$1, 1 A$1, 2 $A1
      const next = { 0: 3, 3: 1, 1: 2, 2: 0 }[state as 0 | 1 | 2 | 3];
      return { ...p, colAbs: next >= 2, rowAbs: next % 2 === 1 };
    };
    const ref = { ...t.ref, a: cyc(t.ref.a), b: t.ref.b ? cyc(t.ref.b) : undefined };
    const s = refToString(ref);
    return { text: text.slice(0, start) + s + text.slice(end), caret: start + s.length };
  }
  return null;
}

interface Props {
  variant: 'cell' | 'bar';
  className?: string;
  style?: React.CSSProperties;
  /** Move the point-mode cursor (cell editor only); returns the new cell. */
  onPointMove?: (dr: number, dc: number, extend: boolean) => void;
  onFocusBar?: () => void;
  placeholder?: string;
  readOnlyText?: string;
}

export function EditorInput({ variant, className, style, onPointMove, onFocusBar, placeholder, readOnlyText }: Props) {
  const edit = useEdit();
  const ref = useRef<HTMLTextAreaElement>(null);
  const [acIdx, setAcIdx] = useState(0);
  const [acDismissed, setAcDismissed] = useState(false);
  const mine = edit.active && edit.origin === variant;
  const sugg = useSuggestions(mine ? edit.text : '', edit.caret);
  const showAc = mine && !acDismissed && sugg.items.length > 0;

  useEffect(() => { setAcIdx(0); setAcDismissed(false); }, [edit.text]);

  // focus and caret sync
  useLayoutEffect(() => {
    const el = ref.current;
    if (!el || !mine) return;
    if (document.activeElement !== el) el.focus();
    if (el.selectionStart !== edit.caret || el.selectionEnd !== edit.caret) el.setSelectionRange(edit.caret, edit.caret);
  }, [mine, edit.caret, edit.text]);

  // auto-grow height for multi-line text in the cell editor
  useLayoutEffect(() => {
    const el = ref.current;
    if (!el || variant !== 'cell') return;
    el.style.height = 'auto';
    el.style.height = Math.max(el.scrollHeight, (style?.height as number) ?? 0) + 'px';
    el.style.width = 'auto';
    el.style.width = Math.max(el.scrollWidth + 4, (style?.minWidth as number) ?? 0) + 'px';
  }, [edit.text, variant, style?.height, style?.minWidth]);

  const accept = (s: Suggestion) => {
    const t = edit.text;
    const next = t.slice(0, sugg.start) + s.insert + t.slice(edit.caret);
    edit.setText(next, sugg.start + s.insert.length);
  };

  const onKeyDown = (e: React.KeyboardEvent<HTMLTextAreaElement>) => {
    e.stopPropagation();
    if (!edit.active) return;
    if (showAc) {
      if (e.key === 'ArrowDown') { e.preventDefault(); setAcIdx(i => (i + 1) % sugg.items.length); return; }
      if (e.key === 'ArrowUp') { e.preventDefault(); setAcIdx(i => (i - 1 + sugg.items.length) % sugg.items.length); return; }
      if (e.key === 'Tab' || (e.key === 'Enter' && !e.altKey)) { e.preventDefault(); accept(sugg.items[acIdx]); return; }
      if (e.key === 'Escape') { e.preventDefault(); setAcDismissed(true); return; }
    }
    if (e.key === 'Enter' && e.altKey) {
      e.preventDefault();
      const el = e.currentTarget;
      const t = edit.text.slice(0, el.selectionStart) + '\n' + edit.text.slice(el.selectionEnd);
      edit.setText(t, el.selectionStart + 1);
      return;
    }
    if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) {
      e.preventDefault();
      const err = useStore.getState().fillSelectionWith(edit.text);
      if (err) useStore.getState().toast(err, 'error'); else edit.cancel();
      return;
    }
    if (e.key === 'Enter') { e.preventDefault(); edit.commit(e.shiftKey ? 'up' : 'down'); return; }
    if (e.key === 'Tab') { e.preventDefault(); edit.commit(e.shiftKey ? 'left' : 'right'); return; }
    if (e.key === 'Escape') { e.preventDefault(); edit.cancel(); return; }
    if (e.key === 'F2') { e.preventDefault(); useEdit.setState({ mode: edit.mode === 'enter' ? 'edit' : 'enter' }); return; }
    if (e.key === 'F4') {
      e.preventDefault();
      const r = toggleAbsolute(edit.text, e.currentTarget.selectionStart);
      if (r) edit.setText(r.text, r.caret);
      return;
    }
    const arrows: Record<string, [number, number]> = { ArrowDown: [1, 0], ArrowUp: [-1, 0], ArrowRight: [0, 1], ArrowLeft: [0, -1] };
    if (arrows[e.key] && variant === 'cell' && edit.mode === 'enter') {
      const [dr, dc] = arrows[e.key];
      if (onPointMove && canInsertRef(edit.text, e.currentTarget.selectionStart, edit.refSpan)) {
        e.preventDefault();
        onPointMove(dr, dc, e.shiftKey);
        return;
      }
      e.preventDefault();
      edit.commit(dr === 1 ? 'down' : dr === -1 ? 'up' : dc === 1 ? 'right' : 'left');
    }
  };

  const value = mine || (edit.active && variant === 'bar') ? edit.text : readOnlyText ?? '';

  return (
    <div className={cx('relative', variant === 'bar' && 'flex-1')}>
      <textarea
        ref={ref}
        rows={1}
        spellCheck={false}
        value={value}
        placeholder={placeholder}
        onFocus={() => { if (variant === 'bar') onFocusBar?.(); }}
        onChange={e => edit.setText(e.target.value, e.target.selectionStart)}
        onSelect={e => edit.setCaret((e.target as HTMLTextAreaElement).selectionStart)}
        onKeyDown={onKeyDown}
        className={cx('resize-none bg-white outline-none', className)}
        style={style}
        aria-label={variant === 'bar' ? 'Formula bar' : 'Cell editor'}
      />
      {mine && (
        <div className="absolute left-0 top-full z-50 mt-1 flex flex-col gap-1">
          {showAc ? <SuggestionList items={sugg.items} active={acIdx} onPick={accept} /> : <SignatureHint text={edit.text} caret={edit.caret} />}
        </div>
      )}
    </div>
  );
}
