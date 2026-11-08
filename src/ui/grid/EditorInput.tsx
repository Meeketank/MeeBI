import React, { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { useEdit, canInsertRef, toggleAbsolute, REF_COLORS } from './edit';
import { useStore } from '../../store/store';
import { useSuggestions, SuggestionList, SignatureHint, argNamesAt, type Suggestion } from './autocomplete';
import { formulaSpans, matchingBracket, BRACKET_COLORS, type Span } from '../../engine/formula/pretty';
import { useUi } from '../../store/ui';
import { cx } from '../common';

interface Props {
  variant: 'cell' | 'bar';
  className?: string;
  style?: React.CSSProperties;
  /** Move the point-mode cursor (cell editor only); returns the new cell. */
  onPointMove?: (dr: number, dc: number, extend: boolean, edge?: boolean) => void;
  onFocusBar?: () => void;
  placeholder?: string;
  readOnlyText?: string;
  /** colour the formula (functions, references, strings, bracket pairs) */
  highlight?: boolean;
  /** formula bar: several lines tall instead of one */
  expanded?: boolean;
}

const KIND_CLASS: Partial<Record<Span['kind'], string>> = {
  fn: 'text-blue-700 font-semibold', str: 'text-emerald-700', num: 'text-orange-700', bool: 'text-fuchsia-700', err: 'text-red-600 font-semibold',
  op: 'text-slate-500', sep: 'text-slate-500', name: 'text-teal-700', struct: 'text-cyan-700',
};

/** The coloured copy of the text drawn under the (transparent) textarea. */
function Highlight({ text, caret, active }: { text: string; caret: number; active: boolean }) {
  const spans = formulaSpans(text);
  const match = active ? matchingBracket(spans, caret) : null;
  return (
    <>
      {spans.map(sp => {
        let style: React.CSSProperties | undefined;
        let cls = KIND_CLASS[sp.kind];
        if (sp.kind === 'ref') style = { color: REF_COLORS[(sp.refIndex ?? 0) % REF_COLORS.length] };
        if (sp.kind === 'paren') {
          style = { color: sp.depth === -1 ? '#dc2626' : BRACKET_COLORS[(sp.depth ?? 0) % BRACKET_COLORS.length], fontWeight: 600 };
          if (match && (sp.start === match[0] || sp.start === match[1])) style = { ...style, background: '#e2e8f0', borderRadius: 2, outline: '1px solid #94a3b8' };
          if (sp.depth === -1) cls = 'underline decoration-wavy decoration-red-500';
        }
        return <span key={sp.start} className={cls} style={style}>{sp.text}</span>;
      })}
      {/* keep a trailing newline's line visible */}
      {text.endsWith('\n') && ' '}
    </>
  );
}

let measureCanvas: HTMLCanvasElement | undefined;

export function EditorInput({ variant, className, style, onPointMove, onFocusBar, placeholder, readOnlyText, highlight, expanded }: Props) {
  const edit = useEdit();
  const ref = useRef<HTMLTextAreaElement>(null);
  const under = useRef<HTMLDivElement>(null);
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
    // preventScroll: the editor sits in the grid's scrolling area, and a plain focus() made the
    // browser scroll the sheet, so the cell jumped away right after a double-click
    if (document.activeElement !== el) el.focus({ preventScroll: true });
    // a selection the user made (Shift or Ctrl+Shift with the arrows, a drag) ends at the caret: keep it
    const userSel = el.value === edit.text && el.selectionStart !== el.selectionEnd && (el.selectionStart === edit.caret || el.selectionEnd === edit.caret);
    if (!userSel && (el.selectionStart !== edit.caret || el.selectionEnd !== edit.caret)) el.setSelectionRange(edit.caret, edit.caret);
  }, [mine, edit.caret, edit.text]);

  const value = mine || (edit.active && variant === 'bar') ? edit.text : readOnlyText ?? '';
  const colour = !!highlight && value.startsWith('=');

  // the formula bar is one line, or grows with the formula when expanded
  useLayoutEffect(() => {
    const el = ref.current;
    if (!el || variant !== 'bar') return;
    el.style.height = 'auto';
    const max = Math.round(window.innerHeight * 0.45);
    el.style.height = (expanded ? Math.min(max, Math.max(84, el.scrollHeight)) : 28) + 'px';
    if (under.current) under.current.style.height = el.style.height;
  }, [value, variant, expanded]);

  // the cell editor is exactly the cell's size and only grows when the text needs more room:
  // wider first (up to maxWidth), then taller once long text has to wrap
  useLayoutEffect(() => {
    const el = ref.current;
    if (!el || variant !== 'cell') return;
    const minW = (style?.minWidth as number) ?? 0, maxW = (style?.maxWidth as number) ?? 800, minH = (style?.height as number) ?? 0;
    el.style.width = minW + 'px';
    const cs = getComputedStyle(el);
    const ctx = (measureCanvas ??= document.createElement('canvas')).getContext('2d');
    let text = 0;
    if (ctx) { ctx.font = cs.font; for (const line of edit.text.split('\n')) text = Math.max(text, ctx.measureText(line).width); }
    const chrome = parseFloat(cs.paddingLeft) + parseFloat(cs.paddingRight) + parseFloat(cs.borderLeftWidth) + parseFloat(cs.borderRightWidth);
    el.style.width = Math.min(maxW, Math.max(minW, Math.ceil(text + chrome + 4))) + 'px';
    el.style.height = minH + 'px';
    if (el.scrollHeight > el.clientHeight + 1) el.style.height = el.scrollHeight + (el.offsetHeight - el.clientHeight) + 'px';
    if (under.current) { under.current.style.width = el.style.width; under.current.style.height = el.style.height; }
  }, [edit.text, variant, style?.height, style?.minWidth, style?.maxWidth]);

  // near the bottom of the window the list opens above the cell, so it is never cut off
  const pop = useRef<HTMLDivElement>(null);
  const [popUp, setPopUp] = useState(false);
  const [dodged, setDodged] = useState(false);
  useEffect(() => { setDodged(false); }, [edit.r, edit.c, edit.sheetId]);

  useLayoutEffect(() => {
    const el = ref.current;
    if (!el || !mine) return;
    const r = el.getBoundingClientRect();
    const need = Math.max(pop.current?.offsetHeight ?? 0, 120);
    const up = variant === 'bar' ? false : (window.innerHeight - r.bottom < need + 8 && r.top > window.innerHeight - r.bottom && r.top > 250);
    if (up !== popUp) setPopUp(up);
  });

  const isUp = popUp ? !dodged : dodged;
  const isSide = isUp && edit.r <= 1 && variant === 'cell';
  const posClass = isSide ? 'left-full top-0 ml-2' : isUp ? 'bottom-full mb-1' : 'top-full mt-1';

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
    if ((e.ctrlKey || e.metaKey) && e.shiftKey && e.key.toLowerCase() === 'u') { e.preventDefault(); useUi.getState().setBarExpanded(!useUi.getState().barExpanded); return; }
    if ((e.ctrlKey || e.metaKey) && e.shiftKey && e.key.toLowerCase() === 'a') {
      // fill in the function's argument names, as Excel does
      e.preventDefault();
      const el = e.currentTarget, add = argNamesAt(edit.text, el.selectionStart);
      if (add) edit.setText(edit.text.slice(0, el.selectionStart) + add + edit.text.slice(el.selectionEnd), el.selectionStart + add.length);
      return;
    }
    if ((e.ctrlKey || e.metaKey) && e.key === 'Delete') {
      // delete from the caret to the end of the line
      e.preventDefault();
      const el = e.currentTarget, nl = edit.text.indexOf('\n', el.selectionStart);
      edit.setText(edit.text.slice(0, el.selectionStart) + (nl < 0 ? '' : edit.text.slice(nl)), el.selectionStart);
      return;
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
    if (arrows[e.key]) {
      const [dr, dc] = arrows[e.key];
      const pointable = canInsertRef(edit.text, e.currentTarget.selectionStart, edit.refSpan);
      if (pointable) {
        e.preventDefault();
        if (onPointMove) {
          onPointMove(dr, dc, e.shiftKey, e.ctrlKey || e.metaKey);
        } else {
          window.dispatchEvent(new CustomEvent('meebi:point-move', { detail: { dr, dc, extend: e.shiftKey, edge: e.ctrlKey || e.metaKey } }));
        }
        return;
      }
      if (variant === 'cell' && edit.mode === 'enter') {
        // with Ctrl or Shift held, Left and Right move or select through the text, as in Excel's editor
        if (dc !== 0 && (e.ctrlKey || e.metaKey || e.shiftKey)) return;
        e.preventDefault();
        edit.commit(dr === 1 ? 'down' : dr === -1 ? 'up' : dc === 1 ? 'right' : 'left');
      }
    }
  };

  return (
    <div className={cx('relative', variant === 'bar' && 'flex-1')}>
      {colour && (
        <div ref={under} aria-hidden="true" className={cx('pointer-events-none absolute inset-x-0 top-0 overflow-hidden bg-white', className)}
          style={{ ...style, whiteSpace: 'pre-wrap', overflowWrap: 'break-word', color: '#1e293b' }}>
          <Highlight text={value} caret={edit.caret} active={mine} />
        </div>
      )}
      <textarea
        ref={ref}
        rows={1}
        spellCheck={false}
        value={value}
        placeholder={placeholder}
        onFocus={() => { if (variant === 'bar') onFocusBar?.(); }}
        onChange={e => edit.setText(e.target.value, e.target.selectionStart)}
        onSelect={e => edit.setCaret((e.target as HTMLTextAreaElement).selectionStart)}
        onKeyUp={e => edit.setCaret((e.target as HTMLTextAreaElement).selectionStart)}
        onClick={e => edit.setCaret((e.target as HTMLTextAreaElement).selectionStart)}
        onKeyDown={onKeyDown}
        onScroll={e => { if (under.current) under.current.scrollTop = e.currentTarget.scrollTop; }}
        className={cx('relative resize-none outline-none', colour ? 'bg-transparent text-transparent caret-slate-800 selection:bg-blue-200/70' : 'bg-white', className)}
        style={colour ? { ...style, whiteSpace: 'pre-wrap', overflowWrap: 'break-word', WebkitTextFillColor: 'transparent' } : style}
        aria-label={variant === 'bar' ? 'Formula bar' : 'Cell editor'}
      />
      {mine && (
        <div
          ref={pop}
          onPointerEnter={() => {
            if (!showAc) setDodged(d => !d);
          }}
          className={cx(
            'absolute z-50 flex flex-col gap-1 transition-all duration-150',
            !isSide && 'left-0',
            showAc ? 'pointer-events-auto' : 'pointer-events-auto select-none cursor-default',
            posClass
          )}
        >
          {showAc ? (
            <SuggestionList items={sugg.items} active={acIdx} onPick={accept} />
          ) : (
            <SignatureHint
              text={edit.text}
              caret={edit.caret}
              onInsert={snippet => {
                const before = edit.text.slice(0, edit.caret);
                const after = edit.text.slice(edit.caret);
                edit.setText(before + snippet + after, edit.caret + snippet.length);
              }}
            />
          )}
        </div>
      )}
    </div>
  );
}
