import { describe, it, expect, beforeEach } from 'vitest';
import {
  normaliseCombo, comboFromEvent, formatCombo, checkCombo, assignCombo, commandForCombo, keysFor, resetKeys, setKeys,
  shortcutLabel, ariaKeys, APP_COMMANDS,
} from '../../ui/shell/shortcuts';

const ev = (key: string, code: string, mods: Partial<{ ctrl: boolean; alt: boolean; shift: boolean; meta: boolean }> = {}) =>
  ({ key, code, ctrlKey: !!mods.ctrl, altKey: !!mods.alt, shiftKey: !!mods.shift, metaKey: !!mods.meta });

describe('app shortcuts', () => {
  beforeEach(() => resetKeys());

  it('writes every combo the same way', () => {
    expect(normaliseCombo('shift + ctrl + p')).toBe('Ctrl+Shift+P');
    expect(normaliseCombo('Ctrl + /')).toBe('Ctrl+/');
    expect(normaliseCombo('Ctrl++')).toBe('Ctrl++');
    expect(normaliseCombo('f6')).toBe('F6');
    expect(normaliseCombo('Cmd+Option+k')).toBe('Ctrl+Alt+K');
    expect(normaliseCombo('esc')).toBe('Escape');
  });

  it('reads the physical key, so Shift and Option do not change it', () => {
    expect(comboFromEvent(ev('!', 'Digit1', { alt: true, shift: true }))).toBe('Alt+Shift+1');
    expect(comboFromEvent(ev('å', 'KeyA', { alt: true }))).toBe('Alt+A');
    expect(comboFromEvent(ev('p', 'KeyP', { meta: true, shift: true }))).toBe('Ctrl+Shift+P');
    expect(comboFromEvent(ev('/', 'Slash', { ctrl: true }))).toBe('Ctrl+/');
    expect(comboFromEvent(ev('F1', 'F1'))).toBe('F1');
    expect(comboFromEvent(ev('Shift', 'ShiftLeft', { shift: true }))).toBeNull();
  });

  it('finds the command for a key, and leaves the sheet its own F1 keys', () => {
    expect(commandForCombo('F1')?.id).toBe('shortcuts');
    expect(commandForCombo('Ctrl+/')?.id).toBe('shortcuts');
    expect(commandForCombo('Ctrl+Shift+P')?.id).toBe('palette');
    expect(commandForCombo('Alt+Shift+4')?.id).toBe('view:report');
    // these belong to the sheet (insert chart, ribbon, full screen); they used to open the shortcuts list
    expect(commandForCombo('Alt+F1')).toBeUndefined();
    expect(commandForCombo('Ctrl+F1')).toBeUndefined();
    expect(commandForCombo('Ctrl+Shift+F1')).toBeUndefined();
  });

  it('shows keys the same way everywhere, with Mac symbols on a Mac', () => {
    expect(formatCombo('Ctrl+Shift+P', false)).toBe('Ctrl + Shift + P');
    expect(formatCombo('Ctrl+Shift+P', true)).toBe('⌘ ⇧ P');
    expect(shortcutLabel('shortcuts', false)).toBe('F1 or Ctrl + /');
    expect(ariaKeys('palette')).toBe('Control+Shift+P');
  });

  it('refuses keys that would break typing or the browser', () => {
    expect(checkCombo('K', 'help')?.kind).toBe('blocked');
    expect(checkCombo('Shift+K', 'help')?.kind).toBe('blocked');
    expect(checkCombo('Ctrl+C', 'help')?.kind).toBe('blocked');
    expect(checkCombo('Tab', 'help')?.kind).toBe('blocked');
    expect(checkCombo('F8', 'help')?.kind).toBe('taken');
    expect(checkCombo('F9', 'help')?.message).toMatch(/Recalculate/);
    expect(checkCombo('Ctrl+Alt+K', 'help')).toBeNull();
    expect(checkCombo('F4', 'help', [])?.kind).toBe('taken');
  });

  it('warns when a macro or another command has the key', () => {
    expect(checkCombo('Ctrl+Shift+P', 'help')).toMatchObject({ kind: 'taken', by: 'palette' });
    expect(checkCombo('Ctrl+Alt+K', 'help', [{ name: 'Tidy', shortcut: 'Ctrl+Alt+K' }])?.message).toMatch(/Tidy/);
  });

  it('moves a key from one command to another, replaces or adds, and resets', () => {
    assignCombo('help', 'Ctrl+Shift+P', 'Shift+F1');
    expect(keysFor('help')).toEqual(['Ctrl+Shift+P']);
    expect(keysFor('palette')).toEqual([]);
    expect(commandForCombo('Ctrl+Shift+P')?.id).toBe('help');
    assignCombo('help', 'Ctrl+Alt+K');
    expect(keysFor('help')).toEqual(['Ctrl+Shift+P', 'Ctrl+Alt+K']);
    resetKeys('palette');
    expect(keysFor('palette')).toEqual(['Ctrl+Shift+P']);
    setKeys('contrast', []);
    expect(shortcutLabel('contrast')).toBe('');
    resetKeys();
    expect(keysFor('help')).toEqual(['Shift+F1']);
  });

  it('gives no two commands the same default key', () => {
    const all = APP_COMMANDS.flatMap(c => c.keys);
    expect(new Set(all).size).toBe(all.length);
    for (const c of APP_COMMANDS) for (const k of c.keys) expect(normaliseCombo(k)).toBe(k);
  });
});
