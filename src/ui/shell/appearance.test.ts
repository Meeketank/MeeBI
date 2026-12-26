import { describe, it, expect } from 'vitest';
import { readAppearance, isDark, ACCENTS, DENSITIES } from './appearance';

describe('appearance', () => {
  it('starts following the device, blue and comfortable when nothing was saved', () => {
    expect(readAppearance(null)).toEqual({ mode: 'system', accent: 'blue', density: 'comfortable' });
    expect(readAppearance('')).toEqual({ mode: 'system', accent: 'blue', density: 'comfortable' });
  });
  it('keeps what was saved', () => {
    expect(readAppearance('{"mode":"dark","accent":"violet","density":"compact"}')).toEqual({ mode: 'dark', accent: 'violet', density: 'compact' });
  });
  it('replaces damaged or unknown values with the defaults', () => {
    expect(readAppearance('{not json')).toEqual({ mode: 'system', accent: 'blue', density: 'comfortable' });
    expect(readAppearance('{"mode":"neon","accent":"pink","density":7}')).toEqual({ mode: 'system', accent: 'blue', density: 'comfortable' });
    expect(readAppearance('"dark"').mode).toBe('system');
    expect(readAppearance('null').accent).toBe('blue');
  });
  it('System follows the device', () => {
    const a = readAppearance('{"mode":"system"}');
    expect(isDark(a, true)).toBe(true);
    expect(isDark(a, false)).toBe(false);
    expect(isDark({ ...a, mode: 'dark' }, false)).toBe(true);
    expect(isDark({ ...a, mode: 'light' }, true)).toBe(false);
  });
  it('offers each accent and density once', () => {
    expect(new Set(ACCENTS.map(a => a.id)).size).toBe(ACCENTS.length);
    expect(new Set(DENSITIES.map(d => d.id)).size).toBe(DENSITIES.length);
  });
});
