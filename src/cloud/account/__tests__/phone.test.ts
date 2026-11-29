import { describe, it, expect } from 'vitest';
import { dialCountries, splitPhone, joinPhone, defaultCountry, dialOf } from '../phone';

describe('profile phone with country code', () => {
  it('lists countries with flag and calling code, India included', () => {
    const india = dialCountries().find(c => c.code === 'IN')!;
    expect(india).toMatchObject({ name: 'India', dial: '+91', flag: '🇮🇳' });
    expect(dialCountries().length).toBeGreaterThan(100);
  });
  it('writes the same "+91 98765 43210" format MeeForms stores, and nothing when left empty', () => {
    expect(joinPhone('IN', ' 98765 43210 ')).toBe('+91 98765 43210');
    expect(joinPhone('GB', '7700 900123')).toBe('+44 7700 900123');
    expect(joinPhone('IN', '   ')).toBe('');
  });
  it('reads a saved number back into country and number', () => {
    expect(splitPhone('+91 98765 43210')).toEqual({ country: 'IN', national: '98765 43210' });
    expect(splitPhone('+971 50 123 4567', 'IN')).toEqual({ country: 'AE', national: '50 123 4567' });
    expect(splitPhone('+919876543210')).toEqual({ country: 'IN', national: '9876543210' });
    expect(splitPhone('+1 415 555 0100', 'IN').country).toBe('US');
    expect(splitPhone('+1 416 555 0100', 'CA').country).toBe('CA');
    expect(splitPhone('98765 43210', 'IN')).toEqual({ country: 'IN', national: '98765 43210' });
    expect(splitPhone('', 'GB')).toEqual({ country: 'GB', national: '' });
    expect(dialOf('ZZ')).toBe('');
  });
  it('starts in India for an Indian time zone, else the browser region', () => {
    expect(defaultCountry(['en-US'], 'Asia/Kolkata')).toBe('IN');
    expect(defaultCountry(['en-GB', 'en'], 'Europe/London')).toBe('GB');
    expect(defaultCountry(['en'], 'UTC')).toBe('IN');
  });
});
