import { describe, it, expect } from 'vitest';
import {
  lookupLemma,
  lookupInflections,
  lookupAntonyms,
  lookupSynonyms,
  stemsAndForms,
  areSynonyms,
  areAntonyms
} from '../dictionary';
import { isEnglishWord, stems } from '../english';

describe('English Lexicon & Dictionary Engine', () => {
  it('correctly maps inflected tenses to base lemmas', () => {
    expect(lookupLemma('left')).toBe('leave');
    expect(lookupLemma('went')).toBe('go');
    expect(lookupLemma('gone')).toBe('go');
    expect(lookupLemma('did')).toBe('do');
    expect(lookupLemma('done')).toBe('do');
    expect(lookupLemma('exited')).toBe('exit');
    expect(lookupLemma('departed')).toBe('depart');
    expect(lookupLemma('resigned')).toBe('resign');
    expect(lookupLemma('bought')).toBe('buy');
    expect(lookupLemma('sold')).toBe('sell');
    expect(lookupLemma('abandoned')).toBe('abandon');
    expect(lookupLemma('employees')).toBe('employee');
  });

  it('provides all inflections and tenses from base lemma', () => {
    const leaveForms = lookupInflections('leave');
    expect(leaveForms).toContain('left');
    expect(leaveForms).toContain('leaving');

    const goForms = lookupInflections('go');
    expect(goForms).toContain('went');
    expect(goForms).toContain('gone');

    const exitForms = lookupInflections('exit');
    expect(exitForms).toContain('exited');
    expect(exitForms).toContain('exiting');
  });

  it('correctly finds antonyms and negations across English words', () => {
    expect(areAntonyms('hire', 'fire')).toBe(true);
    expect(areAntonyms('gain', 'loss')).toBe(true);
    expect(areAntonyms('profit', 'loss')).toBe(true);
    expect(areAntonyms('high', 'low')).toBe(true);
    expect(areAntonyms('higher', 'lower')).toBe(true);
    expect(areAntonyms('highest', 'lowest')).toBe(true);
    expect(areAntonyms('increase', 'decrease')).toBe(true);
    expect(areAntonyms('employed', 'unemployed')).toBe(true);
    expect(areAntonyms('arrive', 'leave')).toBe(true);

    const ants = lookupAntonyms('hire');
    expect(ants).toContain('fire');
  });

  it('identifies synonyms across English vocabulary', () => {
    expect(areSynonyms('gain', 'increase')).toBe(true);
    expect(areSynonyms('client', 'customer')).toBe(true);
    expect(areSynonyms('quit', 'resign')).toBe(true);
    expect(areSynonyms('employee', 'worker')).toBe(true);

    const clientSyns = lookupSynonyms('client');
    expect(clientSyns.length).toBeGreaterThan(0);

    const forms = stemsAndForms('abandon');
    expect(forms).toContain('abandon');
    expect(forms).toContain('abandoned');
  });

  it('stems() in english.ts utilizes dictionary lemmatization and inflections', () => {
    const departedStems = stems('departed');
    expect(departedStems).toContain('depart');

    const leftStems = stems('left');
    expect(leftStems).toContain('leave');

    const exitedStems = stems('exited');
    expect(exitedStems).toContain('exit');
  });

  it('recognizes vocabulary trained from dictionary/merged.json in isEnglishWord', () => {
    expect(isEnglishWord('aardwolf')).toBe(true);
    expect(isEnglishWord('abacus')).toBe(true);
    expect(isEnglishWord('abalone')).toBe(true);
    expect(isEnglishWord('abbreviate')).toBe(true);
    expect(isEnglishWord('abnegate')).toBe(true);
  });
});
