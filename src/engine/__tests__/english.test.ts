import { describe, it, expect } from 'vitest';
import { tidyQuestion, closeWords } from '../english';

const domain = new Set(['company', 'name', 'industry', 'annual', 'revenue', 'cr', 'state', 'infosys', 'retail', 'y']);

describe('reading everyday English', () => {
  it('puts misspellings right, toward the data first', () => {
    const t = tidyQuestion('which compnay has the least slaes in the indstry', domain);
    expect(t.text).toBe('which company has the least sales in the industry');
    expect(t.fixes).toEqual([['compnay', 'company'], ['slaes', 'sales'], ['indstry', 'industry']]);
    expect(tidyQuestion('revenu of infosis', domain).text).toBe('revenue of infosys');
    expect(tidyQuestion('whihc departmnt has highst attrition').text).toBe('which department has highest attrition');
  });

  it('never changes a real word, a number or a code', () => {
    for (const s of ['which state has the most companies', 'orders above 1500 in Q3', 'sales of SKU A12 in 2024', 'the GST for UPI payments']) expect(tidyQuestion(s, domain).text).toBe(s);
  });

  it('spells out short forms, chat spelling and number words', () => {
    expect(tidyQuestion("what's the avg revenue", domain).text).toBe('what is the average revenue');
    expect(tidyQuestion('pls tell me wat r the top five companies', domain).text).toBe('what are the top 5 companies');
    expect(tidyQuestion('hw many companies dont have revenue', domain).text).toBe('how many companies do not have revenue');
    expect(tidyQuestion('show three states', domain).text).toBe('show 3 states');
    // "which one" stays words
    expect(tidyQuestion('which one is biggest', domain).text).toBe('which one is biggest');
    // a letter the data itself uses is kept
    expect(tidyQuestion('count y', domain).text).toBe('count y');
  });

  it('drops polite openers', () => {
    expect(tidyQuestion('Hey, can you please tell me which industry has the most companies?', domain).text).toBe('which industry has the most companies?');
    expect(tidyQuestion('I want to know how many companies are in retail', domain).text).toBe('how many companies are in retail');
    expect(tidyQuestion('could you show me revenue by state', domain).text).toBe('revenue by state');
  });

  it('knows close words from far ones', () => {
    expect(closeWords('indstry', 'industry')).toBe(true);
    expect(closeWords('sales', 'tales')).toBe(false);
    expect(closeWords('cat', 'car')).toBe(false);
  });

  it('still puts right common typos that a training corpus repeats', () => {
    expect(tidyQuestion('whats teh total sales').text).toBe('what is the total sales');
    expect(tidyQuestion('recieve and seperate').text).toBe('receive and separate');
    expect(tidyQuestion('sales adn profit').text).toBe('sales and profit');
  });
});

