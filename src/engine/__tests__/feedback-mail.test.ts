import { describe, it, expect } from 'vitest';
import { feedbackMailto, FEEDBACK_EMAIL } from '../../ui/shell/Feedback';

describe('Give feedback email draft', () => {
  it('addresses the developer with the subject as typed and "Dear Developer," before the message', () => {
    const url = feedbackMailto('Pivot & totals?', 'Totals are off\nin row 3');
    expect(url.startsWith(`mailto:${FEEDBACK_EMAIL}?`)).toBe(true);
    const q = new URLSearchParams(url.split('?')[1]);
    expect(q.get('subject')).toBe('Pivot & totals?');
    expect(q.get('body')).toBe('Dear Developer,\n\nTotals are off\nin row 3\n');
    expect(url).not.toContain('+');
  });
});
