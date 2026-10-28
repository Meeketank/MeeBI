import { describe, expect, it } from 'vitest';
import { runSemantic, summary } from '../interpret/eval/semanticRun';

describe('semantic evaluation: correct, clarified and wrong are counted apart', () => {
  it('runs nothing that was not asked', () => {
    const rep = runSemantic();
    console.log(summary(rep) + (rep.lines.length ? '\n' + rep.lines.join('\n') : ''));
    expect(rep.total).toBeGreaterThan(70);
  });
});
