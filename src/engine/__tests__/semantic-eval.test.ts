import { describe, expect, it } from 'vitest';
import { runSemantic, summary } from '../interpret/eval/semanticRun';
import { SEMANTIC_HELD_OUT } from '../interpret/eval/semanticHeldOut';

// Correct, clarified and wrong are counted apart: a question back costs the person a click, a wrong
// answer costs their trust. The bar is no wrong execution at all, and few needless questions.
describe('semantic evaluation: correct, clarified and wrong are counted apart', () => {
  it('development set: runs nothing that was not asked', () => {
    const rep = runSemantic();
    console.log(summary(rep) + (rep.lines.length ? '\n' + rep.lines.join('\n') : ''));
    expect(rep.total).toBeGreaterThan(80);
    expect(rep.wrong).toBe(0);
    expect(rep.clarified / rep.total).toBeLessThan(0.05);
  });
  it('held-out set (support tickets): runs nothing that was not asked', () => {
    const rep = runSemantic(SEMANTIC_HELD_OUT);
    console.log(summary(rep) + (rep.lines.length ? '\n' + rep.lines.join('\n') : ''));
    expect(rep.total).toBeGreaterThan(40);
    expect(rep.wrong).toBe(0);
    expect(rep.clarified / rep.total).toBeLessThan(0.1);
  });
});
