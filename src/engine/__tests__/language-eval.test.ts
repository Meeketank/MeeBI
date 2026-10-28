import { describe, expect, it } from 'vitest';
import { CASES } from '../interpret/eval/cases';
import { openDataset, type DatasetName } from '../interpret/eval/datasets';
import { scoreCase } from '../interpret/eval/score';
import { interpret } from '../interpret';

describe('shared language evaluation: questions, charts and edits on four datasets', () => {
  it('reads every case the way a careful analyst would', () => {
    const fails: string[] = [];
    const byData = new Map<DatasetName, typeof CASES>();
    for (const c of CASES) byData.set(c.data, [...(byData.get(c.data) ?? []), c]);
    for (const [data, cases] of byData) {
      const model = openDataset(data);
      for (const c of cases) {
        const why = scoreCase(c, interpret(c.say, model));
        if (why) fails.push(`[${data}] "${c.say}": ${why}`);
      }
    }
    if (fails.length) console.log(`${fails.length} of ${CASES.length} failed:\n` + fails.join('\n'));
    expect(fails).toEqual([]);
  });
});

import { HELD_OUT } from '../interpret/eval/heldout';
describe('held-out wording and an unseen dataset', () => {
  it('reports how much carries over', () => {
    const fails: string[] = [];
    for (const c of HELD_OUT) {
      const why = scoreCase(c, interpret(c.say, openDataset(c.data)));
      if (why) fails.push(`[${c.data}] "${c.say}": ${why}`);
    }
    console.log(`held-out: ${HELD_OUT.length - fails.length} of ${HELD_OUT.length} right${fails.length ? '\n' + fails.join('\n') : ''}`);
    expect(fails).toEqual([]);
  });
});

/** The same request said carelessly: politeness, capitals, one typo, a question mark. */
function variants(say: string): string[] {
  const words = say.split(' ');
  const longest = words.reduce((a, w, i) => (/^[a-z]{6,}$/.test(w) && w.length > (words[a]?.length ?? 0) ? i : a), -1);
  const typo = longest >= 0 ? words.map((w, i) => (i === longest ? w.slice(0, 2) + w[3] + w[2] + w.slice(4) : w)).join(' ') : say;
  return [`hey can you please ${say}`, say.toUpperCase(), typo, `${say}?`];
}
describe('careless wording of the same requests', () => {
  it('gives the same reading', () => {
    const fails: string[] = [];
    let total = 0;
    for (const c of [...CASES, ...HELD_OUT]) {
      if (c.expect.intent !== 'question' && c.expect.intent !== 'chart') continue;
      const model = openDataset(c.data);
      for (const v of variants(c.say)) {
        total++;
        const why = scoreCase(c, interpret(v, model));
        if (why) fails.push(`[${c.data}] "${v}": ${why}`);
      }
    }
    console.log(`variants: ${total - fails.length} of ${total} right${fails.length ? '\n' + fails.join('\n') : ''}`);
    expect(fails.length / total).toBeLessThan(0.03);
  });
});
