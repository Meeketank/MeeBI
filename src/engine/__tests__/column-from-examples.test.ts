import { describe, it, expect } from 'vitest';
import { applyStep, describeQueryStep, type Frame, type QueryStep } from '../pipeline';
import { learn } from '../flashfill';
import { queryToM, mName } from '../powerQueryM';
import { runMSync } from '../mEval';
import { valueToFrame, type MHost } from '../mValues';

const people: Frame = { headers: ['Name', 'Email'], rows: [['ada lovelace', 'ada@x.org'], ['Alan Turing', 'alan@y.com'], ['grace brewster hopper', 'grace@z.net'], [null, null]] };

describe('Column from examples (Power Query)', () => {
  const pieces = learn([{ sources: ['ada lovelace'], output: 'Lovelace, A.' }, { sources: ['Alan Turing'], output: 'Turing, A.' }])!;
  const step: QueryStep = { kind: 'fromExamples', name: 'Short name', columns: ['Name'], pieces, examples: [{ sources: ['ada lovelace'], output: 'Lovelace, A.' }] };

  it('learns a pattern from typed outputs and fills every row', () => {
    expect(pieces).toBeTruthy();
    const out = applyStep(people, step);
    expect(out.headers).toEqual(['Name', 'Email', 'Short name']);
    expect(out.rows.map(r => r[2])).toEqual(['Lovelace, A.', 'Turing, A.', expect.stringMatching(/^(Hopper|Brewster), G\.$/), null]);
    expect(describeQueryStep(step)).toMatch(/from examples/);
  });

  it('writes M that Power Query (and MeeBI) can run to the same column', () => {
    const m = queryToM({ id: 'q', name: 'People', source: { kind: 'table', table: 'People' }, steps: [step] }, { tableRef: n => mName(n) });
    expect(m.expression).toMatch(/Table\.AddColumn/);
    const host: MHost = { dateOrder: 'dmy', tableNames: () => ['People'], table: n => (n === 'People' ? people : null) };
    const f = valueToFrame(runMSync(m.expression, host));
    expect(f.rows.slice(0, 3).map(r => r[2])).toEqual(applyStep(people, step).rows.slice(0, 3).map(r => r[2]));
  });
});
