import { describe, expect, it } from 'vitest';
import { openSemantic } from '../interpret/eval/semanticData';
import { suggestTable, checkKey, checkRelationships } from '../definitions/infer';
import { definitionsOf } from '../definitions';
import { useStore } from '../../store/store';

describe('suggested definitions and checks', () => {
  it('suggests a snapshot grain and a level, without saving anything', () => {
    const model = openSemantic('billing');
    const s = suggestTable(model, 'Billing')!;
    expect(s.definition.key).toEqual(['Account ID', 'Invoice Date']);
    expect(s.definition.columns?.MRR?.aggregation).toBe('last');
    expect(definitionsOf(useStore.getState().wb).tables).toBeUndefined();
  });

  it('checks whether a key is really unique', () => {
    const model = openSemantic('billing');
    expect(checkKey(model, 'Billing', ['Account ID']).ok).toBe(false);
    expect(checkKey(model, 'Billing', ['Account ID', 'Invoice Date']).ok).toBe(true);
    const tickets = openSemantic('tickets');
    expect(checkKey(tickets, 'Tickets', ['Ticket ID']).note).toMatch(/different on every row/);
  });

  it('reports unmatched keys and double counting on relationships', () => {
    const model = openSemantic('pair');
    const wb = model.wb;
    const [a, b] = wb.tables;
    const withRel = { ...wb, relationships: [{ id: 'r1', fromTable: a.id, fromColumn: 'Region', toTable: b.id, toColumn: 'Region', active: true }] };
    useStore.getState().openWorkbook(withRel);
    const [r] = checkRelationships(useStore.getState().model);
    expect(r.cardinality).toBe('many to many');
    expect(r.notes.join(' ')).toMatch(/counted more than once/);
  });
});
