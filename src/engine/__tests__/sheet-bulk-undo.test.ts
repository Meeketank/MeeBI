import { describe, it, expect } from 'vitest';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';

// Deleting or hiding several picked sheets is one undo step.
describe('undoGroup for several sheets', () => {
  const fresh = () => {
    const s = useStore.getState();
    s.openWorkbook(createWorkbook('Bulk'));
    s.addSheet(); s.addSheet(); s.addSheet();
    useStore.setState({ undoStack: [], redoStack: [] });
    return useStore.getState().wb.sheets.map(x => x.id);
  };

  it('deletes three sheets and brings them all back with one undo', () => {
    const ids = fresh();
    const s = useStore.getState();
    s.undoGroup('Delete sheets', () => ids.slice(1).forEach(id => useStore.getState().deleteSheet(id)));
    expect(useStore.getState().wb.sheets.map(x => x.id)).toEqual([ids[0]]);
    expect(useStore.getState().undoStack).toHaveLength(1);
    expect(useStore.getState().undoStack[0].label).toBe('Delete sheets');
    useStore.getState().undo();
    expect(useStore.getState().wb.sheets.map(x => x.id)).toEqual(ids);
    useStore.getState().redo();
    expect(useStore.getState().wb.sheets.map(x => x.id)).toEqual([ids[0]]);
  });

  it('keeps earlier undo steps apart from the group', () => {
    const ids = fresh();
    useStore.getState().renameSheet(ids[0], 'First');
    useStore.getState().undoGroup('Hide sheets', () => [ids[1], ids[2]].forEach(id => useStore.getState().hideSheet(id, true)));
    expect(useStore.getState().undoStack.map(u => u.label)).toEqual(['Rename sheet', 'Hide sheets']);
    useStore.getState().undo();
    expect(useStore.getState().wb.sheets.every(x => !x.hidden)).toBe(true);
    expect(useStore.getState().wb.sheets[0].name).toBe('First');
  });

  it('never deletes the last sheet', () => {
    const ids = fresh();
    useStore.getState().undoGroup('Delete sheets', () => ids.forEach(id => useStore.getState().deleteSheet(id)));
    expect(useStore.getState().wb.sheets).toHaveLength(1);
  });
});
