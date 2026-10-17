// "View as role": see reports the way someone in a row-level security role sees them. It is a
// way of looking, not an edit, so it is not saved and has no undo step.

import { create } from 'zustand';
import { useStore } from './store';

export const useViewAs = create<{ role?: string; user?: string }>(() => ({}));

/** Look at the data as a role (and a user, for roles that use USERPRINCIPALNAME), or stop with no role. */
export function setViewAs(role?: string, user?: string) {
  const s = useStore.getState();
  s.model.viewAs = role ? { role, user } : undefined;
  // every cached number was worked out for the old view: start again
  s.engine.generation++;
  useStore.setState({ gen: s.engine.generation });
  useViewAs.setState({ role, user }, true);
}
