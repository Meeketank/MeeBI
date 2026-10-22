// Opening the Code studio from anywhere (the search box, the Data view, the
// ribbon) with a prompt to write code for, or code to show.

import { create } from 'zustand';
import { useStore } from '../../store/store';
import type { CodeLang } from '../../engine/code/common';

export interface CodeRequest { prompt?: string; lang?: CodeLang; code?: string; scriptId?: string }

export const useCodeNav = create<{ pending: CodeRequest | null }>(() => ({ pending: null }));

/** Go to the Code studio; with a prompt it writes the code straight away. */
export function openCodeStudio(req: CodeRequest = {}) {
  useCodeNav.setState({ pending: { ...req } });
  useStore.getState().setView('code');
}
