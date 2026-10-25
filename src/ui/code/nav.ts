// Opening the Code studio from anywhere (the search box, the Data view, the
// ribbon) with a prompt to write code for, or code to show.

import { useCallback } from 'react';
import { create } from 'zustand';
import { useStore } from '../../store/store';
import type { CodeLang } from '../../engine/code/common';
import type { Generated } from '../../engine/code/generate';
import type { RunResult } from './runCode';

export interface CodeRequest { prompt?: string; lang?: CodeLang; code?: string; scriptId?: string }

export const useCodeNav = create<{ pending: CodeRequest | null }>(() => ({ pending: null }));

/** Go to the Code studio; with a prompt it writes the code straight away. */
export function openCodeStudio(req: CodeRequest = {}) {
  useCodeNav.setState({ pending: { ...req } });
  useStore.getState().setView('code');
}

// What is being worked on in the Code studio: kept here rather than in the page itself,
// so going to another page and coming back finds the prompt, code and answers as they were.

export type CodePanel = 'answer' | 'result' | 'english' | 'improve';
export interface CodeDraft {
  lang: CodeLang;
  codes: Record<CodeLang, string>;
  prompt: string;
  madeFrom: Partial<Record<CodeLang, string>>;
  answers: Partial<Record<CodeLang, Generated>>;
  results: Partial<Record<CodeLang, RunResult>>;
  panel: CodePanel;
  scriptId: string | null;
  name: string;
}

export const emptyDraft = (): CodeDraft => ({
  lang: 'dax', codes: { dax: '', m: '', sql: '', python: '' }, prompt: '', madeFrom: {}, answers: {}, results: {}, panel: 'answer', scriptId: null, name: 'New script',
});

export const useCodeDraft = create<CodeDraft>(() => emptyDraft());

/** Like useState, but the value lives in the Code studio draft. */
export function useDraft<K extends keyof CodeDraft>(key: K): [CodeDraft[K], (v: CodeDraft[K] | ((prev: CodeDraft[K]) => CodeDraft[K])) => void] {
  const value = useCodeDraft(s => s[key]);
  const set = useCallback((v: CodeDraft[K] | ((prev: CodeDraft[K]) => CodeDraft[K])) => {
    useCodeDraft.setState(s => ({ [key]: typeof v === 'function' ? (v as (p: CodeDraft[K]) => CodeDraft[K])(s[key]) : v } as Partial<CodeDraft>));
  }, [key]);
  return [value, set];
}
