import { describe, it, expect } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { plainSuperlatives } from '../assistant/read';
import { converse } from '../assistant';

describe('AI Natural Language Understanding and Typo Tolerance', () => {
  it('normalizes typos and natural phrases like "with regaring to" and "visual analysis of"', () => {
    const raw = 'give me a visual analysis of people with regaring to age';
    const norm = plainSuperlatives(raw, ['Name', 'Age', 'Gender']);
    expect(norm).toContain('visualize people');
    expect(norm).toContain('by age');
  });

  it('normalizes "compare male and female with age" to compare on age', () => {
    const raw = 'compare male and female with age';
    const norm = plainSuperlatives(raw, ['Name', 'Age', 'Gender']);
    expect(norm).toContain('compare male and female on age');
  });

  it('correctly plans and answers demographic and comparison queries', () => {
    const rows = [
      ['Name', 'Gender', 'Age', 'Department', 'Salary'],
      ['Alice', 'Female', 28, 'Engineering', 95000],
      ['Bob', 'Male', 34, 'Engineering', 98000],
      ['Charlie', 'Male', 42, 'Sales', 85000],
      ['Diana', 'Female', 31, 'Sales', 92000],
      ['Evan', 'Male', 29, 'Engineering', 88000],
    ];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), 'Employees');
    useStore.getState().openWorkbook(mergeImport(createWorkbook('EmpWB'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
    const model = useStore.getState().model;

    // Test 1: "give me a visual analysis of people with regaring to age"
    const r1 = converse('give me a visual analysis of people with regaring to age', model);
    expect(r1).not.toBeNull();
    expect(r1!.visual).toBeDefined();

    // Test 2: "compare male and female with age"
    const r2 = converse('compare male and female with age', model);
    expect(r2).not.toBeNull();
    expect(r2!.text.toLowerCase()).toMatch(/male|female/);
    expect(r2!.visual).toBeDefined();
    expect(r2!.visual?.type).toBe('column');
  });

  it('parses arbitrary large column letters and cell addresses like AAAAA21233', async () => {
    const { parseA1, parseRange, colToLetters, lettersToCol } = await import('../address');
    const parsed = parseA1('AAAAA21233');
    expect(parsed).not.toBeNull();
    expect(parsed!.r).toBe(21232);
    expect(lettersToCol('AAAAA')).toBe(475254);
    expect(colToLetters(475254)).toBe('AAAAA');
    expect(parsed!.c).toBe(475254);

    const rg = parseRange('AAAAA21233');
    expect(rg).not.toBeNull();
    expect(rg!.r1).toBe(21232);
    expect(rg!.c1).toBe(475254);
  });
});
