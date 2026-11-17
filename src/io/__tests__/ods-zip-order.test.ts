// An .ods file opens in LibreOffice only with the mimetype entry first and uncompressed.
import { it, expect } from 'vitest';
import { exportOdsAsync } from '../ods';
import { createWorkbook, createSheet } from '../../engine/workbook';
it('mimetype first and stored', async () => {
  const wb = { ...createWorkbook('x'), sheets: [createSheet('S', [['a', 1], ['b', 2]])] };
  const z = await exportOdsAsync(wb as never, { valueOf: () => null }, undefined, async () => {});
  const name = new TextDecoder().decode(z.subarray(30, 38));
  expect(name).toBe('mimetype');
  expect(z[8]).toBe(0); // stored
  expect(new TextDecoder().decode(z.subarray(38, 38 + 46))).toContain('opendocument');
});
