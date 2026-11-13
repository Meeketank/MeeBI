// Shared by the department add-ons (one file per department, each its own chunk of the build).
// Inputs start blank; `example: true` fills a worked example for tests and demos.

import type { CellStyle } from '../../types';
import { Builder, A, HEAD } from '../builder';

interface Example { example?: boolean }
export interface HeadcountOptions extends Example { opening?: number; start?: number }
export type PayrollOptions = Example;
export interface SalesPipelineOptions extends Example { quota?: number }
export type CommissionOptions = Example;
export type MarketingRoiOptions = Example;
export interface SaasMetricsOptions extends Example { mrr?: number; customers?: number; start?: number }
export interface InventoryPlanningOptions extends Example { serviceLevel?: number }
export type VendorScorecardOptions = Example;
export interface ProjectTrackerOptions extends Example { statusDate?: number }

export const BAD: CellStyle = { fc: '#b91c1c', b: true };
export const GOOD: CellStyle = { fc: '#15803d', b: true };
export const range = (r1: number, r2: number) => (c: number) => `${A(r1, c, true)}:${A(r2, c, true)}`;
export const head = (b: Builder, r: number, labels: string[], left: number[] = [0]) => labels.forEach((h, c) => b.put(r, c, h, { ...HEAD, ha: left.includes(c) ? 'left' : 'right', wrap: true }));
export const results = (b: Builder, r0: number, rows: [string, string, string, CellStyle?][], col = 1) => rows.forEach(([l, f, nf, sty], i) => { b.put(r0 + i, col - 1, l); b.put(r0 + i, col, f, { nf, ...(sty ?? {}) }); });
