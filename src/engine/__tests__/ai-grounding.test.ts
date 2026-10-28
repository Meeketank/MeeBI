import {describe,it,expect} from 'vitest';
import {reviewGroundedAnswer} from '../ai/grounding';
describe('Model answer grounding',()=>{
 it('accepts numbers present in verified results',()=>{
  const v=reviewGroundedAnswer('Revenue was 1,200.50 across regions.', ['Totals: 1200.50']);
  expect(v.accepted).toBe(true);
 });
 it('rejects unsupported amounts',()=>{
  const v=reviewGroundedAnswer('Revenue reached 9000.', ['Totals: 1200']);
  expect(v.accepted).toBe(false);
 });
 it('blocks false mutation completion claims',()=>{
  const v=reviewGroundedAnswer('I deleted your duplicate records.', ['Found 12 duplicates']);
  expect(v.accepted).toBe(false);
 });
 it('does not accept made-up evidence without tool output',()=>{
  expect(reviewGroundedAnswer('The data shows growth.',[]).accepted).toBe(false);
 });
});
