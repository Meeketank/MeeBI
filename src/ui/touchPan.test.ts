import { describe, expect, it } from 'vitest';
import { flingDistance, flingVelocity, lockAxis, MAX_FLING_SPEED } from './touchPan';

describe('finger scrolling on the sheet', () => {
  it('holds a mostly straight swipe to one direction', () => {
    expect(lockAxis(4, 40)).toBe('y');
    expect(lockAxis(-12, -60)).toBe('y');
    expect(lockAxis(50, 6)).toBe('x');
    expect(lockAxis(30, 28)).toBe('xy');
  });

  it('caps a hard flick so one swipe never flies across the sheet', () => {
    const samples = [{ t: 0, x: 0, y: 0 }, { t: 20, x: 0, y: -300 }];
    const { vx, vy } = flingVelocity(samples, 25);
    expect(vx).toBe(0);
    expect(vy).toBe(-MAX_FLING_SPEED);
    // a capped glide goes well under one screen of a phone
    expect(Math.abs(flingDistance(vy))).toBeLessThan(800);
  });

  it('leaves no glide when the finger stopped before lifting', () => {
    const samples = [{ t: 0, x: 0, y: 0 }, { t: 30, x: 0, y: -60 }];
    expect(flingVelocity(samples, 200)).toEqual({ vx: 0, vy: 0 });
  });

  it('a gentle flick glides a short way', () => {
    const samples = [{ t: 0, x: 0, y: 0 }, { t: 50, x: 0, y: -25 }, { t: 100, x: 0, y: -50 }];
    const { vy } = flingVelocity(samples, 105);
    expect(vy).toBeCloseTo(-0.5);
    expect(Math.abs(flingDistance(vy))).toBeLessThan(200);
  });
});
