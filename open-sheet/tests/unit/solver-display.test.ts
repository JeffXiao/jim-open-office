/**
 * Display write-back throttle (src/solver/display.ts): the pure
 * decision of when a fast solve may write its current best point
 * into the changing cells for display. The write itself is cosmetic
 * (Jeff, Dec 19, 2026 — the numbers used to change while running);
 * these tests pin the rate bound that keeps it from destroying the
 * fast path's speedup, since every sheet write triggers a
 * whole-workbook recalculation.
 */
import { describe, expect, it } from 'vitest';
import { sameDisplayPoint, shouldWriteDisplay } from '../../src/solver/display';

const INTERVAL = 2500;

describe('sameDisplayPoint', () => {
    it('identical points are the same', () => {
        expect(sameDisplayPoint([0.1, 0.2], [0.1, 0.2])).toBe(true);
        expect(sameDisplayPoint([], [])).toBe(true);
    });

    it('any element change is movement, however small', () => {
        expect(sameDisplayPoint([0.1, 0.2], [0.1, 0.2000000001])).toBe(false);
        expect(sameDisplayPoint([0], [1e-12])).toBe(false);
    });

    it('different lengths are never the same', () => {
        expect(sameDisplayPoint([0.1], [0.1, 0.2])).toBe(false);
        expect(sameDisplayPoint([0.1, 0.2], [0.1])).toBe(false);
    });
});

describe('shouldWriteDisplay', () => {
    const base = {
        lastWriteAt: 1000,
        lastWritten: [0.05, 0.05],
        next: [0.06, 0.04],
        intervalMs: INTERVAL,
    };

    it('writes when the interval elapsed and the best point moved', () => {
        expect(shouldWriteDisplay({ ...base, now: 1000 + INTERVAL })).toBe(true);
        expect(shouldWriteDisplay({ ...base, now: 1000 + INTERVAL + 5000 })).toBe(true);
    });

    it('does not write before the interval elapses', () => {
        // A fast solve that finishes inside the first interval never
        // display-writes at all: Keep/restore is the only write.
        expect(shouldWriteDisplay({ ...base, now: 1000 })).toBe(false);
        expect(shouldWriteDisplay({ ...base, now: 1000 + INTERVAL - 1 })).toBe(false);
    });

    it('does not rewrite an unchanged best point', () => {
        // Rewriting identical values would trigger a pointless
        // whole-workbook recalculation for zero visible change.
        expect(
            shouldWriteDisplay({ ...base, now: 1000 + INTERVAL, next: [0.05, 0.05] }),
        ).toBe(false);
    });

    it('does not write when there is no point to show', () => {
        expect(shouldWriteDisplay({ ...base, now: 1000 + INTERVAL, next: [] })).toBe(false);
    });

    it('a moved point of a different length still writes', () => {
        // Defensive: the changing range is fixed for a run, so this
        // cannot happen in the app, but the seam stays total.
        expect(
            shouldWriteDisplay({ ...base, now: 1000 + INTERVAL, next: [0.05, 0.05, 0.05] }),
        ).toBe(true);
    });
});
