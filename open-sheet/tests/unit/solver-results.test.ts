/**
 * Unit tests for the "already optimal" decision (src/solver/results.ts).
 * Pure helper — no Univer, no DOM.
 */
import { describe, expect, it } from 'vitest';
import { isEssentiallyOptimal } from '../../src/solver/results';

describe('isEssentiallyOptimal — Max', () => {
    it('a clear improvement is not already optimal', () => {
        expect(isEssentiallyOptimal('max', 1.0, 1.5)).toBe(false);
        expect(isEssentiallyOptimal('max', 0, 0.5)).toBe(false);
    });
    it('a barely improved objective is already optimal', () => {
        // Jeff's case: Sharpe 3.6605, unchanged after the solve.
        expect(isEssentiallyOptimal('max', 3.6605, 3.6605)).toBe(true);
        // 0.0003 on 3.6605 is ~0.008% — well under the 0.1% limit.
        expect(isEssentiallyOptimal('max', 3.6605, 3.6608)).toBe(true);
        // 0.5 on 1000 is 0.05% — under the limit.
        expect(isEssentiallyOptimal('max', 1000, 1000.5)).toBe(true);
    });
    it('exactly 0.1% improvement is not negligible', () => {
        // 1 on 1000 is exactly 0.1%: the limit is a strict less-than.
        expect(isEssentiallyOptimal('max', 1000, 1001)).toBe(false);
    });
    it('a starting objective of 0 uses the absolute floor', () => {
        expect(isEssentiallyOptimal('max', 0, 0)).toBe(true);
        expect(isEssentiallyOptimal('max', 0, 1e-10)).toBe(true);
        expect(isEssentiallyOptimal('max', 0, 0.5)).toBe(false);
    });
});

describe('isEssentiallyOptimal — Min', () => {
    it('a clear improvement is not already optimal', () => {
        expect(isEssentiallyOptimal('min', 1.0, 0.5)).toBe(false);
        expect(isEssentiallyOptimal('min', 0, -0.5)).toBe(false);
    });
    it('a barely improved objective is already optimal', () => {
        expect(isEssentiallyOptimal('min', 0.5, 0.5)).toBe(true);
        // 0.0001 on 0.5 is 0.02% — under the limit.
        expect(isEssentiallyOptimal('min', 0.5, 0.4999)).toBe(true);
    });
    it('exactly 0.1% improvement is not negligible', () => {
        // 1 on 1000 is exactly 0.1%: the limit is a strict less-than.
        expect(isEssentiallyOptimal('min', 1000, 999)).toBe(false);
    });
    it('a negative objective improves toward more negative', () => {
        // -100 -> -100.125 improves by 0.125 on a 100 reference:
        // 0.125% — above the 0.1% limit, so not negligible. (0.125 is
        // exactly representable, so this is not a floating-point
        // near-boundary like -100.1 would be.)
        expect(isEssentiallyOptimal('min', -100, -100.125)).toBe(false);
        // -100 -> -100.05 improves by 0.05: 0.05% — under the limit.
        expect(isEssentiallyOptimal('min', -100, -100.05)).toBe(true);
    });
    it('a starting objective of 0 uses the absolute floor', () => {
        expect(isEssentiallyOptimal('min', 0, 0)).toBe(true);
        expect(isEssentiallyOptimal('min', 0, -1e-10)).toBe(true);
        expect(isEssentiallyOptimal('min', 0, -0.5)).toBe(false);
    });
});

describe('isEssentiallyOptimal — Max with a negative objective', () => {
    it('judges improvement against the magnitude, not the sign', () => {
        // -100 -> -99.875 improves by 0.125 on a 100 reference:
        // 0.125% — above the 0.1% limit, so not negligible. (0.125 is
        // exactly representable, so this is not a floating-point
        // near-boundary like -99.9 would be.)
        expect(isEssentiallyOptimal('max', -100, -99.875)).toBe(false);
        // -100 -> -99.95 improves by 0.05: 0.05% — under the limit.
        expect(isEssentiallyOptimal('max', -100, -99.95)).toBe(true);
    });
});

describe('isEssentiallyOptimal — Value Of', () => {
    it('closing most of the distance to the target is not already optimal', () => {
        expect(isEssentiallyOptimal('value', 8, 9.9, 10)).toBe(false);
    });
    it('barely closing the distance is already optimal', () => {
        // 0.0000005 of a 0.01 starting distance is 0.005%.
        expect(isEssentiallyOptimal('value', 9.99, 9.9900005, 10)).toBe(true);
    });
    it('starting at the target is already optimal', () => {
        expect(isEssentiallyOptimal('value', 10, 10, 10)).toBe(true);
        expect(isEssentiallyOptimal('value', 10, 10.0000000001, 10)).toBe(true);
    });
    it('needs a target to judge', () => {
        expect(isEssentiallyOptimal('value', 8, 9.9, null)).toBe(false);
    });
    it('needs a finite target to judge', () => {
        expect(isEssentiallyOptimal('value', 8, 9.9, Number.NaN)).toBe(false);
        expect(isEssentiallyOptimal('value', 8, 9.9, Number.POSITIVE_INFINITY)).toBe(false);
        expect(isEssentiallyOptimal('value', 8, 9.9, Number.NEGATIVE_INFINITY)).toBe(false);
    });
    it('exactly 0.1% of the starting distance closed is not negligible', () => {
        // Starting distance 2 (8 -> target 10); closing 0.002 of it
        // (after 8.002, distance 1.998) is exactly 0.1%: strict <.
        expect(isEssentiallyOptimal('value', 8, 8.002, 10)).toBe(false);
        // Closing 0.001 (after 8.001) is 0.05% — under the limit.
        expect(isEssentiallyOptimal('value', 8, 8.001, 10)).toBe(true);
    });
    it('a starting distance of 0 uses the absolute floor', () => {
        expect(isEssentiallyOptimal('value', 0, 1e-10, 0)).toBe(true);
        expect(isEssentiallyOptimal('value', 0, 0.5, 0)).toBe(false);
    });
    it('defaults to no target when the argument is omitted', () => {
        // The 3-argument call leaves target at its null default, so a
        // Value Of solve with no target cannot be judged optimal.
        expect(isEssentiallyOptimal('value', 8, 9.9)).toBe(false);
    });
});

describe('isEssentiallyOptimal — the target is ignored for Max and Min', () => {
    it('a target changes nothing for max/min', () => {
        expect(isEssentiallyOptimal('max', 1.0, 1.5, 999)).toBe(false);
        expect(isEssentiallyOptimal('max', 1000, 1000.5, 0)).toBe(true);
        expect(isEssentiallyOptimal('min', 1.0, 0.5, null)).toBe(false);
        expect(isEssentiallyOptimal('min', 1000, 999.5, 0)).toBe(true);
    });
});

describe('isEssentiallyOptimal — non-finite improvements', () => {
    it('an improvement that overflows double precision is never negligible', () => {
        // after - before overflows to Infinity, so the improvement is
        // non-finite and the function refuses to call it optimal.
        expect(isEssentiallyOptimal('max', -1e308, 1e308)).toBe(false);
        expect(isEssentiallyOptimal('min', 1e308, -1e308)).toBe(false);
    });
});

describe('isEssentiallyOptimal — a tiny wrong-way move', () => {
    it('counts as already optimal: the absolute floor treats it as no move at all', () => {
        // Max drifting down by 1e-10, Min drifting up by 1e-10, and
        // Value Of drifting 1e-10 further from the target: each move
        // is within the 1e-9 floor, so each counts as no move — the
        // floor is checked before direction (see the header comment).
        expect(isEssentiallyOptimal('max', 1.0, 0.9999999999)).toBe(true);
        expect(isEssentiallyOptimal('min', 1.0, 1.0000000001)).toBe(true);
        expect(isEssentiallyOptimal('value', 9.99, 9.9899999999, 10)).toBe(true);
        // But a wrong-way move past the floor is still not optimal.
        expect(isEssentiallyOptimal('max', 1.0, 0.999)).toBe(false);
        expect(isEssentiallyOptimal('min', 1.0, 1.001)).toBe(false);
    });
});

describe('isEssentiallyOptimal — the zero-reference branch', () => {
    it('a real improvement from a zero start is not negligible', () => {
        // Max/Min from 0: reference is 0, so the branch returns
        // improvement <= floor — 0.001 is a real improvement.
        expect(isEssentiallyOptimal('max', 0, 0.001)).toBe(false);
        expect(isEssentiallyOptimal('min', 0, -0.001)).toBe(false);
        // (The Value Of half of this branch is unreachable: starting
        // at the target returns at the floor or the wrong-way check
        // first — see the comment in results.ts.)
    });
});

describe('isEssentiallyOptimal — the objective moving the wrong way', () => {
    it('is not already optimal when the start was infeasible', () => {
        // Minimizing x^2+y^2 from (0, 0) under x+y>=1 moves the objective
        // 0 -> 0.5: the start violated the constraint, so the solver had
        // to trade objective for feasibility. The harness caught this:
        // an early version returned true here and showed the note after
        // a genuine improvement.
        expect(isEssentiallyOptimal('min', 0, 0.5)).toBe(false);
    });
    it('is not already optimal when the objective gets worse', () => {
        expect(isEssentiallyOptimal('max', 1.0, 0.9)).toBe(false);
        // Value Of: the distance to the target did not close (2 -> 2)
        // even though the values moved a long way (8 -> 12).
        expect(isEssentiallyOptimal('value', 8, 12, 10)).toBe(false);
    });
});

describe('isEssentiallyOptimal — missing or non-finite values', () => {
    it('never shows the note without both objectives', () => {
        expect(isEssentiallyOptimal('max', null, 1)).toBe(false);
        expect(isEssentiallyOptimal('max', 1, null)).toBe(false);
        expect(isEssentiallyOptimal('max', null, null)).toBe(false);
        expect(isEssentiallyOptimal('max', Number.NaN, 1)).toBe(false);
        expect(isEssentiallyOptimal('max', 1, Number.NaN)).toBe(false);
        expect(isEssentiallyOptimal('max', 1, Number.POSITIVE_INFINITY)).toBe(false);
        expect(isEssentiallyOptimal('max', Number.NEGATIVE_INFINITY, 1)).toBe(false);
        expect(isEssentiallyOptimal('max', Number.POSITIVE_INFINITY, 1)).toBe(false);
    });
});
