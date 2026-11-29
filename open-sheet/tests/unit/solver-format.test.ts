/**
 * Unit tests for the Solver's number formatting (src/solver/format.ts).
 *
 * formatSolverNumber is the only pure function that used to live in
 * app.ts; it was moved to its own module so it can be tested without
 * pulling in Univer or the DOM.
 */
import { describe, expect, it } from 'vitest';
import { formatSolverNumber } from '../../src/solver/format';

describe('formatSolverNumber', () => {
    it('returns an em dash for a missing objective', () => {
        expect(formatSolverNumber(null)).toBe('—');
    });

    it('returns an em dash for non-finite values', () => {
        expect(formatSolverNumber(Number.NaN)).toBe('—');
        expect(formatSolverNumber(Infinity)).toBe('—');
        expect(formatSolverNumber(-Infinity)).toBe('—');
    });

    it('returns 0 as "0", not in exponential form', () => {
        // Zero is excluded from the exponential branch on purpose:
        // |0| < 1e-4 would otherwise format it as "0.000e+0".
        expect(formatSolverNumber(0)).toBe('0');
        expect(formatSolverNumber(-0)).toBe('0');
    });

    it('prints ordinary values plainly, rounded to 4 decimals', () => {
        expect(formatSolverNumber(2.5)).toBe('2.5');
        expect(formatSolverNumber(3.6604777)).toBe('3.6605');
        expect(formatSolverNumber(1.23456)).toBe('1.2346');
        expect(formatSolverNumber(-0.5)).toBe('-0.5');
    });

    it('uses exponential notation at or above one million', () => {
        expect(formatSolverNumber(1000000)).toBe('1.000e+6');
        expect(formatSolverNumber(1234567.891)).toBe('1.235e+6');
        expect(formatSolverNumber(-1500000)).toBe('-1.500e+6');
    });

    it('does not use exponential notation just below one million', () => {
        expect(formatSolverNumber(999999)).toBe('999999');
        // Already exactly 4 decimals, so rounding leaves it unchanged.
        expect(formatSolverNumber(999999.9999)).toBe('999999.9999');
    });

    it('uses exponential notation below 0.0001', () => {
        expect(formatSolverNumber(0.00009)).toBe('9.000e-5');
        expect(formatSolverNumber(-0.00005)).toBe('-5.000e-5');
        expect(formatSolverNumber(0.0000001)).toBe('1.000e-7');
    });

    it('does not use exponential notation at exactly 0.0001', () => {
        // The boundary is strict (< 1e-4), so 1e-4 itself prints plainly.
        expect(formatSolverNumber(0.0001)).toBe('0.0001');
        expect(formatSolverNumber(-0.0001)).toBe('-0.0001');
    });

    it('rounds to the 4th decimal (on the binary value, not the decimal one)', () => {
        // Math.round works on the stored binary double, so an input that
        // looks exactly half-way in decimal (e.g. 0.00015) may round either
        // way depending on its binary representation — the formatter does
        // not promise decimal half-up, only 4-decimal rounding.
        expect(formatSolverNumber(1.23455)).toBe('1.2346');
        expect(formatSolverNumber(1.23454)).toBe('1.2345');
    });

    it('keeps integers as plain integers', () => {
        expect(formatSolverNumber(42)).toBe('42');
        expect(formatSolverNumber(-7)).toBe('-7');
    });
});
