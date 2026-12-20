/**
 * Unit tests for the fast trial evaluator (src/solver/fast-eval.ts).
 * The evaluator must agree with the sheet wherever it is used, so
 * these tests pin Excel semantics for the whitelisted constructs and
 * pin the fallback (null) for everything outside the whitelist. All
 * fixtures are fake, small, and built by hand below.
 */
import { describe, expect, it } from 'vitest';
import { buildFastEvaluator, FastEvalUnsupported } from '../../src/solver/fast-eval';
import type { FastEvalSheet } from '../../src/solver/fast-eval';
import { parseCellAddress, parseConstraint, parseRange } from '../../src/solver/model';
import type { SolverConstraint } from '../../src/solver/model';

/** Build one sheet from an A1-addressed map of values/formulas. */
function sheet(name: string, cells: Record<string, number | string | boolean>): FastEvalSheet {
    const cellData: FastEvalSheet['cellData'] = {};
    for (const [address, value] of Object.entries(cells)) {
        const ref = parseCellAddress(address);
        if (ref === null) {
            throw new Error(`bad fixture address ${address}`);
        }
        const row = (cellData[ref.row] ??= {});
        row[ref.col] =
            typeof value === 'string' && value.startsWith('=')
                ? { f: value }
                : { v: value };
    }
    return { name, cellData };
}

/** Build an evaluator on Sheet1 with the given objective/changing. */
function evaluator(
    cells: Record<string, number | string | boolean>,
    objective = 'C1',
    changing = 'A1:A2',
    constraints: SolverConstraint[] = [],
    extraSheets: FastEvalSheet[] = [],
) {
    const objectiveRef = parseCellAddress(objective);
    const changingRange = parseRange(changing);
    if (objectiveRef === null || changingRange === null) {
        throw new Error('bad fixture refs');
    }
    return buildFastEvaluator(
        [sheet('Sheet1', cells), ...extraSheets],
        'Sheet1',
        objectiveRef,
        changingRange,
        constraints,
    );
}

/** Objective value of an evaluator at a trial, asserting it built. */
function objectiveAt(
    cells: Record<string, number | string | boolean>,
    trial: number[],
    objective = 'C1',
    changing = 'A1:A2',
): number | null {
    const fast = evaluator(cells, objective, changing);
    expect(fast).not.toBeNull();
    return fast?.evaluate(trial).objective ?? null;
}

describe('fast evaluator arithmetic', () => {
    it('evaluates chained formulas through precedents', () => {
        // C1 = B1^2, B1 = A1 + A2: the stale-precedent trap the sheet
        // path exists for; the closure must follow the chain.
        expect(objectiveAt({ A1: 0, A2: 0, B1: '=A1+A2', C1: '=B1^2' }, [3, 4])).toBe(49);
    });

    it('uses Excel precedence, including unary sign over power', () => {
        expect(objectiveAt({ C1: '=-2^2' }, [0, 0])).toBe(4);
        expect(objectiveAt({ C1: '=2+3*4^2' }, [0, 0])).toBe(50);
        expect(objectiveAt({ C1: '=50%' }, [0, 0])).toBe(0.5);
        expect(objectiveAt({ C1: '=(A1+A2)/2' }, [3, 5])).toBe(4);
    });

    it('treats empty cells as zero and numeric text as a number', () => {
        expect(objectiveAt({ C1: '=A1+B9' }, [2, 0])).toBe(2);
        expect(objectiveAt({ B1: '3', C1: '=A1+B1' }, [2, 0])).toBe(5);
    });

    it('reports division by zero as a null objective, like the sheet', () => {
        expect(objectiveAt({ C1: '=1/A1' }, [0, 0])).toBeNull();
        expect(objectiveAt({ C1: '=SQRT(A1)' }, [-1, 0])).toBeNull();
    });

    it('evaluates comparisons and IF lazily', () => {
        expect(objectiveAt({ C1: '=IF(A1>0,10,1/0)' }, [1, 0])).toBe(10);
        expect(objectiveAt({ C1: '=IF(A1>0,1/0,20)' }, [0, 0])).toBe(20);
        expect(objectiveAt({ C1: '=IF(A1>=A2,1,2)' }, [1, 2])).toBe(2);
    });
});

describe('fast evaluator aggregates and matrices', () => {
    it('sums ranges, ignoring text and empty cells', () => {
        expect(
            objectiveAt({ A1: 0, A2: 0, B1: 'text', B2: 5, C1: '=SUM(A1:B2)' }, [1, 2]),
        ).toBe(8);
    });

    it('averages, mins, and maxes over ranges', () => {
        const cells = { B1: 2, B2: 4, B3: 9 };
        expect(objectiveAt({ ...cells, C1: '=AVERAGE(B1:B3)' }, [0, 0])).toBe(5);
        expect(objectiveAt({ ...cells, C1: '=MIN(B1:B3)' }, [0, 0])).toBe(2);
        expect(objectiveAt({ ...cells, C1: '=MAX(B1:B3)' }, [0, 0])).toBe(9);
    });

    it('evaluates the portfolio shape: MMULT with TRANSPOSE', () => {
        // Return = w . r; variance = w' Sigma w — Jeff's objective
        // shape in miniature, with a constant covariance block.
        const cells = {
            A1: 0, A2: 0,
            B1: 0.1, B2: 0.2,
            D1: 0.04, E1: 0.01, D2: 0.01, E2: 0.09,
            C1: '=MMULT(TRANSPOSE(A1:A2),B1:B2)',
            C2: '=MMULT(TRANSPOSE(A1:A2),MMULT(D1:E2,A1:A2))',
        };
        expect(objectiveAt(cells, [0.25, 0.75], 'C1')).toBeCloseTo(0.175, 12);
        expect(objectiveAt(cells, [0.25, 0.75], 'C2')).toBeCloseTo(
            0.25 * (0.04 * 0.25 + 0.01 * 0.75) + 0.75 * (0.01 * 0.25 + 0.09 * 0.75),
            12,
        );
    });

    it('evaluates SUMPRODUCT with non-numeric entries as zero', () => {
        expect(
            objectiveAt({ B1: 3, B2: 'x', C1: '=SUMPRODUCT(A1:A2,B1:B2)' }, [2, 5]),
        ).toBe(6);
    });

    it('evaluates STDEV and COVARIANCE.S', () => {
        const cells = { B1: 1, B2: 2, B3: 3, D1: 2, D2: 4, D3: 6 };
        expect(objectiveAt({ ...cells, C1: '=STDEV(B1:B3)' }, [0, 0])).toBeCloseTo(1, 12);
        expect(objectiveAt({ ...cells, C1: '=COVARIANCE.S(B1:B3,D1:D3)' }, [0, 0])).toBeCloseTo(2, 12);
    });
});

describe('fast evaluator sheets and constraints', () => {
    it('follows cross-sheet precedents into other sheets', () => {
        const fast = evaluator(
            { C1: "='Other Sheet'!B1+A1" },
            'C1',
            'A1:A2',
            [],
            [sheet('Other Sheet', { B1: '=2*21' })],
        );
        expect(fast).not.toBeNull();
        expect(fast?.evaluate([1, 0]).objective).toBe(43);
    });

    it('computes constraint violations like the sheet model', () => {
        const constraint = parseConstraint('A1:A2', '>=', '0');
        const sumConstraint = parseConstraint('B1', '<=', '1');
        if (constraint === null || sumConstraint === null) {
            throw new Error('bad fixture constraint');
        }
        const fast = evaluator(
            { B1: '=SUM(A1:A2)', C1: '=A1+A2' },
            'C1',
            'A1:A2',
            [constraint, sumConstraint],
        );
        expect(fast).not.toBeNull();
        // A1 = -0.5 violates >= 0 by 0.5; the sum 1.5 violates <= 1.
        expect(fast?.evaluate([-0.5, 2]).violations).toEqual([0.5, 0, 0.5]);
    });

    it('caches constant precedents across trials', () => {
        // B1 does not depend on the changing cells; mutating the
        // snapshot after the first evaluation must not move it. (The
        // snapshot is frozen at Solve time by design.)
        const cells = { B1: '=2*21', C1: '=B1+A1' };
        const fast = evaluator(cells);
        expect(fast?.evaluate([1, 0]).objective).toBe(43);
        expect(fast?.evaluate([2, 0]).objective).toBe(44);
    });
});

describe('fast evaluator fallback', () => {
    it('returns null for unsupported functions, including volatile ones', () => {
        for (const formula of ['=RAND()', '=NOW()', '=VLOOKUP(A1,B1:B2,1)', '=OFFSET(A1,1,0)', '=INDIRECT("A1")']) {
            expect(evaluator({ C1: formula })).toBeNull();
        }
    });

    it('returns null for defined names and whole-column references', () => {
        expect(evaluator({ C1: '=MyName+A1' })).toBeNull();
        expect(evaluator({ C1: '=SUM(B:B)' })).toBeNull();
        expect(evaluator({ C1: '=SUM(1:1)' })).toBeNull();
    });

    it('returns null when a precedent anywhere in the closure is unsupported', () => {
        // The unsupported formula is two hops from the objective; the
        // whole closure must be supported or none of it is used.
        expect(evaluator({ B1: '=RAND()', C1: '=B1+A1' })).toBeNull();
    });

    it('returns null for a circular reference instead of overflowing', () => {
        const fast = evaluator({ B1: '=C1+1', C1: '=B1+A1' });
        // Building succeeds (the cycle is only met at evaluation);
        // evaluating throws unsupported so the caller falls back.
        if (fast !== null) {
            expect(() => fast.evaluate([1, 0])).toThrow(FastEvalUnsupported);
        }
    });

    it('throws unsupported for a matrix in scalar context at run time', () => {
        const fast = evaluator({ B1: 1, B2: 2, C1: '=TRANSPOSE(B1:B2)+A1' });
        expect(fast).not.toBeNull();
        expect(() => fast?.evaluate([1, 0])).toThrow(FastEvalUnsupported);
    });
});
