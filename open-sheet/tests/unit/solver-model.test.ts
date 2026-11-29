/**
 * Unit tests for the Solver sheet bridge (src/solver/model.ts).
 * Address/range/constraint parsing and the projector are pure; the
 * SolverModel class is tested against a fake FWorksheet below (a
 * grid backed by Maps, with scripted reads for settle/evaluate) —
 * no Univer needed. The live-sheet behaviour stays with the browser
 * harness (tests/verify-solver.mjs).
 */
import { describe, expect, it } from 'vitest';
import type { FWorksheet } from '@univerjs/preset-sheets-core';
import { CONFIG } from '../../src/config';
import {
    buildProjector,
    cellAddress,
    indexToColumnLetters,
    parseCellAddress,
    parseConstraint,
    parseConstraintRight,
    parseRange,
    parseSumFormula,
    rangeAddress,
    rangeCells,
    rangeSize,
    columnLettersToIndex,
    SolverModel,
} from '../../src/solver/model';
import type { CellRef, OriginalCell, SolverConstraint } from '../../src/solver/model';

describe('column letters', () => {
    it('converts letters to indexes and back', () => {
        expect(columnLettersToIndex('A')).toBe(0);
        expect(columnLettersToIndex('Z')).toBe(25);
        expect(columnLettersToIndex('AA')).toBe(26);
        expect(columnLettersToIndex('BM')).toBe(64);
        expect(columnLettersToIndex('XFD')).toBe(16383);
        expect(indexToColumnLetters(0)).toBe('A');
        expect(indexToColumnLetters(25)).toBe('Z');
        expect(indexToColumnLetters(26)).toBe('AA');
        expect(indexToColumnLetters(64)).toBe('BM');
        expect(indexToColumnLetters(16383)).toBe('XFD');
    });

    it('is case-insensitive on the way in', () => {
        expect(columnLettersToIndex('a')).toBe(0);
        expect(columnLettersToIndex('bm')).toBe(64);
        expect(columnLettersToIndex('xfd')).toBe(16383);
    });

    it('returns -1 for empty input (no letters, so the 1-based total is never shifted)', () => {
        expect(columnLettersToIndex('')).toBe(-1);
    });

    it('does not validate its input: non-letters are outside its contract', () => {
        // Letters only is the caller's job — parseCellAddress's regex
        // is the guard. A non-letter just feeds charCode arithmetic,
        // so the result is unspecified (here, negative) rather than an
        // error; nothing in the solver ever passes one through.
        expect(columnLettersToIndex('!')).toBeLessThan(0);
        expect(() => columnLettersToIndex('A1')).not.toThrow();
    });

    it('returns an empty string past the low end and the next column past the sheet max', () => {
        expect(indexToColumnLetters(-1)).toBe('');
        expect(indexToColumnLetters(-2)).toBe('');
        // One past XFD (the last sheet column): formatting does not validate.
        expect(indexToColumnLetters(16384)).toBe('XFE');
    });
});

describe('parseCellAddress', () => {
    it('parses plain, absolute, and lowercase addresses', () => {
        expect(parseCellAddress('A1')).toEqual({ row: 0, col: 0 });
        expect(parseCellAddress('$A$1')).toEqual({ row: 0, col: 0 });
        expect(parseCellAddress('A$1')).toEqual({ row: 0, col: 0 });
        expect(parseCellAddress('$A1')).toEqual({ row: 0, col: 0 });
        expect(parseCellAddress('a1')).toEqual({ row: 0, col: 0 });
        expect(parseCellAddress('BM60')).toEqual({ row: 59, col: 64 });
        expect(parseCellAddress('XFD1048576')).toEqual({ row: 1048575, col: 16383 });
    });

    it('rejects anything that is not a cell inside the sheet', () => {
        expect(parseCellAddress('')).toBeNull();
        expect(parseCellAddress('A0')).toBeNull();
        expect(parseCellAddress('A')).toBeNull();
        expect(parseCellAddress('1')).toBeNull();
        expect(parseCellAddress('A1B')).toBeNull();
        expect(parseCellAddress('A1:B2')).toBeNull();
        expect(parseCellAddress('XFE1')).toBeNull();
        expect(parseCellAddress('A1048577')).toBeNull();
        expect(parseCellAddress('  ')).toBeNull();
        // Four letters: the address grammar allows at most three.
        expect(parseCellAddress('AAAA1')).toBeNull();
        // A row number that overflows the sheet (and double precision
        // is not the issue — the bound check rejects it).
        expect(parseCellAddress('A99999999999999999999')).toBeNull();
    });

    it('tolerates surrounding whitespace and leading-zero rows', () => {
        expect(parseCellAddress('  A1  ')).toEqual({ row: 0, col: 0 });
        expect(parseCellAddress('A01')).toEqual({ row: 0, col: 0 });
        expect(parseCellAddress('A007')).toEqual({ row: 6, col: 0 });
    });
});

describe('parseRange', () => {
    it('parses a single cell as a one-cell range', () => {
        expect(parseRange('A1')).toEqual({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } });
        expect(parseRange('$BM$60')).toEqual({
            start: { row: 59, col: 64 },
            end: { row: 59, col: 64 },
        });
    });

    it('parses a range and normalizes reversed ends', () => {
        expect(parseRange('A1:B2')).toEqual({
            start: { row: 0, col: 0 },
            end: { row: 1, col: 1 },
        });
        expect(parseRange('B2:A1')).toEqual({
            start: { row: 0, col: 0 },
            end: { row: 1, col: 1 },
        });
        expect(parseRange('$BM$31:$BM$49')).toEqual({
            start: { row: 30, col: 64 },
            end: { row: 48, col: 64 },
        });
    });

    it('tolerates whitespace around the colon and around a single cell, and normalizes one-dimension reversals', () => {
        expect(parseRange('A1 : B2')).toEqual({
            start: { row: 0, col: 0 },
            end: { row: 1, col: 1 },
        });
        expect(parseRange('  A1  ')).toEqual({
            start: { row: 0, col: 0 },
            end: { row: 0, col: 0 },
        });
        // Only the columns reversed.
        expect(parseRange('B1:A1')).toEqual({
            start: { row: 0, col: 0 },
            end: { row: 0, col: 1 },
        });
        // Only the rows reversed.
        expect(parseRange('A2:A1')).toEqual({
            start: { row: 0, col: 0 },
            end: { row: 1, col: 0 },
        });
    });

    it('rejects malformed ranges', () => {
        expect(parseRange('')).toBeNull();
        expect(parseRange('A1:B2:C3')).toBeNull();
        expect(parseRange('A0:B2')).toBeNull();
        expect(parseRange('A1:')).toBeNull();
        expect(parseRange(':B2')).toBeNull();
    });
});

describe('address formatting and range helpers', () => {
    it('round-trips addresses through parse and format', () => {
        expect(cellAddress({ row: 59, col: 64 })).toBe('BM60');
        expect(rangeAddress({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } })).toBe('A1');
        expect(rangeAddress({ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } })).toBe('A1:B2');
    });

    it('formats without normalizing: un-normalized ends stay un-normalized', () => {
        // rangeAddress only formats; normalization is parseRange's job.
        expect(rangeAddress({ start: { row: 1, col: 1 }, end: { row: 0, col: 0 } })).toBe('B2:A1');
    });

    it('formats out-of-range refs without validating them', () => {
        expect(cellAddress({ row: -1, col: 0 })).toBe('A0');
        expect(cellAddress({ row: 0, col: -1 })).toBe('1');
        expect(cellAddress({ row: 1048576, col: 0 })).toBe('A1048577');
        expect(cellAddress({ row: 0, col: 16384 })).toBe('XFE1');
    });

    it('lists range cells row-major with the right size', () => {
        const range = { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } };
        expect(rangeCells(range)).toEqual([
            { row: 0, col: 0 },
            { row: 0, col: 1 },
            { row: 1, col: 0 },
            { row: 1, col: 1 },
        ]);
        expect(rangeSize(range)).toBe(4);
        expect(rangeSize({ start: { row: 30, col: 64 }, end: { row: 48, col: 64 } })).toBe(19);
    });

    it('handles 1x1, single-row, and single-column ranges', () => {
        const one = { start: { row: 2, col: 3 }, end: { row: 2, col: 3 } };
        expect(rangeCells(one)).toEqual([{ row: 2, col: 3 }]);
        expect(rangeSize(one)).toBe(1);
        expect(rangeSize({ start: { row: 0, col: 0 }, end: { row: 0, col: 2 } })).toBe(3);
        expect(rangeCells({ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } })).toEqual([
            { row: 0, col: 0 },
            { row: 1, col: 0 },
            { row: 2, col: 0 },
        ]);
        expect(rangeSize({ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } })).toBe(3);
    });

    it('yields no cells (and size 0, or negative) for a reversed range', () => {
        // rangeCells/rangeSize do not normalize: a start past the end
        // simply iterates zero times. Only parseRange normalizes.
        const reversed = { start: { row: 1, col: 1 }, end: { row: 0, col: 0 } };
        expect(rangeCells(reversed)).toEqual([]);
        expect(rangeSize(reversed)).toBe(0);
        // One dimension reversed past the other by more than one cell
        // goes negative rather than clamping to zero.
        expect(rangeSize({ start: { row: 2, col: 0 }, end: { row: 0, col: 0 } })).toBe(-1);
        expect(rangeCells({ start: { row: 2, col: 0 }, end: { row: 0, col: 0 } })).toEqual([]);
    });
});

describe('parseConstraintRight', () => {
    it('parses numbers and cell addresses', () => {
        expect(parseConstraintRight('0.2')).toEqual({ kind: 'number', value: 0.2 });
        expect(parseConstraintRight('0')).toEqual({ kind: 'number', value: 0 });
        expect(parseConstraintRight('-1')).toEqual({ kind: 'number', value: -1 });
        expect(parseConstraintRight('1e3')).toEqual({ kind: 'number', value: 1000 });
        expect(parseConstraintRight('BM50')).toEqual({
            kind: 'cell',
            ref: { row: 49, col: 64 },
        });
        expect(parseConstraintRight('$BM$50')).toEqual({
            kind: 'cell',
            ref: { row: 49, col: 64 },
        });
    });

    it('rejects empty and unparseable right sides', () => {
        expect(parseConstraintRight('')).toBeNull();
        expect(parseConstraintRight('  ')).toBeNull();
        expect(parseConstraintRight('abc')).toBeNull();
        expect(parseConstraintRight('Infinity')).toBeNull();
        // Number('NaN') is not finite, and 'NaN' is not a cell either.
        expect(parseConstraintRight('NaN')).toBeNull();
        // A thousands separator is neither a number nor a cell.
        expect(parseConstraintRight('1,000')).toBeNull();
        // Out of the sheet: not a finite number, and the cell is past XFD.
        expect(parseConstraintRight('XFE1')).toBeNull();
    });

    it('parses the numeric spellings Number() accepts, and lowercase cells', () => {
        expect(parseConstraintRight('1e3')).toEqual({ kind: 'number', value: 1000 });
        expect(parseConstraintRight('1e-3')).toEqual({ kind: 'number', value: 0.001 });
        expect(parseConstraintRight('0x10')).toEqual({ kind: 'number', value: 16 });
        expect(parseConstraintRight('+1')).toEqual({ kind: 'number', value: 1 });
        expect(parseConstraintRight('.5')).toEqual({ kind: 'number', value: 0.5 });
        expect(parseConstraintRight('  0.2  ')).toEqual({ kind: 'number', value: 0.2 });
        expect(parseConstraintRight('bm50')).toEqual({
            kind: 'cell',
            ref: { row: 49, col: 64 },
        });
    });
});

describe('parseConstraint', () => {
    it('parses a range constraint with a numeric right side', () => {
        expect(parseConstraint('BM31:BM49', '>=', '0')).toEqual({
            left: { start: { row: 30, col: 64 }, end: { row: 48, col: 64 } },
            operator: '>=',
            right: { kind: 'number', value: 0 },
        });
    });

    it('parses a cell constraint with a cell right side', () => {
        expect(parseConstraint('BM50', '<=', 'BM51')).toEqual({
            left: { start: { row: 49, col: 64 }, end: { row: 49, col: 64 } },
            operator: '<=',
            right: { kind: 'cell', ref: { row: 50, col: 64 } },
        });
    });

    it('parses an equality constraint (the success case)', () => {
        expect(parseConstraint('A1', '=', '0')).toEqual({
            left: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
            operator: '=',
            right: { kind: 'number', value: 0 },
        });
    });

    it('parses a single left cell with a numeric right, and a range left with a cell right', () => {
        expect(parseConstraint('A1', '>=', '5')).toEqual({
            left: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
            operator: '>=',
            right: { kind: 'number', value: 5 },
        });
        expect(parseConstraint('A1:A2', '<=', 'B1')).toEqual({
            left: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
            operator: '<=',
            right: { kind: 'cell', ref: { row: 0, col: 1 } },
        });
    });

    it('rejects bad operators and bad sides', () => {
        expect(parseConstraint('A1', '>', '0')).toBeNull();
        expect(parseConstraint('A1', '=>', '0')).toBeNull();
        expect(parseConstraint('A0', '>=', '0')).toBeNull();
        expect(parseConstraint('A1', '>=', '')).toBeNull();
        expect(parseConstraint('A1', '=', 'abc')).toBeNull();
        // The operator must match exactly: no surrounding whitespace,
        // no different case or spelling.
        expect(parseConstraint('A1', ' >=', '0')).toBeNull();
        expect(parseConstraint('A1', '>= ', '0')).toBeNull();
        expect(parseConstraint('A1', 'GE', '0')).toBeNull();
    });
});

describe('parseSumFormula', () => {
    it('parses a bare SUM of one range', () => {
        expect(parseSumFormula('SUM(BM31:BM49)')).toEqual({
            start: { row: 30, col: 64 },
            end: { row: 48, col: 64 },
        });
        expect(parseSumFormula('=SUM(BM31:BM49)')).toEqual({
            start: { row: 30, col: 64 },
            end: { row: 48, col: 64 },
        });
        expect(parseSumFormula('=SUM($BM$31:$BM$49)')).toEqual({
            start: { row: 30, col: 64 },
            end: { row: 48, col: 64 },
        });
        expect(parseSumFormula('sum(bm31:bm49)')).toEqual({
            start: { row: 30, col: 64 },
            end: { row: 48, col: 64 },
        });
        expect(parseSumFormula('SUM( BM31 : BM49 )')).toEqual({
            start: { row: 30, col: 64 },
            end: { row: 48, col: 64 },
        });
        expect(parseSumFormula('=SUM(A1:A2)')).toEqual({
            start: { row: 0, col: 0 },
            end: { row: 1, col: 0 },
        });
    });

    it('rejects anything that is not a bare SUM of one range', () => {
        expect(parseSumFormula('BL56*SQRT(365)')).toBeNull();
        expect(parseSumFormula('MAX(BM31:BM49)')).toBeNull();
        expect(parseSumFormula('A1')).toBeNull();
        expect(parseSumFormula('')).toBeNull();
        expect(parseSumFormula('SUM(BM31:BM49)+1')).toBeNull();
        expect(parseSumFormula('SUM(BM31:BM49,BM50)')).toBeNull();
        expect(parseSumFormula('SUMPRODUCT(BM31:BM49,BM31:BM49)')).toBeNull();
        // Empty parens, a nested SUM, and an invalid range inside.
        expect(parseSumFormula('SUM()')).toBeNull();
        expect(parseSumFormula('SUM(SUM(A1:A2))')).toBeNull();
        expect(parseSumFormula('SUM(A0)')).toBeNull();
    });

    it('parses a SUM of a single cell, with surrounding whitespace and mixed case', () => {
        expect(parseSumFormula('SUM(A1)')).toEqual({
            start: { row: 0, col: 0 },
            end: { row: 0, col: 0 },
        });
        expect(parseSumFormula('  =SUM(A1:A2)  ')).toEqual({
            start: { row: 0, col: 0 },
            end: { row: 1, col: 0 },
        });
        expect(parseSumFormula('SuM(A1:A2)')).toEqual({
            start: { row: 0, col: 0 },
            end: { row: 1, col: 0 },
        });
    });
});

describe('buildProjector', () => {
    /** Jeff's constraints: weights >= 0, total BM50 <= 1, volatility BM56 <= 0.2. */
    const jeffChanging = parseRange('BM31:BM49') as { start: CellRef; end: CellRef };
    const jeffConstraints = [
        parseConstraint('BM31:BM49', '>=', '0') as SolverConstraint,
        parseConstraint('BM50', '<=', '1') as SolverConstraint,
        parseConstraint('BM56', '<=', '0.2') as SolverConstraint,
    ];
    const jeffFormulaOf = (ref: CellRef): string | null => {
        if (ref.row === 49 && ref.col === 64) return '=SUM(BM31:BM49)';
        if (ref.row === 55 && ref.col === 64) return '=BL56*SQRT(365)';
        return null;
    };
    const jeffProject = buildProjector(jeffChanging, jeffConstraints, jeffFormulaOf);

    it('scales a total over 100% back to exactly 100%, keeping the mix', () => {
        // The live report: a mid-solve trial showed the total at 112.14%.
        const trial = [
            0.6443, 0.2322, 0.15, 0.07, 0.0249, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
        ];
        expect(trial.reduce((a, b) => a + b, 0)).toBeCloseTo(1.1214, 9);
        const projected = jeffProject(trial);
        expect(projected.reduce((a, b) => a + b, 0)).toBeCloseTo(1, 9);
        // Proportional scaling: each weight keeps its share of the total.
        expect(projected[0] ?? 0).toBeCloseTo(0.6443 / 1.1214, 9);
        expect(projected[1] ?? 0).toBeCloseTo(0.2322 / 1.1214, 9);
        expect(projected[2] ?? 0).toBeCloseTo(0.15 / 1.1214, 9);
        for (const value of projected) {
            expect(value ?? 0).toBeGreaterThanOrEqual(0);
        }
        // The input is not mutated.
        expect(trial.reduce((a, b) => a + b, 0)).toBeCloseTo(1.1214, 9);
    });

    it('clamps a negative weight to zero and leaves a feasible total alone', () => {
        const projected = jeffProject([
            -0.05, 0.5, 0.5, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
        ]);
        expect(projected[0]).toBe(0);
        expect(projected[1]).toBe(0.5);
        expect(projected[2]).toBe(0.5);
        expect(projected.reduce((a, b) => a + b, 0)).toBeCloseTo(1, 9);
    });

    it('leaves a feasible trial untouched (Jeff’s 87.64% start)', () => {
        const trial = [
            0.2322, 0.6443, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
        ];
        expect(jeffProject(trial)).toEqual(trial);
    });

    it('does not try to project a formula it cannot read (volatility)', () => {
        // BM56 <= 0.2 is a formula cell, not a SUM: the projector has
        // no rule for it, so a trial is unchanged by that constraint
        // (the penalty method still handles it).
        const changing = parseRange('A1:A2') as { start: CellRef; end: CellRef };
        const constraints = [parseConstraint('C1', '<=', '0.2') as SolverConstraint];
        const project = buildProjector(changing, constraints, () => '=BL56*SQRT(365)');
        expect(project([0.5, 0.5])).toEqual([0.5, 0.5]);
    });

    it('clamps each cell to a per-cell cap', () => {
        const changing = parseRange('A1:A3') as { start: CellRef; end: CellRef };
        const constraints = [parseConstraint('A1:A3', '<=', '0.2') as SolverConstraint];
        const project = buildProjector(changing, constraints, () => null);
        expect(project([0.5, 0.1, 0.3])).toEqual([0.2, 0.1, 0.2]);
    });

    it('sets each cell to a per-cell equality', () => {
        const changing = parseRange('A1:A3') as { start: CellRef; end: CellRef };
        const constraints = [parseConstraint('A1:A3', '=', '0.1') as SolverConstraint];
        const project = buildProjector(changing, constraints, () => null);
        expect(project([0.5, 0.2, 0.3])).toEqual([0.1, 0.1, 0.1]);
    });

    it('scales a sum up to a minimum total', () => {
        const changing = parseRange('A1:A2') as { start: CellRef; end: CellRef };
        const constraints = [parseConstraint('C1', '>=', '1') as SolverConstraint];
        const project = buildProjector(changing, constraints, () => '=SUM(A1:A2)');
        expect(project([0.3, 0.3])).toEqual([0.5, 0.5]);
    });

    it('scales only the cells a SUM covers', () => {
        const changing = parseRange('A1:A4') as { start: CellRef; end: CellRef };
        const constraints = [parseConstraint('C1', '<=', '0.5') as SolverConstraint];
        const project = buildProjector(changing, constraints, () => '=SUM(A1:A2)');
        expect(project([0.4, 0.4, 0.3, 0.3])).toEqual([0.25, 0.25, 0.3, 0.3]);
    });

    it('skips a SUM that also covers cells outside the changing range', () => {
        const changing = parseRange('A1:A2') as { start: CellRef; end: CellRef };
        const constraints = [parseConstraint('C1', '<=', '1') as SolverConstraint];
        const project = buildProjector(changing, constraints, () => '=SUM(A1:A3)');
        expect(project([0.6, 0.6])).toEqual([0.6, 0.6]);
    });

    it('skips a cell right side (it can move during the solve)', () => {
        const changing = parseRange('A1:A2') as { start: CellRef; end: CellRef };
        const constraints = [parseConstraint('C1', '<=', 'D1') as SolverConstraint];
        const project = buildProjector(changing, constraints, () => '=SUM(A1:A2)');
        expect(project([0.6, 0.6])).toEqual([0.6, 0.6]);
    });

    it('is the identity when nothing is projectable', () => {
        const changing = parseRange('A1:A2') as { start: CellRef; end: CellRef };
        const project = buildProjector(changing, [], () => null);
        expect(project([0.6, 0.6])).toEqual([0.6, 0.6]);
    });
});

describe('buildProjector — single-cell rules and rule coverage', () => {
    it('clamps a single changing cell with >= and <=', () => {
        const changing = parseRange('A1:A2') as { start: CellRef; end: CellRef };
        const lower = buildProjector(
            changing,
            [parseConstraint('A1', '>=', '0.5') as SolverConstraint],
            () => null,
        );
        expect(lower([0.2, 0.9])).toEqual([0.5, 0.9]);
        expect(lower([0.7, 0.9])).toEqual([0.7, 0.9]);
        const upper = buildProjector(
            changing,
            [parseConstraint('A2', '<=', '0.1') as SolverConstraint],
            () => null,
        );
        expect(upper([0.2, 0.9])).toEqual([0.2, 0.1]);
        expect(upper([0.2, 0.05])).toEqual([0.2, 0.05]);
    });

    it('skips a single left cell outside the changing range when it has no formula', () => {
        // A plain value cell the solver does not own: there is no SUM
        // to scale and no changing cell to clamp, so nothing is ruled.
        const changing = parseRange('A1:A2') as { start: CellRef; end: CellRef };
        const project = buildProjector(
            changing,
            [parseConstraint('C1', '<=', '0.5') as SolverConstraint],
            () => null,
        );
        expect(project([0.6, 0.6])).toEqual([0.6, 0.6]);
    });

    it('applies conflicting rules on the same cell last-wins, in constraint order', () => {
        const changing = parseRange('A1:A2') as { start: CellRef; end: CellRef };
        const lowerThenUpper = buildProjector(
            changing,
            [
                parseConstraint('A1', '>=', '0.6') as SolverConstraint,
                parseConstraint('A1', '<=', '0.2') as SolverConstraint,
            ],
            () => null,
        );
        // The <= rule runs second and overwrites the >= clamp.
        expect(lowerThenUpper([0.5, 0.5])).toEqual([0.2, 0.5]);
        const upperThenLower = buildProjector(
            changing,
            [
                parseConstraint('A1', '<=', '0.2') as SolverConstraint,
                parseConstraint('A1', '>=', '0.6') as SolverConstraint,
            ],
            () => null,
        );
        expect(upperThenLower([0.5, 0.5])).toEqual([0.6, 0.5]);
    });

    it('projects a range left side only onto the cells it shares with the changing range', () => {
        const changing = parseRange('A1:A2') as { start: CellRef; end: CellRef };
        // Partial overlap: only A2 is a changing cell.
        const partial = buildProjector(
            changing,
            [parseConstraint('A2:B2', '>=', '5') as SolverConstraint],
            () => null,
        );
        expect(partial([0.1, 0.2])).toEqual([0.1, 5]);
        // No overlap at all: no rule, the trial is untouched.
        const none = buildProjector(
            changing,
            [parseConstraint('B1:B3', '>=', '5') as SolverConstraint],
            () => null,
        );
        expect(none([0.1, 0.2])).toEqual([0.1, 0.2]);
    });

    it('fills a short trial with the 0 fallback and passes extra elements through', () => {
        const changing = parseRange('A1:A2') as { start: CellRef; end: CellRef };
        const project = buildProjector(
            changing,
            [parseConstraint('A1:A2', '>=', '0') as SolverConstraint],
            () => null,
        );
        // One element short: the missing cell reads as 0 (point[index] ?? 0).
        expect(project([0.5])).toEqual([0.5, 0]);
        // One element long: the extra element is no changing cell, so
        // no rule touches it and it passes through unchanged.
        expect(project([-1, 0.5, 0.9])).toEqual([0, 0.5, 0.9]);
    });

    it('never mutates the input trial, in the clamp case or the sum case', () => {
        const changing = parseRange('A1:A2') as { start: CellRef; end: CellRef };
        const clamped = buildProjector(
            changing,
            [parseConstraint('A1:A2', '>=', '0') as SolverConstraint],
            () => null,
        );
        const clampTrial = [-0.5, 0.5];
        expect(clamped(clampTrial)).toEqual([0, 0.5]);
        expect(clampTrial).toEqual([-0.5, 0.5]);
        const summed = buildProjector(
            changing,
            [parseConstraint('C1', '<=', '1') as SolverConstraint],
            () => '=SUM(A1:A2)',
        );
        const sumTrial = [0.6, 0.6];
        expect(summed(sumTrial)).toEqual([0.5, 0.5]);
        expect(sumTrial).toEqual([0.6, 0.6]);
    });

    it('returns a fresh copy in the identity path, so mutating the result cannot corrupt the input', () => {
        const changing = parseRange('A1:A2') as { start: CellRef; end: CellRef };
        const project = buildProjector(changing, [], () => null);
        const trial = [0.6, 0.6];
        const out = project(trial);
        expect(out).toEqual([0.6, 0.6]);
        out[0] = 99;
        expect(trial).toEqual([0.6, 0.6]);
        // The same holds when rules exist: the projected point is a copy.
        const ruled = buildProjector(
            changing,
            [parseConstraint('A1:A2', '>=', '0') as SolverConstraint],
            () => null,
        );
        const ruledOut = ruled(trial);
        ruledOut[0] = 99;
        expect(trial).toEqual([0.6, 0.6]);
    });
});

describe('buildProjector — SUM rules', () => {
    const changing = parseRange('A1:A2') as { start: CellRef; end: CellRef };
    const sumProject = (operator: string, value: string) =>
        buildProjector(
            changing,
            [parseConstraint('C1', operator, value) as SolverConstraint],
            () => '=SUM(A1:A2)',
        );

    it("scales a sum to an exact '=' target, and leaves an already-exact sum alone", () => {
        expect(sumProject('=', '1')([0.3, 0.3])).toEqual([0.5, 0.5]);
        expect(sumProject('=', '1')([0.5, 0.5])).toEqual([0.5, 0.5]);
    });

    it("'<=' is a no-op under the cap and at exact equality", () => {
        expect(sumProject('<=', '1')([0.3, 0.3])).toEqual([0.3, 0.3]);
        expect(sumProject('<=', '1')([0.5, 0.5])).toEqual([0.5, 0.5]);
    });

    it("'>=' is a no-op over the floor and at exact equality", () => {
        expect(sumProject('>=', '1')([0.6, 0.6])).toEqual([0.6, 0.6]);
        expect(sumProject('>=', '1')([0.5, 0.5])).toEqual([0.5, 0.5]);
    });

    it('never scales from a zero sum, for any operator', () => {
        // Scaling needs value / sum: from a zero sum the factor would
        // divide by zero, and scaling zeroes moves nothing anyway.
        expect(sumProject('=', '1')([0, 0])).toEqual([0, 0]);
        expect(sumProject('>=', '1')([0, 0])).toEqual([0, 0]);
        expect(sumProject('<=', '-1')([0, 0])).toEqual([0, 0]);
    });

    it('handles negative sums and negative targets', () => {
        // '<=' to a negative target scales the (positive) sum down past zero.
        expect(sumProject('<=', '-0.5')([0.3, 0.3])).toEqual([-0.25, -0.25]);
        // '=' to a negative target scales proportionally to it.
        expect(sumProject('=', '-1')([0.3, 0.3])).toEqual([-0.5, -0.5]);
        // '>=' from a negative sum does not scale: the sum > 0 guard
        // refuses a factor that would flip every value's sign.
        expect(sumProject('>=', '-1')([-0.6, -0.6])).toEqual([-0.6, -0.6]);
    });

    it('applies multiple overlapping sum rules in order', () => {
        const both = buildProjector(
            parseRange('A1:A3') as { start: CellRef; end: CellRef },
            [
                parseConstraint('C1', '<=', '1') as SolverConstraint,
                parseConstraint('C2', '<=', '0.4') as SolverConstraint,
            ],
            (ref) => {
                if (ref.row === 0 && ref.col === 2) return '=SUM(A1:A3)';
                if (ref.row === 1 && ref.col === 2) return '=SUM(A2:A3)';
                return null;
            },
        );
        // First rule scales the 1.5 total to 1 (each 1/3); the second
        // then scales A2:A3 (2/3) to 0.4 (each 0.2). Later rounds are
        // no-ops: both sums are satisfied.
        expect(both([0.5, 0.5, 0.5])).toEqual([1 / 3, 0.2, 0.2]);
    });

    it('needs more than one projection round when sum rules pull against each other', () => {
        const project = buildProjector(
            parseRange('A1:A3') as { start: CellRef; end: CellRef },
            [
                parseConstraint('C1', '<=', '0.4') as SolverConstraint,
                parseConstraint('C2', '>=', '0.9') as SolverConstraint,
            ],
            (ref) => {
                if (ref.row === 0 && ref.col === 2) return '=SUM(A1:A2)';
                if (ref.row === 1 && ref.col === 2) return '=SUM(A2:A3)';
                return null;
            },
        );
        const projected = project([0.5, 0.5, 0.5]);
        // One round would leave A1+A2 at 0.4571 (14% over its cap);
        // alternating rounds narrow the violation geometrically.
        const sum12 = (projected[0] ?? 0) + (projected[1] ?? 0);
        const sum23 = (projected[1] ?? 0) + (projected[2] ?? 0);
        expect(sum12).toBeLessThan(0.42);
        expect(sum12).toBeCloseTo(0.4, 1);
        expect(sum23).toBeCloseTo(0.9, 9);
    });

    it('finishes on the cell rules when cell and sum rules conflict', () => {
        // Each weight >= 0.6 and the total <= 1 cannot both hold: the
        // rounds alternate clamping to 0.6 each and scaling the 1.2
        // total back to 1, and the final cell pass leaves [0.6, 0.6]
        // with the sum still violated (1.2) — the penalty, not the
        // projector, has to catch what is left over.
        const project = buildProjector(
            changing,
            [
                parseConstraint('A1:A2', '>=', '0.6') as SolverConstraint,
                parseConstraint('C1', '<=', '1') as SolverConstraint,
            ],
            () => '=SUM(A1:A2)',
        );
        const projected = project([0, 0]);
        expect(projected).toEqual([0.6, 0.6]);
        expect(projected.reduce((a, b) => a + b, 0)).toBeCloseTo(1.2, 9);
    });

    it('re-applies the cell rules after the last round (the final pass)', () => {
        // A1 <= 0.3 and the total >= 1: every sum pass scales A1 back
        // over its 0.3 cap (0.3243 after the third round's sum pass),
        // so without the final cell pass A1 would end over its cap.
        const project = buildProjector(
            changing,
            [
                parseConstraint('A1', '<=', '0.3') as SolverConstraint,
                parseConstraint('C1', '>=', '1') as SolverConstraint,
            ],
            () => '=SUM(A1:A2)',
        );
        const projected = project([0.3, 0.3]);
        expect(projected[0]).toBe(0.3);
        expect(projected[1]).toBeCloseTo(0.6757, 4);
    });
});

/* ------------------------------------------------------------------ */
/* SolverModel against a fake worksheet (no Univer)                    */
/* ------------------------------------------------------------------ */

/** One cell's initial contents in the fake sheet. */
type FakeCellInit = { v?: unknown; f?: string };

/** 'A1' -> { row: 0, col: 0 } (a tiny local parser, independent of the model). */
function fakeCellRef(address: string): CellRef {
    const match = /^([A-Za-z]+)([0-9]+)$/.exec(address.trim());
    if (match === null) {
        throw new Error(`bad fake address ${address}`);
    }
    let col = 0;
    for (const char of (match[1] ?? '').toUpperCase()) {
        col = col * 26 + (char.charCodeAt(0) - 'A'.charCodeAt(0) + 1);
    }
    return { row: Number(match[2] ?? '0') - 1, col: col - 1 };
}

function fakeRangeRefs(address: string): { start: CellRef; end: CellRef } {
    const parts = address.split(':');
    const start = fakeCellRef(parts[0] ?? '');
    const end = parts.length === 2 ? fakeCellRef(parts[1] ?? '') : start;
    return { start, end };
}

const fakeKey = (ref: CellRef): string => `${ref.row},${ref.col}`;

/** A range object the fake sheet hands out (the only methods the model calls). */
class FakeRange {
    private sheet: FakeSheet;
    private address: string;

    constructor(sheet: FakeSheet, address: string) {
        this.sheet = sheet;
        this.address = address;
    }

    getRawValue(): unknown {
        return this.sheet.readSingle(this.address);
    }

    getRawValues(): unknown[][] {
        return this.sheet.readGrid(this.address);
    }

    getFormulas(): string[][] {
        return this.sheet.readFormulas(this.address);
    }

    setValues(matrix: unknown[][]): void {
        this.sheet.writeGrid(this.address, matrix);
    }

    setValue(value: unknown): void {
        this.sheet.writeSingle(this.address, value);
    }
}

/**
 * A grid backed by Maps, recording every read and write. `scripts`
 * script single-cell reads: each getRawValue consumes the next entry
 * for that cell, then repeats the last one — that is how settle's
 * "the value moves, then holds" is staged without timers.
 */
class FakeSheet {
    private values = new Map<string, unknown>();
    private formulas = new Map<string, string>();
    scripts = new Map<string, (number | null)[]>();
    /** Every getRawValue call, as 'row,col', in order. */
    readLog: string[] = [];
    setValuesCalls: { address: string; matrix: unknown[][] }[] = [];
    setValueCalls: { address: string; value: unknown }[] = [];
    throwOnSetValues: Error | null = null;
    /** When set, getFormulas returns this grid verbatim (for ragged rows). */
    formulasOverride: string[][] | null = null;

    constructor(cells: Record<string, FakeCellInit> = {}) {
        for (const [address, cell] of Object.entries(cells)) {
            const key = fakeKey(fakeCellRef(address));
            if (cell.v !== undefined) {
                this.values.set(key, cell.v);
            }
            if (cell.f !== undefined) {
                this.formulas.set(key, cell.f);
            }
        }
    }

    getRange(address: string): FakeRange {
        return new FakeRange(this, address);
    }

    asModel(): SolverModel {
        return new SolverModel(this as unknown as FWorksheet);
    }

    readSingle(address: string): unknown {
        const key = fakeKey(fakeCellRef(address));
        this.readLog.push(key);
        const script = this.scripts.get(key);
        if (script !== undefined && script.length > 0) {
            // Consume entries until one is left, then repeat it.
            return script.length > 1 ? script.shift() : script[0];
        }
        return this.values.get(key);
    }

    readGrid(address: string): unknown[][] {
        const { start, end } = fakeRangeRefs(address);
        const grid: unknown[][] = [];
        for (let row = start.row; row <= end.row; row++) {
            const out: unknown[] = [];
            for (let col = start.col; col <= end.col; col++) {
                out.push(this.values.get(fakeKey({ row, col })));
            }
            grid.push(out);
        }
        return grid;
    }

    readFormulas(address: string): string[][] {
        if (this.formulasOverride !== null) {
            return this.formulasOverride;
        }
        const { start, end } = fakeRangeRefs(address);
        const grid: string[][] = [];
        for (let row = start.row; row <= end.row; row++) {
            const out: string[] = [];
            for (let col = start.col; col <= end.col; col++) {
                out.push(this.formulas.get(fakeKey({ row, col })) ?? '');
            }
            grid.push(out);
        }
        return grid;
    }

    writeGrid(address: string, matrix: unknown[][]): void {
        this.setValuesCalls.push({ address, matrix });
        if (this.throwOnSetValues !== null) {
            throw this.throwOnSetValues;
        }
        const { start } = fakeRangeRefs(address);
        matrix.forEach((rowValues, r) => {
            rowValues.forEach((value, c) => {
                this.values.set(fakeKey({ row: start.row + r, col: start.col + c }), value);
            });
        });
    }

    writeSingle(address: string, value: unknown): void {
        this.setValueCalls.push({ address, value });
        const key = fakeKey(fakeCellRef(address));
        if (typeof value === 'string') {
            this.formulas.set(key, value);
        } else if (
            typeof value === 'object' &&
            value !== null &&
            (value as { v?: unknown }).v === null &&
            (value as { f?: unknown }).f === null
        ) {
            this.values.delete(key);
            this.formulas.delete(key);
        } else {
            this.values.set(key, value);
        }
    }

    /** How many times getRawValue was called on one cell. */
    readsOf(ref: CellRef): number {
        const key = fakeKey(ref);
        return this.readLog.filter((entry) => entry === key).length;
    }
}

const B1 = { row: 0, col: 1 };
const A1A2 = { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } };

describe('SolverModel — reads and writes', () => {
    it('cancel is harmless when called twice', () => {
        const model = new FakeSheet().asModel();
        model.cancel();
        model.cancel();
    });

    it('readCell passes numbers through (including 0 and negatives) and maps anything else to null', () => {
        const sheet = new FakeSheet({
            A1: { v: 0 },
            A2: { v: -3.5 },
            B1: { v: 'text' },
            B2: { v: true },
            C1: { v: null },
        });
        const model = sheet.asModel();
        expect(model.readCell({ row: 0, col: 0 })).toBe(0);
        expect(model.readCell({ row: 1, col: 0 })).toBe(-3.5);
        expect(model.readCell({ row: 0, col: 1 })).toBeNull();
        expect(model.readCell({ row: 1, col: 1 })).toBeNull();
        expect(model.readCell({ row: 0, col: 2 })).toBeNull();
        // A cell that was never set: getRawValue is undefined, not a number.
        expect(model.readCell({ row: 5, col: 5 })).toBeNull();
    });

    it('readRange maps row-major and coerces only the non-constants to null', () => {
        const sheet = new FakeSheet({
            A1: { v: 1 },
            B1: { v: 'x' },
            A2: { v: true },
        });
        const model = sheet.asModel();
        // B2 was never set (undefined) -> null; the string and boolean
        // are real constants and survive, for Restore.
        expect(
            model.readRange({ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }),
        ).toEqual([
            [1, 'x'],
            [true, null],
        ]);
    });

    it('readFormulas passes the sheet grid through unchanged', () => {
        const sheet = new FakeSheet({ A1: { f: '=SUM(B1:B2)' }, B1: { f: '' } });
        const model = sheet.asModel();
        expect(model.readFormulas({ start: { row: 0, col: 0 }, end: { row: 0, col: 1 } })).toEqual([
            ['=SUM(B1:B2)', ''],
        ]);
    });

    it('writeValues throws when the vector does not match the range size', () => {
        const model = new FakeSheet().asModel();
        expect(() => model.writeValues(A1A2, [1])).toThrow('does not match');
        expect(() => model.writeValues(A1A2, [1, 2, 3])).toThrow('does not match');
        expect(() => model.writeValues(A1A2, [])).toThrow('does not match');
    });

    it('writeValues reshapes row-major and writes with a single setValues call', () => {
        const sheet = new FakeSheet();
        const model = sheet.asModel();
        model.writeValues({ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }, [1, 2, 3, 4]);
        expect(sheet.setValuesCalls).toEqual([{ address: 'A1:B2', matrix: [[1, 2], [3, 4]] }]);
        // The values actually landed, row-major.
        expect(model.readRange({ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } })).toEqual([
            [1, 2],
            [3, 4],
        ]);
    });

    it('writeValues handles 1xN, Nx1, and 1x1 ranges', () => {
        const sheet = new FakeSheet();
        const model = sheet.asModel();
        model.writeValues({ start: { row: 0, col: 0 }, end: { row: 0, col: 2 } }, [1, 2, 3]);
        expect(sheet.setValuesCalls[0]).toEqual({ address: 'A1:C1', matrix: [[1, 2, 3]] });
        model.writeValues({ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }, [4, 5, 6]);
        expect(sheet.setValuesCalls[1]).toEqual({ address: 'A1:A3', matrix: [[4], [5], [6]] });
        model.writeValues({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, [7]);
        expect(sheet.setValuesCalls[2]).toEqual({ address: 'A1', matrix: [[7]] });
        expect(sheet.setValuesCalls).toHaveLength(3);
    });

    it("readOriginals keeps formulas, turns '' into null, and tolerates a ragged formula grid", () => {
        const sheet = new FakeSheet({
            A1: { v: 5, f: '=B1*2' },
            B1: { v: 0 },
            A2: { v: 'text' },
        });
        const model = sheet.asModel();
        expect(
            model.readOriginals({ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }),
        ).toEqual([
            [
                { formula: '=B1*2', value: 5 },
                { formula: null, value: 0 },
            ],
            [
                { formula: null, value: 'text' },
                { formula: null, value: null },
            ],
        ]);
        // A formula grid with a missing row: the missing row reads as ''.
        sheet.formulasOverride = [['=F1']];
        expect(model.readOriginals(A1A2)).toEqual([
            [{ formula: '=F1', value: 5 }],
            [{ formula: null, value: 'text' }],
        ]);
    });

    it('writeOriginals restores formulas, falsy values, and empty cells, in row-major order', () => {
        const sheet = new FakeSheet();
        const model = sheet.asModel();
        const originals: OriginalCell[][] = [
            [
                { formula: '=X', value: 1 },
                { formula: null, value: 0 },
            ],
            [
                { formula: null, value: false },
                { formula: null, value: null },
            ],
        ];
        model.writeOriginals(
            { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
            originals,
        );
        expect(sheet.setValueCalls).toEqual([
            // A formula wins over the value when both are present.
            { address: 'A1', value: '=X' },
            // Falsy values are still values: 0 and false are written.
            { address: 'B1', value: 0 },
            { address: 'A2', value: false },
            // Both null: the explicit clear object.
            { address: 'B2', value: { v: null, f: null, p: null } },
        ]);
    });

    it('writeOriginals skips a missing original instead of clearing the cell', () => {
        const sheet = new FakeSheet();
        const model = sheet.asModel();
        model.writeOriginals(
            { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
            [[{ formula: null, value: 1 }]],
        );
        expect(sheet.setValueCalls).toEqual([{ address: 'A1', value: 1 }]);
    });

    it('projector() reads the left-side formulas and delegates to the pure projector', () => {
        const sheet = new FakeSheet({ C1: { f: '=SUM(A1:A2)' } });
        const model = sheet.asModel();
        const project = model.projector(A1A2, [
            parseConstraint('C1', '<=', '1') as SolverConstraint,
        ]);
        expect(project([0.6, 0.6])).toEqual([0.5, 0.5]);
    });

    it("projector() treats an empty formula as no formula ('' -> null)", () => {
        const sheet = new FakeSheet({ C1: { v: 1 } });
        const model = sheet.asModel();
        const project = model.projector(A1A2, [
            parseConstraint('C1', '<=', '1') as SolverConstraint,
        ]);
        expect(project([0.6, 0.6])).toEqual([0.6, 0.6]);
    });
});

describe('SolverModel.settle', () => {
    it('returns after the first two agreeing reads when there was no previous value', async () => {
        const sheet = new FakeSheet({ B1: { v: 7 } });
        const model = sheet.asModel();
        await model.settle(B1, null);
        // Two reads, one attempt: previous === null counts as moved.
        expect(sheet.readsOf(B1)).toBe(2);
    });

    it('returns after the first two agreeing reads when the value moves away on the first read', async () => {
        const sheet = new FakeSheet();
        sheet.scripts.set('0,1', [5, 5, 5]);
        const model = sheet.asModel();
        await model.settle(B1, 0);
        expect(sheet.readsOf(B1)).toBe(2);
    });

    it('returns after the next attempt when the value moves only on the second read', async () => {
        const sheet = new FakeSheet();
        sheet.scripts.set('0,1', [0, 5, 5, 5]);
        const model = sheet.asModel();
        await model.settle(B1, 0);
        // Attempt 0 reads (0, 5): moved, but not yet stable. Attempt 1
        // reads (5, 5): moved and stable.
        expect(sheet.readsOf(B1)).toBe(4);
    });

    it('returns silently when the value keeps changing through all ten attempts', async () => {
        const sheet = new FakeSheet();
        sheet.scripts.set(
            '0,1',
            Array.from({ length: 20 }, (_, i) => i + 1),
        );
        const model = sheet.asModel();
        await model.settle(B1, 0);
        expect(sheet.readsOf(B1)).toBe(20);
    });

    it('accepts an unmoved value at attempt 4, not before (two reads per attempt)', async () => {
        const sheet = new FakeSheet({ B1: { v: 0 } });
        const model = sheet.asModel();
        await model.settle(B1, 0);
        // Attempts 0-4, two reads each: 10 reads. Accepting at
        // attempt 3 would have stopped at 8.
        expect(sheet.readsOf(B1)).toBe(10);
    });

    it('accepts at attempt 3 once a moved value holds still — the boundary is the move, not the attempt', async () => {
        const sheet = new FakeSheet();
        sheet.scripts.set('0,1', [0, 0, 0, 0, 0, 0, 5, 5]);
        const model = sheet.asModel();
        await model.settle(B1, 0);
        // Attempts 0-2 read 0s; attempt 3 reads (5, 5): moved and
        // stable, so it returns after 8 reads, before attempt 4.
        expect(sheet.readsOf(B1)).toBe(8);
    });

    it('treats moving away and then returning to the previous value as moved, and still waits for stability', async () => {
        const sheet = new FakeSheet();
        sheet.scripts.set('0,1', [5, 0, 0, 0]);
        const model = sheet.asModel();
        await model.settle(B1, 0);
        // Attempt 0 reads (5, 0): the value moved away, then came
        // back — `moved` stays true, so the attempt-4 acceptance for
        // unmoved values does not apply. Attempt 1 reads (0, 0):
        // moved and stable.
        expect(sheet.readsOf(B1)).toBe(4);
    });

    it('waits until the value moves, even after several unmoved attempts', async () => {
        const sheet = new FakeSheet();
        sheet.scripts.set('0,1', [0, 0, 0, 0, 0, 0, 7, 7]);
        const model = sheet.asModel();
        await model.settle(B1, 0);
        // Attempts 0-2 read 0s; attempt 3 reads (7, 7).
        expect(sheet.readsOf(B1)).toBe(8);
    });
});

describe('SolverModel.evaluate', () => {
    /** Objective B1 reads 1 before the write, then 2 and holds. */
    function movingSheet(extra: Record<string, FakeCellInit> = {}): FakeSheet {
        const sheet = new FakeSheet({ B1: { v: 1 }, ...extra });
        sheet.scripts.set('0,1', [1, 2, 2, 2]);
        return sheet;
    }

    it('refuses to write when cancelled at entry, and returns zero violations per constraint', async () => {
        const sheet = new FakeSheet({ B1: { v: 1 }, C1: { v: 3 } });
        const model = sheet.asModel();
        model.cancel();
        model.cancel();
        const constraints = [
            parseConstraint('C1', '>=', '1') as SolverConstraint,
            parseConstraint('C1', '<=', '5') as SolverConstraint,
        ];
        expect(await model.evaluate(B1, A1A2, [0.5, 0.5], constraints)).toEqual({
            objective: null,
            violations: [0, 0],
        });
        // No write, and no reads at all — it returns before touching the sheet.
        expect(sheet.setValuesCalls).toHaveLength(0);
        expect(sheet.readLog).toHaveLength(0);
    });

    it('returns an empty violation list when cancelled with zero constraints', async () => {
        const model = new FakeSheet().asModel();
        model.cancel();
        expect(await model.evaluate(B1, A1A2, [0.5, 0.5], [])).toEqual({
            objective: null,
            violations: [],
        });
    });

    it('lets an in-flight evaluation finish, then refuses the next one', async () => {
        const sheet = movingSheet({ C1: { v: 3 } });
        const model = sheet.asModel();
        const constraints = [parseConstraint('C1', '>=', '1') as SolverConstraint];
        const inFlight = model.evaluate(B1, A1A2, [0.5, 0.5], constraints);
        // Cancel lands while the first evaluation is settling.
        model.cancel();
        expect(await inFlight).toEqual({ objective: 2, violations: [0] });
        expect(await model.evaluate(B1, A1A2, [0.5, 0.5], constraints)).toEqual({
            objective: null,
            violations: [0],
        });
        // Only the in-flight evaluation wrote.
        expect(sheet.setValuesCalls).toHaveLength(1);
    });

    it('reads the objective before the write and uses it as the settle baseline', async () => {
        const sheet = movingSheet();
        const model = sheet.asModel();
        const result = await model.evaluate(B1, A1A2, [0.5, 0.5], []);
        expect(result.objective).toBe(2);
        // Pre-write read (1) + settle reads (2: moved to 2, held) +
        // the final values read (1).
        expect(sheet.readsOf(B1)).toBe(4);
    });

    it('waits out the full unmoved acceptance when the objective never moves', async () => {
        const sheet = new FakeSheet({ B1: { v: 3 } });
        const model = sheet.asModel();
        expect(await model.evaluate(B1, A1A2, [0.5, 0.5], [])).toEqual({
            objective: 3,
            violations: [],
        });
        // Pre-write read (1) + settle reads (10: accepted at attempt 4)
        // + the final values read (1).
        expect(sheet.readsOf(B1)).toBe(12);
    });

    it('lets a write failure propagate', async () => {
        const sheet = movingSheet();
        sheet.throwOnSetValues = new Error('sheet write failed');
        const model = sheet.asModel();
        await expect(model.evaluate(B1, A1A2, [0.5, 0.5], [])).rejects.toThrow(
            'sheet write failed',
        );
    });

    it('lets a trial-size mismatch propagate from writeValues', async () => {
        const model = new FakeSheet({ B1: { v: 1 } }).asModel();
        await expect(model.evaluate(B1, A1A2, [0.5], [])).rejects.toThrow('does not match');
    });

    it('reads the objective once per use, but stores it once (objective also a constraint side)', async () => {
        // B1 is both the objective and the left side of the constraint.
        // The values Map holds it under one key, so the objective and
        // the violation are computed from the same stored value — but
        // note the reads are NOT deduped: the loop reads B1 once as the
        // objective and once as the constraint side (pre-write 1 +
        // settle 2 + values-loop 2 = 5 reads). Pinned as-is; deduping
        // the `needed` list would be a separate change.
        const sheet = movingSheet();
        const model = sheet.asModel();
        const result = await model.evaluate(
            B1,
            A1A2,
            [0.5, 0.5],
            [parseConstraint('B1', '>=', '3') as SolverConstraint],
        );
        expect(result).toEqual({ objective: 2, violations: [1] });
        expect(sheet.readsOf(B1)).toBe(5);
    });

    it('returns a null objective when the objective cell stays empty', async () => {
        const sheet = new FakeSheet({ C1: { v: 5 } });
        const model = sheet.asModel();
        expect(
            await model.evaluate(B1, A1A2, [0.5, 0.5], [
                parseConstraint('C1', '>=', '0') as SolverConstraint,
            ]),
        ).toEqual({ objective: null, violations: [0] });
    });

    it('computes one violation per left cell, per operator', async () => {
        const sheet = new FakeSheet({ B1: { v: 2 }, D1: { v: 1 }, D2: { v: 5 } });
        const model = sheet.asModel();
        const left = { start: { row: 0, col: 3 }, end: { row: 1, col: 3 } };
        const check = async (operator: string) =>
            (
                await model.evaluate(B1, A1A2, [0.5, 0.5], [
                    { left, operator: operator as '>=' | '<=' | '=', right: { kind: 'number', value: 3 } },
                ])
            ).violations;
        // '>=' charges right - left; '<=' charges left - right; '=' charges |left - right|.
        expect(await check('>=')).toEqual([2, 0]);
        expect(await check('<=')).toEqual([0, 2]);
        expect(await check('=')).toEqual([2, 2]);
    });

    it('charges zero for satisfied cells and for exact boundaries', async () => {
        const sheet = new FakeSheet({ B1: { v: 2 }, D1: { v: 3 }, D2: { v: 3 } });
        const model = sheet.asModel();
        const left = { start: { row: 0, col: 3 }, end: { row: 1, col: 3 } };
        for (const operator of ['>=', '<=', '='] as const) {
            const result = await model.evaluate(B1, A1A2, [0.5, 0.5], [
                { left, operator, right: { kind: 'number', value: 3 } },
            ]);
            expect(result.violations).toEqual([0, 0]);
        }
    });

    it('charges the maximum violation per cell for a null left or right side', async () => {
        const max = CONFIG.SOLVER_MAX_VIOLATION;
        // D1 is empty (null), D2 is 5: mixed null and satisfied.
        const sheet = new FakeSheet({ B1: { v: 2 }, D2: { v: 5 } });
        const model = sheet.asModel();
        const left = { start: { row: 0, col: 3 }, end: { row: 1, col: 3 } };
        const result = await model.evaluate(B1, A1A2, [0.5, 0.5], [
            { left, operator: '>=', right: { kind: 'number', value: 3 } },
        ]);
        expect(result.violations).toEqual([max, 0]);
        // Right side as a cell that is empty: every left cell is maximally violated.
        const sheet2 = new FakeSheet({ B1: { v: 2 }, D1: { v: 5 } });
        const model2 = sheet2.asModel();
        const result2 = await model2.evaluate(B1, A1A2, [0.5, 0.5], [
            parseConstraint('D1', '>=', 'E1') as SolverConstraint,
        ]);
        expect(result2.violations).toEqual([max]);
    });

    it('reads a cell right side, including a null one', async () => {
        const max = CONFIG.SOLVER_MAX_VIOLATION;
        const sheet = new FakeSheet({ B1: { v: 2 }, D1: { v: 3 }, E1: { v: 4 } });
        const model = sheet.asModel();
        const violated = await model.evaluate(B1, A1A2, [0.5, 0.5], [
            parseConstraint('D1', '>=', 'E1') as SolverConstraint,
        ]);
        expect(violated.violations).toEqual([1]);
        // The right cell now holds a smaller number: satisfied.
        const sheet2 = new FakeSheet({ B1: { v: 2 }, D1: { v: 3 }, E1: { v: 2 } });
        const satisfied = await sheet2.asModel().evaluate(B1, A1A2, [0.5, 0.5], [
            parseConstraint('D1', '>=', 'E1') as SolverConstraint,
        ]);
        expect(satisfied.violations).toEqual([0]);
        // The right cell is empty: maximum violation.
        const sheet3 = new FakeSheet({ B1: { v: 2 }, D1: { v: 3 } });
        const empty = await sheet3.asModel().evaluate(B1, A1A2, [0.5, 0.5], [
            parseConstraint('D1', '>=', 'E1') as SolverConstraint,
        ]);
        expect(empty.violations).toEqual([max]);
    });

    it('returns an empty violation list with no constraints', async () => {
        const sheet = movingSheet();
        const model = sheet.asModel();
        expect(await model.evaluate(B1, A1A2, [0.5, 0.5], [])).toEqual({
            objective: 2,
            violations: [],
        });
    });
});
