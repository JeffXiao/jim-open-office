/**
 * Unit tests for Solver parameter persistence (src/solver/params.ts):
 * the write side that turns the dialog's parameters into Excel's hidden
 * solver_* defined names, and the validation of parameters read back
 * from a file. The key property is the round-trip: names written here
 * must be exactly what extractSolverParams (src/importer.ts) reads
 * back — including through a real SheetJS write + read, the way an
 * saved .xlsx file travels.
 */
import { describe, expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { extractSolverParams } from '../../src/importer';
import { CONFIG } from '../../src/config';
import {
    solverParamsHasContent,
    solverParamsToDefinedNames,
    validateStoredSolverParams,
    type SolverParams,
} from '../../src/solver/params';

/** Jeff's model: maximize BM60, changing BM31:BM49, three constraints. */
function jeffsParams(): SolverParams {
    return {
        objective: 'BM60',
        goal: 'max',
        targetValue: '',
        changing: 'BM31:BM49',
        nonNegative: true,
        method: 'grg',
        constraints: [
            { left: 'BM31:BM49', operator: '>=', right: '0' },
            { left: 'BM50', operator: '<=', right: '1' },
            { left: 'BM56', operator: '<=', right: '0.2' },
        ],
    };
}

/** A SheetJS workbook whose defined names are the ones the writer made. */
function workbookWithNames(names: XLSX.DefinedName[], firstSheet = 'Sheet1'): XLSX.WorkBook {
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([[0]]), firstSheet);
    workbook.Workbook = { Names: names };
    return workbook;
}

/** Write the names into a real .xlsx buffer and read them back. */
function roundTripNames(names: XLSX.DefinedName[], firstSheet = 'Sheet1'): XLSX.WorkBook {
    const written = XLSX.write(workbookWithNames(names, firstSheet), {
        type: 'buffer',
        bookType: 'xlsx',
    });
    return XLSX.read(written, { type: 'buffer' });
}

describe('solverParamsToDefinedNames', () => {
    it('writes Jeff’s model as the hidden solver_* names', () => {
        const names = solverParamsToDefinedNames(jeffsParams(), 'Sheet1');
        const byName = new Map(names.map((entry) => [entry.Name, entry.Ref]));
        expect(byName.get('solver_opt')).toBe('Sheet1!$BM$60');
        expect(byName.get('solver_adj')).toBe('Sheet1!$BM$31:$BM$49');
        expect(byName.get('solver_typ')).toBe('1');
        expect(byName.get('solver_val')).toBe('0');
        expect(byName.get('solver_num')).toBe('3');
        expect(byName.get('solver_lhs1')).toBe('Sheet1!$BM$31:$BM$49');
        expect(byName.get('solver_rel1')).toBe('3');
        expect(byName.get('solver_rhs1')).toBe('0');
        expect(byName.get('solver_lhs2')).toBe('Sheet1!$BM$50');
        expect(byName.get('solver_rel2')).toBe('1');
        expect(byName.get('solver_rhs2')).toBe('1');
        expect(byName.get('solver_lhs3')).toBe('Sheet1!$BM$56');
        expect(byName.get('solver_rel3')).toBe('1');
        expect(byName.get('solver_rhs3')).toBe('0.2');
        expect(byName.get('solver_neg')).toBe('1');
        expect(byName.get('solver_eng')).toBe('1');
        expect(names.every((entry) => entry.Hidden === true)).toBe(true);
    });

    it('round-trips through the importer, unchanged', () => {
        const params = jeffsParams();
        const names = solverParamsToDefinedNames(params, 'Sheet1');
        expect(extractSolverParams(workbookWithNames(names))).toEqual(params);
    });

    it('round-trips through a real .xlsx write and read, unchanged', () => {
        const params = jeffsParams();
        const names = solverParamsToDefinedNames(params, 'Sheet1');
        expect(extractSolverParams(roundTripNames(names))).toEqual(params);
    });

    it('round-trips a Value Of goal with a target and a cell right side', () => {
        const params: SolverParams = {
            objective: 'B1',
            goal: 'value',
            targetValue: '0.5',
            changing: 'A1:A2',
            nonNegative: false,
            method: 'simplex',
            constraints: [{ left: 'C1', operator: '=', right: 'D1' }],
        };
        const names = solverParamsToDefinedNames(params, 'Sheet1');
        expect(extractSolverParams(roundTripNames(names))).toEqual(params);
    });

    it('quotes a sheet name with a space, and the importer still reads it', () => {
        const params = jeffsParams();
        const names = solverParamsToDefinedNames(params, 'My Sheet');
        expect(names.find((entry) => entry.Name === 'solver_opt')?.Ref).toBe(
            "'My Sheet'!$BM$60",
        );
        expect(extractSolverParams(workbookWithNames(names, 'My Sheet'))).toEqual(params);
    });

    it('writes no names when the objective or the changing range does not parse', () => {
        const noObjective: SolverParams = { ...jeffsParams(), objective: '' };
        expect(solverParamsToDefinedNames(noObjective, 'Sheet1')).toEqual([]);
        const noChanging: SolverParams = { ...jeffsParams(), changing: 'not a range' };
        expect(solverParamsToDefinedNames(noChanging, 'Sheet1')).toEqual([]);
        const rangeObjective: SolverParams = { ...jeffsParams(), objective: 'A1:A2' };
        expect(solverParamsToDefinedNames(rangeObjective, 'Sheet1')).toEqual([]);
    });

    it('skips a constraint that does not parse and counts only the written ones', () => {
        const params: SolverParams = {
            ...jeffsParams(),
            constraints: [
                { left: 'BM31:BM49', operator: '>=', right: '0' },
                { left: 'nonsense', operator: '<=', right: '1' },
                { left: 'BM50', operator: '<=', right: '1' },
            ],
        };
        const names = solverParamsToDefinedNames(params, 'Sheet1');
        const byName = new Map(names.map((entry) => [entry.Name, entry.Ref]));
        expect(byName.get('solver_num')).toBe('2');
        expect(byName.get('solver_lhs2')).toBe('Sheet1!$BM$50');
        expect(extractSolverParams(workbookWithNames(names))).toEqual({
            ...params,
            constraints: [
                { left: 'BM31:BM49', operator: '>=', right: '0' },
                { left: 'BM50', operator: '<=', right: '1' },
            ],
        });
    });

    it('maps an unknown method to GRG, like the importer does', () => {
        const params: SolverParams = { ...jeffsParams(), method: 'quantum' };
        const names = solverParamsToDefinedNames(params, 'Sheet1');
        const byName = new Map(names.map((entry) => [entry.Name, entry.Ref]));
        expect(byName.get('solver_eng')).toBe('1');
    });

    it('writes no names for an invalid goal', () => {
        const params = { ...jeffsParams(), goal: 'sideways' } as unknown as SolverParams;
        expect(solverParamsToDefinedNames(params, 'Sheet1')).toEqual([]);
    });

    it('writes 0 for a Value Of target that is not a finite number', () => {
        const solverVal = (targetValue: string) => {
            const params: SolverParams = {
                ...jeffsParams(),
                goal: 'value',
                targetValue,
            };
            const names = solverParamsToDefinedNames(params, 'Sheet1');
            return new Map(names.map((entry) => [entry.Name, entry.Ref])).get('solver_val');
        };
        expect(solverVal('abc')).toBe('0');
        expect(solverVal('Infinity')).toBe('0');
    });

    it("normalises the target value ('2.50' → '2.5')", () => {
        const solverVal = (targetValue: string) => {
            const params: SolverParams = {
                ...jeffsParams(),
                goal: 'value',
                targetValue,
            };
            const names = solverParamsToDefinedNames(params, 'Sheet1');
            return new Map(names.map((entry) => [entry.Name, entry.Ref])).get('solver_val');
        };
        expect(solverVal('2.50')).toBe('2.5');
        expect(solverVal('0.50')).toBe('0.5');
    });

    it('writes solver_num 0 when there are no constraints', () => {
        const names = solverParamsToDefinedNames(
            { ...jeffsParams(), constraints: [] },
            'Sheet1',
        );
        const byName = new Map(names.map((entry) => [entry.Name, entry.Ref]));
        expect(byName.get('solver_num')).toBe('0');
        expect(names.some((entry) => entry.Name.startsWith('solver_lhs'))).toBe(false);
    });

    it('truncates to the first 100 constraints', () => {
        const params: SolverParams = {
            ...jeffsParams(),
            constraints: Array.from({ length: 101 }, (_, index) => ({
                left: `A${index + 1}`,
                operator: '<=',
                right: '1',
            })),
        };
        const names = solverParamsToDefinedNames(params, 'Sheet1');
        const byName = new Map(names.map((entry) => [entry.Name, entry.Ref]));
        expect(byName.get('solver_num')).toBe('100');
        expect(byName.get('solver_lhs100')).toBe('Sheet1!$A$100');
        expect(byName.has('solver_lhs101')).toBe(false);
    });

    it('skips a left side over 1000 cells but keeps exactly 1000', () => {
        const params: SolverParams = {
            ...jeffsParams(),
            constraints: [
                { left: 'A1:A1001', operator: '<=', right: '1' },
                { left: 'A1:A1000', operator: '<=', right: '1' },
            ],
        };
        const names = solverParamsToDefinedNames(params, 'Sheet1');
        const byName = new Map(names.map((entry) => [entry.Name, entry.Ref]));
        expect(byName.get('solver_num')).toBe('1');
        expect(byName.get('solver_lhs1')).toBe('Sheet1!$A$1:$A$1000');
    });

    it('writes a cell right side as a sheet ref', () => {
        const params: SolverParams = {
            ...jeffsParams(),
            constraints: [{ left: 'C1', operator: '=', right: 'D1' }],
        };
        const names = solverParamsToDefinedNames(params, 'Sheet1');
        const byName = new Map(names.map((entry) => [entry.Name, entry.Ref]));
        expect(byName.get('solver_rhs1')).toBe('Sheet1!$D$1');
    });

    it('writes Evolutionary as eng 3 and non-negative off as neg 0', () => {
        const params: SolverParams = {
            ...jeffsParams(),
            method: 'evolutionary',
            nonNegative: false,
        };
        const names = solverParamsToDefinedNames(params, 'Sheet1');
        const byName = new Map(names.map((entry) => [entry.Name, entry.Ref]));
        expect(byName.get('solver_eng')).toBe('3');
        expect(byName.get('solver_neg')).toBe('0');
    });

    it('emits names in a fixed order', () => {
        const names = solverParamsToDefinedNames(jeffsParams(), 'Sheet1');
        expect(names.map((entry) => entry.Name)).toEqual([
            'solver_opt',
            'solver_adj',
            'solver_typ',
            'solver_val',
            'solver_num',
            'solver_lhs1',
            'solver_rel1',
            'solver_rhs1',
            'solver_lhs2',
            'solver_rel2',
            'solver_rhs2',
            'solver_lhs3',
            'solver_rel3',
            'solver_rhs3',
            'solver_neg',
            'solver_eng',
        ]);
    });

    it('quotes a digit-start sheet name', () => {
        const names = solverParamsToDefinedNames(jeffsParams(), '1Sheet');
        expect(names.find((entry) => entry.Name === 'solver_opt')?.Ref).toBe(
            "'1Sheet'!$BM$60",
        );
    });

    it('doubles an apostrophe in a sheet name', () => {
        const names = solverParamsToDefinedNames(jeffsParams(), "O'Brien");
        expect(names.find((entry) => entry.Name === 'solver_opt')?.Ref).toBe(
            "'O''Brien'!$BM$60",
        );
    });

    it('quotes sheet names with other non-identifier characters', () => {
        const optRef = (sheetName: string) =>
            solverParamsToDefinedNames(jeffsParams(), sheetName).find(
                (entry) => entry.Name === 'solver_opt',
            )?.Ref;
        expect(optRef('Data-1')).toBe("'Data-1'!$BM$60");
        expect(optRef('A/B')).toBe("'A/B'!$BM$60");
    });

    it('quotes an empty sheet name and leaves a dotted name unquoted', () => {
        const optRef = (sheetName: string) =>
            solverParamsToDefinedNames(jeffsParams(), sheetName).find(
                (entry) => entry.Name === 'solver_opt',
            )?.Ref;
        expect(optRef('')).toBe("''!$BM$60");
        expect(optRef('Sheet.1')).toBe('Sheet.1!$BM$60');
    });
});

describe('validateStoredSolverParams', () => {
    it('passes valid parameters through unchanged', () => {
        expect(validateStoredSolverParams(jeffsParams())).toEqual(jeffsParams());
    });

    it('keeps a half-filled form (empty objective and changing)', () => {
        const half: SolverParams = {
            objective: '',
            goal: 'max',
            targetValue: '',
            changing: '',
            nonNegative: true,
            method: 'grg',
            constraints: [],
        };
        expect(validateStoredSolverParams(half)).toEqual(half);
    });

    it('rejects non-objects and wrongly typed fields', () => {
        expect(validateStoredSolverParams(null)).toBeNull();
        expect(validateStoredSolverParams('BM60')).toBeNull();
        expect(validateStoredSolverParams([])).toBeNull();
        expect(validateStoredSolverParams({ ...jeffsParams(), goal: 'sideways' })).toBeNull();
        expect(validateStoredSolverParams({ ...jeffsParams(), nonNegative: 'yes' })).toBeNull();
        expect(validateStoredSolverParams({ ...jeffsParams(), constraints: 'none' })).toBeNull();
        const { objective, ...missing } = jeffsParams();
        void objective;
        expect(validateStoredSolverParams(missing)).toBeNull();
    });

    it('rejects more constraints than the solver allows', () => {
        const tooMany: SolverParams = {
            ...jeffsParams(),
            constraints: Array.from({ length: CONFIG.SOLVER_MAX_CONSTRAINTS + 1 }, () => ({
                left: 'A1',
                operator: '<=',
                right: '1',
            })),
        };
        expect(validateStoredSolverParams(tooMany)).toBeNull();
    });

    it('drops a constraint that does not parse and keeps the rest', () => {
        const stored = {
            ...jeffsParams(),
            constraints: [
                { left: 'BM31:BM49', operator: '>=', right: '0' },
                { left: 'nonsense', operator: '<=', right: '1' },
            ],
        };
        expect(validateStoredSolverParams(stored)).toEqual({
            ...jeffsParams(),
            constraints: [{ left: 'BM31:BM49', operator: '>=', right: '0' }],
        });
    });

    it('coerces an unknown method to GRG', () => {
        expect(
            validateStoredSolverParams({ ...jeffsParams(), method: 'quantum' }),
        ).toEqual({ ...jeffsParams(), method: 'grg' });
    });

    it('rejects a non-string or missing changing, targetValue, method, nonNegative, or constraints', () => {
        expect(validateStoredSolverParams({ ...jeffsParams(), changing: 42 })).toBeNull();
        expect(validateStoredSolverParams({ ...jeffsParams(), targetValue: 42 })).toBeNull();
        expect(validateStoredSolverParams({ ...jeffsParams(), method: 42 })).toBeNull();
        expect(validateStoredSolverParams({ ...jeffsParams(), objective: 42 })).toBeNull();
        expect(
            validateStoredSolverParams({ ...jeffsParams(), nonNegative: 'yes' }),
        ).toBeNull();
        const { changing, ...noChanging } = jeffsParams();
        void changing;
        expect(validateStoredSolverParams(noChanging)).toBeNull();
        const { targetValue, ...noTarget } = jeffsParams();
        void targetValue;
        expect(validateStoredSolverParams(noTarget)).toBeNull();
        const { method, ...noMethod } = jeffsParams();
        void method;
        expect(validateStoredSolverParams(noMethod)).toBeNull();
        const { nonNegative, ...noNeg } = jeffsParams();
        void nonNegative;
        expect(validateStoredSolverParams(noNeg)).toBeNull();
        const { constraints, ...noConstraints } = jeffsParams();
        void constraints;
        expect(validateStoredSolverParams(noConstraints)).toBeNull();
    });

    it('rejects non-record top-level values', () => {
        expect(validateStoredSolverParams(42)).toBeNull();
        expect(validateStoredSolverParams(true)).toBeNull();
        expect(validateStoredSolverParams(undefined)).toBeNull();
        expect(validateStoredSolverParams(() => ({}))).toBeNull();
    });

    it('drops extra unknown fields', () => {
        const result = validateStoredSolverParams({
            ...jeffsParams(),
            extra: 'x',
            count: 3,
        });
        expect(result).not.toBeNull();
        expect(result).toEqual(jeffsParams());
        expect('extra' in (result ?? {})).toBe(false);
    });

    it('accepts exactly 100 constraints', () => {
        const stored: SolverParams = {
            ...jeffsParams(),
            constraints: Array.from(
                { length: CONFIG.SOLVER_MAX_CONSTRAINTS },
                (_, index) => ({
                    left: `A${index + 1}`,
                    operator: '<=',
                    right: '1',
                }),
            ),
        };
        expect(validateStoredSolverParams(stored)?.constraints).toHaveLength(100);
    });

    it('skips non-record constraint entries', () => {
        const stored = {
            ...jeffsParams(),
            constraints: [
                null,
                'A1<=1',
                42,
                { left: 'C1', operator: '<=', right: '1' },
            ],
        };
        expect(validateStoredSolverParams(stored)).toEqual({
            ...jeffsParams(),
            constraints: [{ left: 'C1', operator: '<=', right: '1' }],
        });
    });

    it('skips constraint entries with missing or non-string fields', () => {
        const stored = {
            ...jeffsParams(),
            constraints: [
                { left: 'A1', operator: '<=', right: 1 },
                { operator: '<=', right: '1' },
                { left: 'A1', right: '1' },
                { left: 'C1', operator: '<=', right: '1' },
            ],
        };
        expect(validateStoredSolverParams(stored)).toEqual({
            ...jeffsParams(),
            constraints: [{ left: 'C1', operator: '<=', right: '1' }],
        });
    });

    it('keeps a cell right side and an = operator', () => {
        const stored = {
            ...jeffsParams(),
            constraints: [{ left: 'C1', operator: '=', right: 'D1' }],
        };
        expect(validateStoredSolverParams(stored)).toEqual({
            ...jeffsParams(),
            constraints: [{ left: 'C1', operator: '=', right: 'D1' }],
        });
    });

    it('drops a left side over 1000 cells but keeps exactly 1000', () => {
        const stored = {
            ...jeffsParams(),
            constraints: [
                { left: 'A1:A1001', operator: '<=', right: '1' },
                { left: 'A1:A1000', operator: '<=', right: '1' },
            ],
        };
        expect(validateStoredSolverParams(stored)).toEqual({
            ...jeffsParams(),
            constraints: [{ left: 'A1:A1000', operator: '<=', right: '1' }],
        });
    });

    it('preserves simplex and evolutionary methods', () => {
        expect(
            validateStoredSolverParams({ ...jeffsParams(), method: 'simplex' }),
        ).toMatchObject({ method: 'simplex' });
        expect(
            validateStoredSolverParams({ ...jeffsParams(), method: 'evolutionary' }),
        ).toMatchObject({ method: 'evolutionary' });
    });

    it('treats method names case-sensitively', () => {
        // 'SIMPLEX' is not the exact lowercase name, so it falls back to
        // GRG rather than being kept as simplex.
        expect(
            validateStoredSolverParams({ ...jeffsParams(), method: 'SIMPLEX' }),
        ).toMatchObject({ method: 'grg' });
        expect(
            validateStoredSolverParams({ ...jeffsParams(), method: 'Evolutionary' }),
        ).toMatchObject({ method: 'grg' });
    });

    it('does not validate the target value', () => {
        const stored: SolverParams = {
            ...jeffsParams(),
            goal: 'value',
            targetValue: 'abc',
        };
        expect(validateStoredSolverParams(stored)).toEqual(stored);
    });
});

describe('solverParamsHasContent', () => {
    const blank: SolverParams = {
        objective: '',
        goal: 'max',
        targetValue: '',
        changing: '',
        nonNegative: true,
        method: 'grg',
        constraints: [],
    };

    it('is false for null and for an untouched form', () => {
        expect(solverParamsHasContent(null)).toBe(false);
        expect(solverParamsHasContent(blank)).toBe(false);
        expect(solverParamsHasContent({ ...blank, objective: '   ' })).toBe(false);
    });

    it('is true when any field holds work', () => {
        expect(solverParamsHasContent({ ...blank, objective: 'B1' })).toBe(true);
        expect(solverParamsHasContent({ ...blank, changing: 'A1:A2' })).toBe(true);
        expect(solverParamsHasContent({ ...blank, targetValue: '0.5' })).toBe(true);
        expect(
            solverParamsHasContent({
                ...blank,
                constraints: [{ left: 'A1', operator: '>=', right: '0' }],
            }),
        ).toBe(true);
    });

    it('defaults alone (goal, method, non-negative) are not content', () => {
        expect(
            solverParamsHasContent({
                ...blank,
                goal: 'min',
                method: 'simplex',
                nonNegative: false,
            }),
        ).toBe(false);
    });
});

describe('validateStoredSolverParams string-length caps (file boundary)', () => {
    it('rejects over-long objective, changing, and target text', () => {
        const long = 'A'.repeat(CONFIG.SOLVER_MAX_PARAM_TEXT_LENGTH + 1);
        expect(validateStoredSolverParams({ ...jeffsParams(), objective: long })).toBeNull();
        expect(validateStoredSolverParams({ ...jeffsParams(), changing: long })).toBeNull();
        expect(
            validateStoredSolverParams({
                ...jeffsParams(),
                targetValue: '9'.repeat(CONFIG.SOLVER_MAX_TARGET_TEXT_LENGTH + 1),
            }),
        ).toBeNull();
    });

    it('drops a constraint with an over-long side, keeps the rest', () => {
        const long = 'A'.repeat(CONFIG.SOLVER_MAX_PARAM_TEXT_LENGTH + 1);
        const result = validateStoredSolverParams({
            ...jeffsParams(),
            constraints: [
                { left: long, operator: '>=', right: '0' },
                { left: 'BM31:BM49', operator: '>=', right: '0' },
            ],
        });
        expect(result?.constraints).toEqual([
            { left: 'BM31:BM49', operator: '>=', right: '0' },
        ]);
    });
});
