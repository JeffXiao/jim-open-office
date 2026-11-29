/**
 * Unit tests for Solver parameter persistence (src/solver/params.ts):
 * the write side that turns the dialog's parameters into Excel's hidden
 * solver_* defined names, and the validation of parameters read back
 * from storage. The key property is the round-trip: names written here
 * must be exactly what extractSolverParams (src/importer.ts) reads
 * back — including through a real SheetJS write + read, the way an
 * exported .xlsx file travels.
 */
import { describe, expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { extractSolverParams } from '../../src/importer';
import { CONFIG } from '../../src/config';
import {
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
});
