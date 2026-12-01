/**
 * Unit tests for named Solver models (src/solver/saved.ts): the
 * validation of a saved-models list read back from storage, and the
 * pure upsert / remove / find helpers the dialog uses.
 *
 * Cell references here are synthetic (A1, B2:B5) — never a real
 * workbook's model cells. "Sharpe" appears only as a saved-model
 * label, the example name from the request; no Solver template or
 * optimizer content belongs in the app.
 */
import { describe, expect, it } from 'vitest';
import { CONFIG } from '../../src/config';
import {
    findSavedSolver,
    removeSavedSolver,
    upsertSavedSolver,
    validateStoredSavedSolvers,
    type SavedSolver,
} from '../../src/solver/saved';
import type { SolverParams } from '../../src/solver/params';

/** A valid synthetic Solver setup: maximize A1 by changing B2:B5. */
function validParams(): SolverParams {
    return {
        objective: 'A1',
        goal: 'max',
        targetValue: '',
        changing: 'B2:B5',
        nonNegative: true,
        method: 'grg',
        constraints: [{ left: 'B2:B5', operator: '>=', right: '0' }],
    };
}

/** A second valid synthetic setup, different goal and cells. */
function otherParams(): SolverParams {
    return {
        objective: 'C1',
        goal: 'min',
        targetValue: '',
        changing: 'D2:D4',
        nonNegative: false,
        method: 'grg',
        constraints: [{ left: 'D2:D4', operator: '<=', right: '1' }],
    };
}

/** A list of `count` models named Model 1 … Model N (oldest first). */
function manyModels(count: number): SavedSolver[] {
    return Array.from({ length: count }, (_, index) => ({
        name: `Model ${index + 1}`,
        params: validParams(),
    }));
}

describe('validateStoredSavedSolvers', () => {
    it('returns [] for non-array input', () => {
        expect(validateStoredSavedSolvers(undefined)).toEqual([]);
        expect(validateStoredSavedSolvers(null)).toEqual([]);
        expect(validateStoredSavedSolvers('Sharpe')).toEqual([]);
        expect(validateStoredSavedSolvers(42)).toEqual([]);
        expect(validateStoredSavedSolvers({ name: 'Sharpe', params: validParams() })).toEqual([]);
    });

    it('returns [] for an empty array', () => {
        expect(validateStoredSavedSolvers([])).toEqual([]);
    });

    it('keeps a valid entry unchanged', () => {
        const params = validParams();
        expect(validateStoredSavedSolvers([{ name: 'Sharpe', params }])).toEqual([
            { name: 'Sharpe', params },
        ]);
    });

    it('trims the name', () => {
        expect(
            validateStoredSavedSolvers([{ name: '  Sharpe  ', params: validParams() }]),
        ).toEqual([{ name: 'Sharpe', params: validParams() }]);
    });

    it('drops non-object entries', () => {
        const params = validParams();
        expect(
            validateStoredSavedSolvers([
                'Sharpe',
                42,
                null,
                undefined,
                ['Sharpe', params],
                { name: 'Sharpe', params },
            ]),
        ).toEqual([{ name: 'Sharpe', params }]);
    });

    it('drops entries with a missing, non-string, empty, or blank name', () => {
        const params = validParams();
        expect(
            validateStoredSavedSolvers([
                { params },
                { name: 42, params },
                { name: '', params },
                { name: '   ', params },
                { name: null, params },
                { name: 'Sharpe', params },
            ]),
        ).toEqual([{ name: 'Sharpe', params }]);
    });

    it('drops entries whose name exceeds the length cap', () => {
        const params = validParams();
        const overlong = 'x'.repeat(CONFIG.SOLVER_MAX_SAVED_NAME_LENGTH + 1);
        const atCap = 'x'.repeat(CONFIG.SOLVER_MAX_SAVED_NAME_LENGTH);
        expect(
            validateStoredSavedSolvers([
                { name: overlong, params },
                { name: atCap, params },
            ]),
        ).toEqual([{ name: atCap, params }]);
    });

    it('drops entries whose params fail validation', () => {
        const params = validParams();
        expect(
            validateStoredSavedSolvers([
                // Wrong-typed objective: the whole entry is corrupt.
                { name: 'Bad', params: { ...params, objective: 42 } },
                // Unknown goal: corrupt.
                { name: 'Bad goal', params: { ...params, goal: 'sideways' } },
                // Constraints must be an array: corrupt.
                { name: 'Bad constraints', params: { ...params, constraints: 'none' } },
                // Params must be an object at all.
                { name: 'No params', params: null },
                { name: 'No params either' },
                { name: 'Sharpe', params },
            ]),
        ).toEqual([{ name: 'Sharpe', params }]);
    });

    it('keeps an entry whose constraints are all individually invalid (params still valid, empty list)', () => {
        // validateStoredSolverParams drops bad constraints instead of
        // rejecting the record, so the model survives with no constraints.
        const params = {
            ...validParams(),
            constraints: [{ left: 'not a cell', operator: '>=', right: '0' }],
        };
        expect(validateStoredSavedSolvers([{ name: 'Sharpe', params }])).toEqual([
            { name: 'Sharpe', params: { ...validParams(), constraints: [] } },
        ]);
    });

    it('de-duplicates by case-insensitive name, keeping the first', () => {
        const first = validParams();
        const second = otherParams();
        expect(
            validateStoredSavedSolvers([
                { name: 'Sharpe', params: first },
                { name: 'sharpe', params: second },
                { name: ' SHARPE ', params: second },
                { name: 'Other', params: second },
            ]),
        ).toEqual([
            { name: 'Sharpe', params: first },
            { name: 'Other', params: second },
        ]);
    });

    it('caps the list at SOLVER_MAX_SAVED_MODELS, dropping extras beyond the cap', () => {
        const raw = manyModels(CONFIG.SOLVER_MAX_SAVED_MODELS + 5).map((entry) => ({
            name: entry.name,
            params: entry.params,
        }));
        const kept = validateStoredSavedSolvers(raw);
        expect(kept).toHaveLength(CONFIG.SOLVER_MAX_SAVED_MODELS);
        expect(kept[0].name).toBe('Model 1');
        expect(kept[kept.length - 1].name).toBe(`Model ${CONFIG.SOLVER_MAX_SAVED_MODELS}`);
    });

    it('does not let invalid entries consume cap slots', () => {
        // Two invalid entries first, then 50 valid ones: all 50 valid
        // models are kept, because the cap counts kept entries only.
        const raw = [
            { name: '', params: validParams() },
            { name: 'Bad', params: null },
            ...manyModels(CONFIG.SOLVER_MAX_SAVED_MODELS),
        ];
        expect(validateStoredSavedSolvers(raw)).toHaveLength(CONFIG.SOLVER_MAX_SAVED_MODELS);
    });
});

describe('upsertSavedSolver', () => {
    it('appends a new model', () => {
        const params = validParams();
        const next = upsertSavedSolver([], 'Sharpe', params);
        expect(next).toEqual([{ name: 'Sharpe', params }]);
    });

    it('trims the name', () => {
        const next = upsertSavedSolver([], '  Sharpe  ', validParams());
        expect(next[0].name).toBe('Sharpe');
    });

    it('replaces an existing model in place (case-insensitive match)', () => {
        const first = validParams();
        const second = otherParams();
        const list = upsertSavedSolver([], 'Sharpe', first);
        const withOther = upsertSavedSolver(list, 'Other', second);
        const replaced = upsertSavedSolver(withOther, 'SHARPE', second);
        expect(replaced).toHaveLength(2);
        expect(replaced[0]).toEqual({ name: 'SHARPE', params: second });
        expect(replaced[1]).toEqual({ name: 'Other', params: second });
    });

    it('does not mutate the input list', () => {
        const list: SavedSolver[] = [{ name: 'Sharpe', params: validParams() }];
        const next = upsertSavedSolver(list, 'Other', otherParams());
        expect(list).toHaveLength(1);
        expect(next).toHaveLength(2);
    });

    it('copies the params so later edits cannot mutate the stored model', () => {
        const params = validParams();
        const next = upsertSavedSolver([], 'Sharpe', params);
        params.constraints[0].right = '99';
        expect(next[0].params.constraints[0].right).toBe('0');
    });

    it('is a no-op for a blank name', () => {
        const list: SavedSolver[] = [{ name: 'Sharpe', params: validParams() }];
        expect(upsertSavedSolver(list, '   ', otherParams())).toEqual(list);
    });

    it('enforces the count cap by dropping the oldest model', () => {
        const full = manyModels(CONFIG.SOLVER_MAX_SAVED_MODELS);
        const next = upsertSavedSolver(full, 'Newest', validParams());
        expect(next).toHaveLength(CONFIG.SOLVER_MAX_SAVED_MODELS);
        expect(next[0].name).toBe('Model 2');
        expect(next[next.length - 1].name).toBe('Newest');
    });

    it('a replace at a full list does not drop anything', () => {
        const full = manyModels(CONFIG.SOLVER_MAX_SAVED_MODELS);
        const next = upsertSavedSolver(full, 'model 1', otherParams());
        expect(next).toHaveLength(CONFIG.SOLVER_MAX_SAVED_MODELS);
        expect(next[0]).toEqual({ name: 'model 1', params: otherParams() });
        expect(next[1].name).toBe('Model 2');
    });
});

describe('removeSavedSolver', () => {
    it('removes the named model (case-insensitive)', () => {
        const list: SavedSolver[] = [
            { name: 'Sharpe', params: validParams() },
            { name: 'Other', params: otherParams() },
        ];
        expect(removeSavedSolver(list, 'SHARPE')).toEqual([
            { name: 'Other', params: otherParams() },
        ]);
    });

    it('trims the name', () => {
        const list: SavedSolver[] = [{ name: 'Sharpe', params: validParams() }];
        expect(removeSavedSolver(list, '  Sharpe  ')).toEqual([]);
    });

    it('leaves the list unchanged for a missing name', () => {
        const list: SavedSolver[] = [{ name: 'Sharpe', params: validParams() }];
        expect(removeSavedSolver(list, 'Nope')).toEqual(list);
    });

    it('removes from an empty list without error', () => {
        expect(removeSavedSolver([], 'Sharpe')).toEqual([]);
    });
});

describe('findSavedSolver', () => {
    it('finds a model by name (case-insensitive)', () => {
        const list: SavedSolver[] = [
            { name: 'Sharpe', params: validParams() },
            { name: 'Other', params: otherParams() },
        ];
        expect(findSavedSolver(list, 'sharpe')).toEqual({ name: 'Sharpe', params: validParams() });
        expect(findSavedSolver(list, 'OTHER')).toEqual({ name: 'Other', params: otherParams() });
    });

    it('trims the name', () => {
        const list: SavedSolver[] = [{ name: 'Sharpe', params: validParams() }];
        expect(findSavedSolver(list, '  Sharpe  ')?.name).toBe('Sharpe');
    });

    it('returns undefined for a missing name', () => {
        const list: SavedSolver[] = [{ name: 'Sharpe', params: validParams() }];
        expect(findSavedSolver(list, 'Nope')).toBeUndefined();
        expect(findSavedSolver([], 'Sharpe')).toBeUndefined();
    });
});
