/**
 * Unit tests for IndexedDB persistence (src/storage.ts), run against the
 * in-memory IndexedDB stand-in in fake-indexeddb.ts — no browser needed.
 * The stand-in covers exactly the surface storage.ts uses, and each test
 * starts from an empty database.
 *
 * The stored record is { snapshot, solverParams, savedSolvers }: the
 * workbook snapshot plus the Solver parameters that belong to it and
 * the named Solver models saved with it. A record saved before the
 * parameters field existed (a plain snapshot) still loads, with null
 * parameters and an empty model list.
 */
import { describe, expect, it } from 'vitest';
import { buildBlankWorkbookSnapshot } from '../../src/blank-workbook';
import { CONFIG } from '../../src/config';
import {
    deleteSnapshot,
    loadSnapshot,
    saveSavedSolvers,
    saveSnapshot,
    unpackSavedWorkbook,
} from '../../src/storage';
import type { SolverParams } from '../../src/solver/params';
import type { SavedSolver } from '../../src/solver/saved';
import { fakeIndexedDB, FakeIDBDatabase, useFakeIndexedDB } from './fake-indexeddb';

const PARAMS: SolverParams = {
    objective: 'BM60',
    goal: 'max',
    targetValue: '',
    changing: 'BM31:BM49',
    nonNegative: true,
    method: 'grg',
    constraints: [
        { left: 'BM31:BM49', operator: '>=', right: '0' },
        { left: 'BM50', operator: '<=', right: '1' },
    ],
};

/** Two named Solver models with synthetic cell references, for the saved-models tests. */
const MODELS: SavedSolver[] = [
    {
        name: 'Sharpe',
        params: {
            objective: 'A1',
            goal: 'max',
            targetValue: '',
            changing: 'B2:B5',
            nonNegative: true,
            method: 'grg',
            constraints: [{ left: 'B2:B5', operator: '>=', right: '0' }],
        },
    },
    {
        name: 'Min risk',
        params: {
            objective: 'C1',
            goal: 'min',
            targetValue: '',
            changing: 'D2:D4',
            nonNegative: true,
            method: 'grg',
            constraints: [{ left: 'D2:D4', operator: '<=', right: '1' }],
        },
    },
];

/** Seed a value straight into the fake store, bypassing saveSnapshot. */
function seedStoredValue(value: unknown): Promise<void> {
    return new Promise((resolve, reject) => {
        const request = fakeIndexedDB.open(CONFIG.IDB_DB_NAME, 1);
        request.onupgradeneeded = () => {
            const db = request.result as unknown as {
                objectStoreNames: { contains(name: string): boolean };
                createObjectStore(name: string): unknown;
            };
            if (!db.objectStoreNames.contains(CONFIG.IDB_STORE_NAME)) {
                db.createObjectStore(CONFIG.IDB_STORE_NAME);
            }
        };
        request.onsuccess = () => {
            const db = request.result as unknown as {
                transaction(
                    name: string,
                    mode: IDBTransactionMode,
                ): {
                    objectStore(name: string): {
                        put(value: unknown, key: unknown): { onsuccess: (() => void) | null; onerror: (() => void) | null; error: unknown };
                    };
                };
            };
            const put = db
                .transaction(CONFIG.IDB_STORE_NAME, 'readwrite')
                .objectStore(CONFIG.IDB_STORE_NAME)
                .put(value, CONFIG.IDB_WORKBOOK_KEY);
            put.onsuccess = () => resolve();
            put.onerror = () => reject(put.error);
        };
        request.onerror = () => reject(request.error);
    });
}

/** Read the raw record straight out of the fake store, bypassing loadSnapshot. */
function readRawStoredValue(): Promise<unknown> {
    return new Promise((resolve, reject) => {
        const db = fakeIndexedDB.peekDatabase(CONFIG.IDB_DB_NAME);
        if (db === undefined) {
            resolve(undefined);
            return;
        }
        const get = db
            .transaction(CONFIG.IDB_STORE_NAME, 'readonly')
            .objectStore(CONFIG.IDB_STORE_NAME)
            .get(CONFIG.IDB_WORKBOOK_KEY);
        get.onsuccess = () => resolve(get.result);
        get.onerror = () => reject(get.error);
    });
}

/** The live fake database, for asserting close() ran. */
function getFakeDb(): FakeIDBDatabase | undefined {
    return fakeIndexedDB.peekDatabase(CONFIG.IDB_DB_NAME);
}

describe('storage', () => {
    useFakeIndexedDB();

    it('loads null when nothing was saved yet', async () => {
        await expect(loadSnapshot()).resolves.toBeNull();
    });

    it('round-trips the blank workbook unchanged, with null parameters', async () => {
        const snapshot = buildBlankWorkbookSnapshot();
        await saveSnapshot(snapshot, null, [], null);
        await expect(loadSnapshot()).resolves.toEqual({ snapshot, solverParams: null, savedSolvers: [], fileName: null });
    });

    it('round-trips a workbook with content, formulas, and styles', async () => {
        const snapshot = buildBlankWorkbookSnapshot();
        const sheet = snapshot.sheets[CONFIG.SHEET_ID];
        if (sheet !== undefined) {
            sheet.cellData = {
                '0': { '0': { v: 2 }, '1': { v: 3 } },
                '1': { '0': { v: 5, f: '=SUM(A1:B1)' } },
            };
        }
        snapshot.styles = { 'fmt-1': { n: { pattern: '0.00%' } } };
        await saveSnapshot(snapshot, null, [], null);
        await expect(loadSnapshot()).resolves.toEqual({ snapshot, solverParams: null, savedSolvers: [], fileName: null });
    });

    it('round-trips the Solver parameters with the snapshot', async () => {
        const snapshot = buildBlankWorkbookSnapshot();
        await saveSnapshot(snapshot, PARAMS, [], null);
        await expect(loadSnapshot()).resolves.toEqual({ snapshot, solverParams: PARAMS, savedSolvers: [], fileName: null });
    });

    it('overwrites the previous snapshot and parameters on save', async () => {
        await saveSnapshot(buildBlankWorkbookSnapshot(), PARAMS, [], null);
        const edited = buildBlankWorkbookSnapshot();
        const sheet = edited.sheets[CONFIG.SHEET_ID];
        if (sheet !== undefined) {
            sheet.cellData = { '0': { '0': { v: 99 } } };
        }
        await saveSnapshot(edited, null, [], null);
        await expect(loadSnapshot()).resolves.toEqual({ snapshot: edited, solverParams: null, savedSolvers: [], fileName: null });
    });

    it('loads null again after delete', async () => {
        await saveSnapshot(buildBlankWorkbookSnapshot(), PARAMS, [], null);
        await deleteSnapshot();
        await expect(loadSnapshot()).resolves.toBeNull();
    });

    it('deleting an empty store does not throw', async () => {
        await expect(deleteSnapshot()).resolves.toBeUndefined();
        await expect(loadSnapshot()).resolves.toBeNull();
    });

    it('loads a legacy plain snapshot with null parameters', async () => {
        const snapshot = buildBlankWorkbookSnapshot();
        await seedStoredValue(snapshot);
        await expect(loadSnapshot()).resolves.toEqual({ snapshot, solverParams: null, savedSolvers: [], fileName: null });
    });

    it('keeps the snapshot and drops parameters that fail validation', async () => {
        const snapshot = buildBlankWorkbookSnapshot();
        await seedStoredValue({ snapshot, solverParams: { objective: 42 }, savedSolvers: [], fileName: null });
        await expect(loadSnapshot()).resolves.toEqual({ snapshot, solverParams: null, savedSolvers: [], fileName: null });
    });

    it('unpacks nothing usable as null', () => {
        expect(unpackSavedWorkbook(undefined)).toBeNull();
        expect(unpackSavedWorkbook(null)).toBeNull();
        expect(unpackSavedWorkbook('not a workbook')).toBeNull();
        expect(unpackSavedWorkbook({ snapshot: 'not a snapshot' })).toBeNull();
    });

    describe('isSnapshot, per branch', () => {
        // isSnapshot is not exported; unpackSavedWorkbook is its observable
        // surface — a value that fails the check falls through to null.
        it.each([
            ['both fields missing', {}],
            ['sheets missing', { sheetOrder: [] }],
            ['sheets null', { sheets: null, sheetOrder: [] }],
            ['sheets a string', { sheets: 'Sheet1', sheetOrder: [] }],
            ['sheets a number', { sheets: 42, sheetOrder: [] }],
            ['sheetOrder missing', { sheets: {} }],
            ['sheetOrder null', { sheets: {}, sheetOrder: null }],
            ['sheetOrder a string', { sheets: {}, sheetOrder: 'sheet-1' }],
            ['sheetOrder a number', { sheets: {}, sheetOrder: 42 }],
            ['sheetOrder a non-array object', { sheets: {}, sheetOrder: {} }],
        ])('rejects a stored value with %s', (_label, value) => {
            expect(unpackSavedWorkbook(value)).toBeNull();
        });

        it('accepts the loose check: empty sheets and empty sheetOrder pass', () => {
            // Pinning the quirk, not endorsing it: sheets and sheetOrder
            // are the only fields checked, so an empty-object snapshot
            // counts as a snapshot and restores as one.
            const loose = { sheets: {}, sheetOrder: [] };
            expect(unpackSavedWorkbook(loose)).toEqual({ snapshot: loose, solverParams: null, savedSolvers: [], fileName: null });
            expect(unpackSavedWorkbook({ sheets: [], sheetOrder: [] })).toEqual({
                snapshot: { sheets: [], sheetOrder: [] },
                solverParams: null,
                savedSolvers: [], fileName: null,
            });
        });
    });

    describe('unpackSavedWorkbook stored-value shapes', () => {
        it('unpacks stored numbers, booleans, arrays, and empty objects as null', () => {
            expect(unpackSavedWorkbook(42)).toBeNull();
            expect(unpackSavedWorkbook(true)).toBeNull();
            expect(unpackSavedWorkbook(['snapshot'])).toBeNull();
            expect(unpackSavedWorkbook({})).toBeNull();
        });

        it('unpacks { snapshot valid, solverParams null } explicitly', () => {
            const snapshot = buildBlankWorkbookSnapshot();
            expect(unpackSavedWorkbook({ snapshot, solverParams: null, savedSolvers: [], fileName: null })).toEqual({
                snapshot,
                solverParams: null,
                savedSolvers: [], fileName: null,
            });
        });

        it('unpacks { snapshot valid } with the params key absent', () => {
            const snapshot = buildBlankWorkbookSnapshot();
            expect(unpackSavedWorkbook({ snapshot })).toEqual({
                snapshot,
                solverParams: null,
                savedSolvers: [], fileName: null,
            });
        });

        it('unpacks { snapshot valid, solverParams valid } with the parameters', () => {
            const snapshot = buildBlankWorkbookSnapshot();
            expect(unpackSavedWorkbook({ snapshot, solverParams: PARAMS, savedSolvers: [], fileName: null })).toEqual({
                snapshot,
                solverParams: PARAMS,
                savedSolvers: [], fileName: null,
            });
        });

        it('keeps the valid constraints and drops only the malformed ones', () => {
            const snapshot = buildBlankWorkbookSnapshot();
            const stored = {
                snapshot,
                solverParams: {
                    ...PARAMS,
                    constraints: [
                        ...PARAMS.constraints,
                        { left: '!!!', operator: '>=', right: '0' },
                        { left: 'BM31', operator: '!=', right: '0' },
                        { left: 'BM31', operator: '>=', right: 0 },
                        'not a constraint',
                    ],
                },
            };
            expect(unpackSavedWorkbook(stored)).toEqual({
                snapshot,
                solverParams: { ...PARAMS, constraints: PARAMS.constraints },
                savedSolvers: [], fileName: null,
            });
        });

        it.each([
            ['a string', 'params'],
            ['a number', 42],
            ['an array', []],
            ['an empty object (missing fields)', {}],
            ['a wrong goal value', { ...PARAMS, goal: 'sideways' }],
            ['a non-string goal', { ...PARAMS, goal: 42 }],
            ['a non-string method', { ...PARAMS, method: 42 }],
            ['a missing objective', { ...PARAMS, objective: undefined }],
            ['a missing changing range', { ...PARAMS, changing: undefined }],
            ['a non-string target value', { ...PARAMS, targetValue: 42 }],
            ['a non-boolean nonNegative', { ...PARAMS, nonNegative: 'yes' }],
            ['constraints that are not an array', { ...PARAMS, constraints: 'none' }],
            [
                'more constraints than the cap',
                {
                    ...PARAMS,
                    constraints: Array.from({ length: 101 }, () => ({
                        left: 'BM31',
                        operator: '>=',
                        right: '0',
                    })),
                },
            ],
        ])('drops invalid parameters (%s) but keeps the snapshot', (_label, solverParams) => {
            const snapshot = buildBlankWorkbookSnapshot();
            expect(unpackSavedWorkbook({ snapshot, solverParams })).toEqual({
                snapshot,
                solverParams: null,
                savedSolvers: [], fileName: null,
            });
        });

        it('normalizes an unknown method string to grg instead of dropping the params', () => {
            const snapshot = buildBlankWorkbookSnapshot();
            expect(
                unpackSavedWorkbook({
                    snapshot,
                    solverParams: { ...PARAMS, method: 'bogus' },
                }),
            ).toEqual({ snapshot, solverParams: { ...PARAMS, method: 'grg' }, savedSolvers: [], fileName: null });
        });
    });

    describe('loadSnapshot seeded values', () => {
        it.each([
            ['an empty object', {}],
            ['a string', 'not a workbook'],
            ['a number', 42],
            ['null', null],
            ['a record with an invalid snapshot', { snapshot: 'not a snapshot' }],
            ['a record with parameters but no snapshot', { solverParams: PARAMS }],
        ])('loads null for %s', async (_label, value) => {
            await seedStoredValue(value);
            await expect(loadSnapshot()).resolves.toBeNull();
        });

        it('loads { snapshot valid, solverParams null } with null parameters', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            await seedStoredValue({ snapshot, solverParams: null, savedSolvers: [], fileName: null });
            await expect(loadSnapshot()).resolves.toEqual({ snapshot, solverParams: null, savedSolvers: [], fileName: null });
        });
    });

    describe('saveSnapshot', () => {
        it('resolves undefined', async () => {
            await expect(saveSnapshot(buildBlankWorkbookSnapshot(), null, [], null)).resolves.toBeUndefined();
        });

        it('saving does not validate: invalid parameters are stored, dropped on load', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            const invalid = { objective: 42 } as unknown as SolverParams;
            await saveSnapshot(snapshot, invalid, [], null);
            // The raw record still holds the invalid parameters — the save
            // never looked at them.
            await expect(readRawStoredValue()).resolves.toEqual({
                snapshot,
                solverParams: { objective: 42 },
                savedSolvers: [], fileName: null,
            });
            // The load is where they are dropped.
            await expect(loadSnapshot()).resolves.toEqual({ snapshot, solverParams: null, savedSolvers: [], fileName: null });
        });
    });

    describe('savedSolvers field', () => {
        it('round-trips the saved models with the snapshot', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            await saveSnapshot(snapshot, PARAMS, MODELS, null);
            await expect(loadSnapshot()).resolves.toEqual({
                snapshot,
                solverParams: PARAMS,
                savedSolvers: MODELS, fileName: null,
            });
        });

        it('loads an empty list for a record saved without the field (old record)', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            await seedStoredValue({ snapshot, solverParams: PARAMS });
            await expect(loadSnapshot()).resolves.toEqual({
                snapshot,
                solverParams: PARAMS,
                savedSolvers: [], fileName: null,
            });
        });

        it('loads a legacy plain snapshot with an empty model list', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            await seedStoredValue(snapshot);
            await expect(loadSnapshot()).resolves.toEqual({
                snapshot,
                solverParams: null,
                savedSolvers: [], fileName: null,
            });
        });

        it('loads an empty list for an invalid savedSolvers field', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            await seedStoredValue({ snapshot, solverParams: PARAMS, savedSolvers: 'not a list' });
            await expect(loadSnapshot()).resolves.toEqual({
                snapshot,
                solverParams: PARAMS,
                savedSolvers: [], fileName: null,
            });
        });

        it('unpacks a record with valid saved models', () => {
            const snapshot = buildBlankWorkbookSnapshot();
            expect(unpackSavedWorkbook({ snapshot, solverParams: null, savedSolvers: MODELS, fileName: null })).toEqual({
                snapshot,
                solverParams: null,
                savedSolvers: MODELS, fileName: null,
            });
        });

        it('unpacks a record with an invalid savedSolvers field as an empty list', () => {
            const snapshot = buildBlankWorkbookSnapshot();
            expect(
                unpackSavedWorkbook({
                    snapshot,
                    solverParams: PARAMS,
                    savedSolvers: [{ name: '', params: MODELS[0].params }],
                }),
            ).toEqual({ snapshot, solverParams: PARAMS, savedSolvers: [], fileName: null });
        });
    });

    describe('saveSavedSolvers', () => {
        it('round-trips a saved-models list, leaving snapshot and parameters untouched', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            await saveSnapshot(snapshot, PARAMS, [], null);
            await saveSavedSolvers(MODELS);
            await expect(loadSnapshot()).resolves.toEqual({
                snapshot,
                solverParams: PARAMS,
                savedSolvers: MODELS, fileName: null,
            });
        });

        it('replaces the list on a second save, without touching the rest', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            await saveSnapshot(snapshot, PARAMS, MODELS, null);
            await saveSavedSolvers([MODELS[1]]);
            await expect(loadSnapshot()).resolves.toEqual({
                snapshot,
                solverParams: PARAMS,
                savedSolvers: [MODELS[1]],
                fileName: null,
            });
        });

        it('clears the list when saved empty', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            await saveSnapshot(snapshot, PARAMS, MODELS, null);
            await saveSavedSolvers([]);
            await expect(loadSnapshot()).resolves.toEqual({
                snapshot,
                solverParams: PARAMS,
                savedSolvers: [], fileName: null,
            });
        });

        it('does nothing when no record exists yet (invents no snapshot)', async () => {
            await expect(saveSavedSolvers(MODELS)).resolves.toBeUndefined();
            await expect(loadSnapshot()).resolves.toBeNull();
        });

        it('upgrades a legacy plain snapshot, keeping the snapshot and null parameters', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            await seedStoredValue(snapshot);
            await saveSavedSolvers(MODELS);
            await expect(loadSnapshot()).resolves.toEqual({
                snapshot,
                solverParams: null,
                savedSolvers: MODELS, fileName: null,
            });
        });

        it('leaves a corrupt record untouched', async () => {
            await seedStoredValue({ snapshot: 'not a snapshot' });
            await expect(saveSavedSolvers(MODELS)).resolves.toBeUndefined();
            await expect(loadSnapshot()).resolves.toBeNull();
        });

        it('rejects when open() fails', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            await saveSnapshot(snapshot, PARAMS, [], null);
            fakeIndexedDB.failNextOpen(new Error('open boom'));
            await expect(saveSavedSolvers(MODELS)).rejects.toThrow('open boom');
            // The failed save wrote nothing.
            await expect(loadSnapshot()).resolves.toEqual({
                snapshot,
                solverParams: PARAMS,
                savedSolvers: [], fileName: null,
            });
        });

        it('rejects when the get request fails', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            await saveSnapshot(snapshot, PARAMS, [], null);
            fakeIndexedDB.failNextRequest(new Error('get boom'));
            await expect(saveSavedSolvers(MODELS)).rejects.toThrow('get boom');
            await expect(loadSnapshot()).resolves.toEqual({
                snapshot,
                solverParams: PARAMS,
                savedSolvers: [], fileName: null,
            });
        });

        it('closes the database when the transaction completes', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            await saveSnapshot(snapshot, PARAMS, [], null);
            const db = getFakeDb();
            expect(db).toBeDefined();
            const before = db?.closeCount ?? 0;
            await saveSavedSolvers(MODELS);
            expect(db?.closeCount).toBe(before + 1);
        });
    });

    describe('fileName field', () => {
        it('round-trips the opened file name with the snapshot', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            await saveSnapshot(snapshot, null, [], 'Report.xlsx');
            await expect(loadSnapshot()).resolves.toEqual({
                snapshot,
                solverParams: null,
                savedSolvers: [],
                fileName: 'Report.xlsx',
            });
        });

        it('loads null for a record saved without the field (old record)', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            await seedStoredValue({ snapshot, solverParams: null, savedSolvers: [] });
            await expect(loadSnapshot()).resolves.toEqual({
                snapshot,
                solverParams: null,
                savedSolvers: [],
                fileName: null,
            });
        });

        it('loads a legacy plain snapshot with no file name', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            await seedStoredValue(snapshot);
            await expect(loadSnapshot()).resolves.toEqual({
                snapshot,
                solverParams: null,
                savedSolvers: [],
                fileName: null,
            });
        });

        it.each([
            ['a number', 42],
            ['an empty string', ''],
            ['whitespace only', '   '],
            ['a name over the length cap', 'x'.repeat(256) + '.xlsx'],
        ])('unpacks %s as no file name', (_label, value) => {
            const snapshot = buildBlankWorkbookSnapshot();
            expect(
                unpackSavedWorkbook({ snapshot, solverParams: null, savedSolvers: [], fileName: value }),
            ).toEqual({ snapshot, solverParams: null, savedSolvers: [], fileName: null });
        });

        it('trims surrounding whitespace from the stored name', () => {
            const snapshot = buildBlankWorkbookSnapshot();
            expect(
                unpackSavedWorkbook({
                    snapshot,
                    solverParams: null,
                    savedSolvers: [],
                    fileName: '  Report.xlsx  ',
                }),
            ).toEqual({ snapshot, solverParams: null, savedSolvers: [], fileName: 'Report.xlsx' });
        });

        it('keeps a name exactly at the length cap', () => {
            const snapshot = buildBlankWorkbookSnapshot();
            const name = 'x'.repeat(250) + '.xlsx';
            expect(name.length).toBe(255);
            expect(
                unpackSavedWorkbook({ snapshot, solverParams: null, savedSolvers: [], fileName: name }),
            ).toEqual({ snapshot, solverParams: null, savedSolvers: [], fileName: name });
        });

        it('saveSavedSolvers preserves the file name (models-only write)', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            await saveSnapshot(snapshot, PARAMS, [], 'Report.xlsx');
            await saveSavedSolvers(MODELS);
            await expect(loadSnapshot()).resolves.toEqual({
                snapshot,
                solverParams: PARAMS,
                savedSolvers: MODELS,
                fileName: 'Report.xlsx',
            });
        });
    });

    describe('IndexedDB errors', () => {
        it('rejects when open() fails, and a retry then succeeds', async () => {
            fakeIndexedDB.failNextOpen(new Error('open boom'));
            await expect(saveSnapshot(buildBlankWorkbookSnapshot(), null, [], null)).rejects.toThrow(
                'open boom',
            );
            await expect(loadSnapshot()).resolves.toBeNull();
            // The failed open created nothing, so the retry still runs the
            // upgrade path and works.
            await saveSnapshot(buildBlankWorkbookSnapshot(), PARAMS, [], null);
            await expect(loadSnapshot()).resolves.toEqual({
                snapshot: buildBlankWorkbookSnapshot(),
                solverParams: PARAMS,
                savedSolvers: [], fileName: null,
            });
        });

        it('rejects when open() fails on load', async () => {
            fakeIndexedDB.failNextOpen(new Error('open boom'));
            await expect(loadSnapshot()).rejects.toThrow('open boom');
        });

        it('rejects when the request fails, and stores nothing', async () => {
            fakeIndexedDB.failNextRequest(new Error('put boom'));
            await expect(saveSnapshot(buildBlankWorkbookSnapshot(), null, [], null)).rejects.toThrow(
                'put boom',
            );
            await expect(loadSnapshot()).resolves.toBeNull();
        });

        it('rejects when the get request fails', async () => {
            await saveSnapshot(buildBlankWorkbookSnapshot(), null, [], null);
            fakeIndexedDB.failNextRequest(new Error('get boom'));
            await expect(loadSnapshot()).rejects.toThrow('get boom');
        });

        it('rejects when the transaction fails, even though the request succeeded', async () => {
            fakeIndexedDB.failNextTransaction(new Error('tx boom'));
            await expect(saveSnapshot(buildBlankWorkbookSnapshot(), null, [], null)).rejects.toThrow(
                'tx boom',
            );
            fakeIndexedDB.failNextTransaction(new Error('tx boom'));
            await expect(loadSnapshot()).rejects.toThrow('tx boom');
        });

        it('closes the database when the transaction completes', async () => {
            await saveSnapshot(buildBlankWorkbookSnapshot(), null, [], null);
            const db = getFakeDb();
            expect(db).toBeDefined();
            const before = db?.closeCount ?? 0;
            await saveSnapshot(buildBlankWorkbookSnapshot(), null, [], null);
            expect(db?.closeCount).toBe(before + 1);
            await loadSnapshot();
            expect(db?.closeCount).toBe(before + 2);
        });

        it('does not close the database when the transaction errors', async () => {
            await saveSnapshot(buildBlankWorkbookSnapshot(), null, [], null);
            const db = getFakeDb();
            const before = db?.closeCount ?? 0;
            fakeIndexedDB.failNextTransaction(new Error('tx boom'));
            await expect(saveSnapshot(buildBlankWorkbookSnapshot(), null, [], null)).rejects.toThrow(
                'tx boom',
            );
            // oncomplete never fires after an error, so close() never runs.
            expect(db?.closeCount).toBe(before);
        });

        it('settles on the first rejection when both request and transaction fail', async () => {
            // The transaction error fires first (queued at construction),
            // the request error second — the promise rejects once, with
            // the transaction's error, and does not hang.
            fakeIndexedDB.failNextTransaction(new Error('tx boom'));
            fakeIndexedDB.failNextRequest(new Error('put boom'));
            await expect(saveSnapshot(buildBlankWorkbookSnapshot(), null, [], null)).rejects.toThrow(
                'tx boom',
            );
        });

        it('reopening an existing database does not recreate the store or lose data', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            await saveSnapshot(snapshot, PARAMS, [], null);
            let upgrades = 0;
            const request = fakeIndexedDB.open(CONFIG.IDB_DB_NAME, 1);
            request.onupgradeneeded = () => {
                upgrades += 1;
            };
            await new Promise<void>((resolve, reject) => {
                request.onsuccess = () => resolve();
                request.onerror = () => reject(request.error);
            });
            // No upgrade on reopen: the store already exists, so the
            // contains-guard in onupgradeneeded is never even reached.
            expect(upgrades).toBe(0);
            expect(
                (
                    request.result as unknown as {
                        objectStoreNames: { contains(name: string): boolean };
                    }
                ).objectStoreNames.contains(CONFIG.IDB_STORE_NAME),
            ).toBe(true);
            // And the data survived the reopen — a missing contains-guard
            // would have recreated (and emptied) the store instead.
            await expect(loadSnapshot()).resolves.toEqual({ snapshot, solverParams: PARAMS, savedSolvers: [], fileName: null });
        });
    });

    describe('deleteSnapshot', () => {
        it('deletes a legacy plain snapshot', async () => {
            await seedStoredValue(buildBlankWorkbookSnapshot());
            await deleteSnapshot();
            await expect(loadSnapshot()).resolves.toBeNull();
        });

        it('rejects on a transaction error and leaves the snapshot in place', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            await saveSnapshot(snapshot, PARAMS, [], null);
            fakeIndexedDB.failNextTransaction(new Error('tx boom'));
            await expect(deleteSnapshot()).rejects.toThrow('tx boom');
            await expect(loadSnapshot()).resolves.toEqual({ snapshot, solverParams: PARAMS, savedSolvers: [], fileName: null });
        });
    });
});
