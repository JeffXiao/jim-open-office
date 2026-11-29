/**
 * Unit tests for IndexedDB persistence (src/storage.ts), run against the
 * in-memory IndexedDB stand-in in fake-indexeddb.ts — no browser needed.
 * The stand-in covers exactly the surface storage.ts uses, and each test
 * starts from an empty database.
 *
 * The stored record is { snapshot, solverParams }: the workbook
 * snapshot plus the Solver parameters that belong to it. A record saved
 * before the parameters field existed (a plain snapshot) still loads,
 * with null parameters.
 */
import { describe, expect, it } from 'vitest';
import { buildBlankWorkbookSnapshot } from '../../src/blank-workbook';
import { CONFIG } from '../../src/config';
import {
    deleteSnapshot,
    loadSnapshot,
    saveSnapshot,
    unpackSavedWorkbook,
} from '../../src/storage';
import type { SolverParams } from '../../src/solver/params';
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
        await saveSnapshot(snapshot, null);
        await expect(loadSnapshot()).resolves.toEqual({ snapshot, solverParams: null });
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
        await saveSnapshot(snapshot, null);
        await expect(loadSnapshot()).resolves.toEqual({ snapshot, solverParams: null });
    });

    it('round-trips the Solver parameters with the snapshot', async () => {
        const snapshot = buildBlankWorkbookSnapshot();
        await saveSnapshot(snapshot, PARAMS);
        await expect(loadSnapshot()).resolves.toEqual({ snapshot, solverParams: PARAMS });
    });

    it('overwrites the previous snapshot and parameters on save', async () => {
        await saveSnapshot(buildBlankWorkbookSnapshot(), PARAMS);
        const edited = buildBlankWorkbookSnapshot();
        const sheet = edited.sheets[CONFIG.SHEET_ID];
        if (sheet !== undefined) {
            sheet.cellData = { '0': { '0': { v: 99 } } };
        }
        await saveSnapshot(edited, null);
        await expect(loadSnapshot()).resolves.toEqual({ snapshot: edited, solverParams: null });
    });

    it('loads null again after delete', async () => {
        await saveSnapshot(buildBlankWorkbookSnapshot(), PARAMS);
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
        await expect(loadSnapshot()).resolves.toEqual({ snapshot, solverParams: null });
    });

    it('keeps the snapshot and drops parameters that fail validation', async () => {
        const snapshot = buildBlankWorkbookSnapshot();
        await seedStoredValue({ snapshot, solverParams: { objective: 42 } });
        await expect(loadSnapshot()).resolves.toEqual({ snapshot, solverParams: null });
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
            expect(unpackSavedWorkbook(loose)).toEqual({ snapshot: loose, solverParams: null });
            expect(unpackSavedWorkbook({ sheets: [], sheetOrder: [] })).toEqual({
                snapshot: { sheets: [], sheetOrder: [] },
                solverParams: null,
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
            expect(unpackSavedWorkbook({ snapshot, solverParams: null })).toEqual({
                snapshot,
                solverParams: null,
            });
        });

        it('unpacks { snapshot valid } with the params key absent', () => {
            const snapshot = buildBlankWorkbookSnapshot();
            expect(unpackSavedWorkbook({ snapshot })).toEqual({
                snapshot,
                solverParams: null,
            });
        });

        it('unpacks { snapshot valid, solverParams valid } with the parameters', () => {
            const snapshot = buildBlankWorkbookSnapshot();
            expect(unpackSavedWorkbook({ snapshot, solverParams: PARAMS })).toEqual({
                snapshot,
                solverParams: PARAMS,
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
            });
        });

        it('normalizes an unknown method string to grg instead of dropping the params', () => {
            const snapshot = buildBlankWorkbookSnapshot();
            expect(
                unpackSavedWorkbook({
                    snapshot,
                    solverParams: { ...PARAMS, method: 'bogus' },
                }),
            ).toEqual({ snapshot, solverParams: { ...PARAMS, method: 'grg' } });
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
            await seedStoredValue({ snapshot, solverParams: null });
            await expect(loadSnapshot()).resolves.toEqual({ snapshot, solverParams: null });
        });
    });

    describe('saveSnapshot', () => {
        it('resolves undefined', async () => {
            await expect(saveSnapshot(buildBlankWorkbookSnapshot(), null)).resolves.toBeUndefined();
        });

        it('saving does not validate: invalid parameters are stored, dropped on load', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            const invalid = { objective: 42 } as unknown as SolverParams;
            await saveSnapshot(snapshot, invalid);
            // The raw record still holds the invalid parameters — the save
            // never looked at them.
            await expect(readRawStoredValue()).resolves.toEqual({
                snapshot,
                solverParams: { objective: 42 },
            });
            // The load is where they are dropped.
            await expect(loadSnapshot()).resolves.toEqual({ snapshot, solverParams: null });
        });
    });

    describe('IndexedDB errors', () => {
        it('rejects when open() fails, and a retry then succeeds', async () => {
            fakeIndexedDB.failNextOpen(new Error('open boom'));
            await expect(saveSnapshot(buildBlankWorkbookSnapshot(), null)).rejects.toThrow(
                'open boom',
            );
            await expect(loadSnapshot()).resolves.toBeNull();
            // The failed open created nothing, so the retry still runs the
            // upgrade path and works.
            await saveSnapshot(buildBlankWorkbookSnapshot(), PARAMS);
            await expect(loadSnapshot()).resolves.toEqual({
                snapshot: buildBlankWorkbookSnapshot(),
                solverParams: PARAMS,
            });
        });

        it('rejects when open() fails on load', async () => {
            fakeIndexedDB.failNextOpen(new Error('open boom'));
            await expect(loadSnapshot()).rejects.toThrow('open boom');
        });

        it('rejects when the request fails, and stores nothing', async () => {
            fakeIndexedDB.failNextRequest(new Error('put boom'));
            await expect(saveSnapshot(buildBlankWorkbookSnapshot(), null)).rejects.toThrow(
                'put boom',
            );
            await expect(loadSnapshot()).resolves.toBeNull();
        });

        it('rejects when the get request fails', async () => {
            await saveSnapshot(buildBlankWorkbookSnapshot(), null);
            fakeIndexedDB.failNextRequest(new Error('get boom'));
            await expect(loadSnapshot()).rejects.toThrow('get boom');
        });

        it('rejects when the transaction fails, even though the request succeeded', async () => {
            fakeIndexedDB.failNextTransaction(new Error('tx boom'));
            await expect(saveSnapshot(buildBlankWorkbookSnapshot(), null)).rejects.toThrow(
                'tx boom',
            );
            fakeIndexedDB.failNextTransaction(new Error('tx boom'));
            await expect(loadSnapshot()).rejects.toThrow('tx boom');
        });

        it('closes the database when the transaction completes', async () => {
            await saveSnapshot(buildBlankWorkbookSnapshot(), null);
            const db = getFakeDb();
            expect(db).toBeDefined();
            const before = db?.closeCount ?? 0;
            await saveSnapshot(buildBlankWorkbookSnapshot(), null);
            expect(db?.closeCount).toBe(before + 1);
            await loadSnapshot();
            expect(db?.closeCount).toBe(before + 2);
        });

        it('does not close the database when the transaction errors', async () => {
            await saveSnapshot(buildBlankWorkbookSnapshot(), null);
            const db = getFakeDb();
            const before = db?.closeCount ?? 0;
            fakeIndexedDB.failNextTransaction(new Error('tx boom'));
            await expect(saveSnapshot(buildBlankWorkbookSnapshot(), null)).rejects.toThrow(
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
            await expect(saveSnapshot(buildBlankWorkbookSnapshot(), null)).rejects.toThrow(
                'tx boom',
            );
        });

        it('reopening an existing database does not recreate the store or lose data', async () => {
            const snapshot = buildBlankWorkbookSnapshot();
            await saveSnapshot(snapshot, PARAMS);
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
            await expect(loadSnapshot()).resolves.toEqual({ snapshot, solverParams: PARAMS });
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
            await saveSnapshot(snapshot, PARAMS);
            fakeIndexedDB.failNextTransaction(new Error('tx boom'));
            await expect(deleteSnapshot()).rejects.toThrow('tx boom');
            await expect(loadSnapshot()).resolves.toEqual({ snapshot, solverParams: PARAMS });
        });
    });
});
