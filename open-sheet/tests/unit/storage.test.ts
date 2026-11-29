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
import { fakeIndexedDB, useFakeIndexedDB } from './fake-indexeddb';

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
});
