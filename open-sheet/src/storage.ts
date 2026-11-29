/**
 * IndexedDB persistence for the workbook snapshot (Univer JSON) and the
 * Solver parameters that belong to it. One tiny promise wrapper — no
 * library. The record is stored as a plain object under a single key,
 * so save/load are just put/get.
 *
 * The snapshot itself cannot carry the parameters: Univer's
 * IWorkbookData has no defined-names field in 1.5.2, so the parameters
 * travel as a companion field on the stored record instead. A record
 * saved before this field existed (a plain snapshot) still loads — it
 * is read as a snapshot with no parameters.
 */
import type { IWorkbookData } from '@univerjs/core';
import { CONFIG } from './config';
import { validateStoredSolverParams, type SolverParams } from './solver/params';

function openDatabase(): Promise<IDBDatabase> {
    return new Promise((resolve, reject) => {
        // Version 1: the first schema — one object store, one key. A future
        // schema change bumps this version and migrates inside
        // onupgradeneeded (create the new store / copy the old record over);
        // the version number is the only thing that makes the browser run
        // the upgrade path for databases that already exist.
        const request = indexedDB.open(CONFIG.IDB_DB_NAME, 1);
        request.onupgradeneeded = () => {
            if (!request.result.objectStoreNames.contains(CONFIG.IDB_STORE_NAME)) {
                request.result.createObjectStore(CONFIG.IDB_STORE_NAME);
            }
        };
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
    });
}

function runTransaction(
    mode: IDBTransactionMode,
    task: (store: IDBObjectStore) => IDBRequest,
): Promise<unknown> {
    return openDatabase().then(
        (db) =>
            new Promise((resolve, reject) => {
                const tx = db.transaction(CONFIG.IDB_STORE_NAME, mode);
                const request = task(tx.objectStore(CONFIG.IDB_STORE_NAME));
                request.onsuccess = () => resolve(request.result);
                // Both reject paths are needed: a request can fail while its
                // transaction stays alive (bad key, quota), and a transaction
                // can fail even when its request succeeded (commit error) —
                // either one must reject the promise, and whichever fires
                // first wins because a promise settles only once.
                request.onerror = () => reject(request.error);
                // One connection per transaction, closed when it completes:
                // IndexedDB connections are cheap to reopen and a lingering
                // open connection blocks a future version upgrade (a version
                // change waits on every open connection to close first), so
                // holding one connection for the app's lifetime would stall
                // migrations. Nothing is closed on the error paths — a
                // failed transaction never fires oncomplete, and closing
                // there would mask the rejection.
                tx.oncomplete = () => db.close();
                tx.onerror = () => reject(tx.error);
            }),
    );
}

/** What is stored under the workbook key: the snapshot plus its Solver parameters. */
export type SavedWorkbook = {
    snapshot: IWorkbookData;
    solverParams: SolverParams | null;
};

/**
 * True when the value looks like a Univer workbook snapshot.
 *
 * Deliberately loose — sheets plus sheetOrder is all this check needs:
 * those two fields are the structural core that distinguishes a workbook
 * snapshot from any other stored object (a params record, a scalar, a
 * hand-edited value), and the deeper fields are Univer's to interpret
 * when the snapshot is restored. A stricter check here would reject
 * snapshots saved by another Univer version, or a plain snapshot whose
 * optional fields are absent, for no benefit — the restore, not this
 * guard, is where a malformed snapshot would surface.
 */
function isSnapshot(value: unknown): value is IWorkbookData {
    return (
        typeof value === 'object' &&
        value !== null &&
        typeof (value as { sheets?: unknown }).sheets === 'object' &&
        (value as { sheets?: unknown }).sheets !== null &&
        Array.isArray((value as { sheetOrder?: unknown }).sheetOrder)
    );
}

/**
 * Unpack a stored value into a SavedWorkbook. A plain snapshot (saved
 * before the parameters field existed) loads with null parameters; a
 * record whose parameters fail validation keeps its snapshot and drops
 * the parameters, so a corrupt or hand-edited record can never break
 * the workbook restore.
 */
export function unpackSavedWorkbook(stored: unknown): SavedWorkbook | null {
    if (stored === undefined || stored === null) {
        return null;
    }
    if (isSnapshot(stored)) {
        return { snapshot: stored, solverParams: null };
    }
    if (typeof stored !== 'object') {
        return null;
    }
    const { snapshot, solverParams } = stored as {
        snapshot?: unknown;
        solverParams?: unknown;
    };
    if (!isSnapshot(snapshot)) {
        return null;
    }
    return { snapshot, solverParams: validateStoredSolverParams(solverParams) };
}

/** Save the workbook snapshot and its Solver parameters, overwriting the previous ones. */
export function saveSnapshot(
    snapshot: IWorkbookData,
    solverParams: SolverParams | null,
): Promise<void> {
    return runTransaction('readwrite', (store) =>
        store.put({ snapshot, solverParams }, CONFIG.IDB_WORKBOOK_KEY),
    ).then(() => undefined);
}

/** Load the saved workbook and its Solver parameters, or null when nothing was saved yet. */
export function loadSnapshot(): Promise<SavedWorkbook | null> {
    return runTransaction('readonly', (store) =>
        store.get(CONFIG.IDB_WORKBOOK_KEY),
    ).then((value) => unpackSavedWorkbook(value));
}

/** Delete the saved snapshot (used when resetting to a blank workbook). */
export function deleteSnapshot(): Promise<void> {
    return runTransaction('readwrite', (store) =>
        store.delete(CONFIG.IDB_WORKBOOK_KEY),
    ).then(() => undefined);
}
