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
 *
 * The saved Solver models (src/solver/saved.ts) ride the same record
 * as a third field, for the same reason: they belong to the workbook,
 * not to any sheet. A record without the field (saved before models
 * existed) loads as an empty list.
 */
import type { IWorkbookData } from '@univerjs/core';
import { CONFIG } from './config';
import { validateStoredSolverParams, type SolverParams } from './solver/params';
import { validateStoredSavedSolvers, type SavedSolver } from './solver/saved';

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

/** What is stored under the workbook key: the snapshot, its Solver parameters and saved models, and the opened file's name for the header. */
export type SavedWorkbook = {
    snapshot: IWorkbookData;
    solverParams: SolverParams | null;
    savedSolvers: SavedSolver[];
    /**
     * The opened file's name as picked (with extension), shown in the
     * header; 'Untitled' when no file is open. Null only for records
     * saved before this field existed — the header then falls back to
     * the snapshot's name, which is 'Untitled' for a blank workbook.
     */
    fileName: string | null;
};

/**
 * Validate a stored file name (IndexedDB boundary — never trust what
 * is read back). A file name is the user's picked file, so it is
 * untrusted text: it must be a non-empty string within the length cap.
 * Anything else loads as null (no file), and the header falls back to
 * the snapshot's name.
 */
function validateStoredFileName(raw: unknown): string | null {
    if (typeof raw !== 'string') {
        return null;
    }
    const trimmed = raw.trim();
    if (trimmed === '' || trimmed.length > CONFIG.WORKBOOK_MAX_FILE_NAME_LENGTH) {
        return null;
    }
    return trimmed;
}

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
 * before the parameters field existed) loads with null parameters, an
 * empty saved-models list, and no file name; a record whose parameters,
 * models, or file name fail validation keeps its snapshot and drops the
 * bad companion fields, so a corrupt or hand-edited record can never
 * break the workbook restore.
 */
export function unpackSavedWorkbook(stored: unknown): SavedWorkbook | null {
    if (stored === undefined || stored === null) {
        return null;
    }
    if (isSnapshot(stored)) {
        return { snapshot: stored, solverParams: null, savedSolvers: [], fileName: null };
    }
    if (typeof stored !== 'object') {
        return null;
    }
    const { snapshot, solverParams, savedSolvers, fileName } = stored as {
        snapshot?: unknown;
        solverParams?: unknown;
        savedSolvers?: unknown;
        fileName?: unknown;
    };
    if (!isSnapshot(snapshot)) {
        return null;
    }
    return {
        snapshot,
        solverParams: validateStoredSolverParams(solverParams),
        savedSolvers: validateStoredSavedSolvers(savedSolvers),
        fileName: validateStoredFileName(fileName),
    };
}

/** Save the workbook snapshot, its Solver parameters and saved models, and the opened file's name, overwriting the previous ones. */
export function saveSnapshot(
    snapshot: IWorkbookData,
    solverParams: SolverParams | null,
    savedSolvers: SavedSolver[],
    fileName: string | null,
): Promise<void> {
    return runTransaction('readwrite', (store) =>
        store.put({ snapshot, solverParams, savedSolvers, fileName }, CONFIG.IDB_WORKBOOK_KEY),
    ).then(() => undefined);
}

/**
 * Save only the saved Solver models, leaving the snapshot and the
 * last-used parameters exactly as stored. Read-modify-write in a
 * single transaction: the get and the put are atomic, so an autosave
 * landing in between cannot be overwritten with a stale snapshot.
 *
 * When no record exists yet there is no snapshot to attach the list
 * to, so nothing is written — inventing a snapshot would create a
 * phantom workbook. In practice a record always exists by the time the
 * dialog is used (the app saves one on start), and the next autosave
 * carries the in-memory list anyway, so a skipped write here only
 * defers the persistence, never loses it. A stored value that no
 * longer unpacks (corrupt record) is likewise left untouched.
 */
export function saveSavedSolvers(list: SavedSolver[]): Promise<void> {
    return openDatabase().then(
        (db) =>
            new Promise<void>((resolve, reject) => {
                const tx = db.transaction(CONFIG.IDB_STORE_NAME, 'readwrite');
                const store = tx.objectStore(CONFIG.IDB_STORE_NAME);
                const get = store.get(CONFIG.IDB_WORKBOOK_KEY);
                get.onsuccess = () => {
                    const stored = unpackSavedWorkbook(get.result);
                    if (stored === null) {
                        resolve();
                        return;
                    }
                    const put = store.put(
                        {
                            snapshot: stored.snapshot,
                            solverParams: stored.solverParams,
                            savedSolvers: list,
                            // The file name is a companion field like the
                            // parameters: a models-only write must carry it
                            // through, or saving a Solver model would wipe
                            // the header's file name.
                            fileName: stored.fileName,
                        },
                        CONFIG.IDB_WORKBOOK_KEY,
                    );
                    put.onsuccess = () => resolve();
                    put.onerror = () => reject(put.error);
                };
                get.onerror = () => reject(get.error);
                tx.oncomplete = () => db.close();
                tx.onerror = () => reject(tx.error);
            }),
    );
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
