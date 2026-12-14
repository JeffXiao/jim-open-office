/**
 * IndexedDB autosave for Open Word.
 *
 * The host owns autosave so restore is deterministic: exactly one
 * record, written debounced after edits, read once at startup. The
 * record is validated on the way back in because IndexedDB contents are
 * untrusted — another script on the origin, a hand-edited database, or
 * a future schema change must not be able to feed the engine arbitrary
 * bytes under a trusted file name. Validation reuses the same boundary
 * checks as a picked file, including the ZIP central-directory scan.
 */
import { CONFIG } from './config';
import { displayFileName, validateDocumentBytes } from './files';

export type SavedDocument = {
    /** Serialised .docx bytes, as exported by the engine. */
    bytes: Uint8Array;
    fileName: string;
    savedAt: number;
};

/**
 * Validate an unknown IndexedDB value into a SavedDocument, or null.
 * Pure and exported so unit tests can cover every rejection branch
 * without a real database.
 */
export function unpackSavedDocument(
    stored: unknown,
    now: number = Date.now(),
): SavedDocument | null {
    if (typeof stored !== 'object' || stored === null) {
        return null;
    }
    const { bytes, fileName, savedAt } = stored as {
        bytes?: unknown;
        fileName?: unknown;
        savedAt?: unknown;
    };

    // Accept Uint8Array (what we write) and ArrayBuffer (what some
    // browsers/versions hand back for binary records).
    let byteArray: Uint8Array | null = null;
    if (bytes instanceof Uint8Array) {
        byteArray = bytes;
    } else if (bytes instanceof ArrayBuffer) {
        byteArray = new Uint8Array(bytes);
    }
    if (byteArray === null || byteArray.length === 0) {
        return null;
    }
    // Same boundary as a picked file: size cap, ZIP magic, central
    // directory scan, required Word parts.
    if (!validateDocumentBytes(byteArray).ok) {
        return null;
    }
    if (typeof fileName !== 'string' || fileName.trim() === '') {
        return null;
    }
    if (
        typeof savedAt !== 'number' ||
        !Number.isFinite(savedAt) ||
        savedAt <= 0 ||
        savedAt > now + CONFIG.MAX_TIMESTAMP_FUTURE_SKEW_MS
    ) {
        return null;
    }
    return {
        bytes: byteArray,
        fileName: displayFileName(fileName),
        savedAt,
    };
}

function openDatabase(): Promise<IDBDatabase> {
    return new Promise((resolve, reject) => {
        const request = indexedDB.open(CONFIG.IDB_DB_NAME, CONFIG.IDB_VERSION);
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
                // Both reject paths: a request can fail while its
                // transaction stays alive, and a transaction can fail
                // after its request succeeded. First settle wins.
                request.onerror = () => reject(request.error);
                tx.oncomplete = () => db.close();
                tx.onerror = () => reject(tx.error);
            }),
    );
}

/** Load and validate the autosaved document, or null when none is usable. */
export async function loadSavedDocument(): Promise<SavedDocument | null> {
    const stored = await runTransaction('readonly', (store) =>
        store.get(CONFIG.IDB_RECORD_KEY),
    );
    return unpackSavedDocument(stored);
}

/** Overwrite the autosave record with the latest document snapshot. */
export async function saveDocument(record: SavedDocument): Promise<void> {
    await runTransaction('readwrite', (store) =>
        store.put(
            {
                bytes: record.bytes,
                fileName: displayFileName(record.fileName),
                savedAt: record.savedAt,
            },
            CONFIG.IDB_RECORD_KEY,
        ),
    );
}

/** Remove the autosave record (used when a fresh document replaces it). */
export async function clearSavedDocument(): Promise<void> {
    await runTransaction('readwrite', (store) => store.delete(CONFIG.IDB_RECORD_KEY));
}
