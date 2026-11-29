/**
 * Minimal in-memory IndexedDB stand-in, implementing only the surface
 * storage.ts uses: open() with onupgradeneeded/onsuccess, createObjectStore,
 * transaction().objectStore(), and put/get/delete requests.
 *
 * Each database lives in a process-wide map keyed by name, so a save in one
 * openDatabase() call is visible to a later load — exactly like the real
 * thing. Call resetFakeIndexedDB() between tests to start from empty.
 *
 * Failure injection (for the error paths in storage.ts): failNextOpen(),
 * failNextTransaction(), and failNextRequest() arm a one-shot failure for
 * the next open / transaction / store request. A failed request aborts its
 * transaction — the transaction's onerror fires and oncomplete does not —
 * mirroring the real API, where a request error aborts the transaction.
 * A failed transaction fires onerror only, never oncomplete, so db.close()
 * (wired to oncomplete) does not run on the error path. Writes stage in a
 * per-transaction overlay and commit only on oncomplete, so a failed
 * transaction rolls its writes back instead of half-applying them.
 */
import { beforeEach } from 'vitest';

type RequestHandler = (event: { target: FakeIDBRequest }) => void;

/** Sentinel for "no failure armed" — an armed error may itself be anything. */
const NO_FAILURE = Symbol('no-failure');

export class FakeIDBRequest {
    result: unknown = undefined;
    error: unknown = null;
    onsuccess: RequestHandler | null = null;
    onerror: RequestHandler | null = null;

    /** Deliver a success result on the next microtask, like the real API. */
    succeed(result: unknown): void {
        this.result = result;
        queueMicrotask(() => {
            this.onsuccess?.({ target: this });
        });
    }

    /** Deliver an error on the next microtask, like the real API. */
    fail(error: unknown): void {
        this.error = error;
        queueMicrotask(() => {
            this.onerror?.({ target: this });
        });
    }
}

class FakeIDBObjectStore {
    readonly #data = new Map<unknown, unknown>();

    /** A committed read — what a transaction started after this one sees. */
    readCommitted(key: unknown): unknown {
        return this.#data.get(key);
    }

    /** Apply one transaction's staged writes: deletes first, then puts. */
    commit(overlay: Map<unknown, unknown>, deleted: Set<unknown>): void {
        for (const key of deleted) {
            this.#data.delete(key);
        }
        for (const [key, value] of overlay) {
            this.#data.set(key, value);
        }
    }
}

/**
 * The store as one transaction sees it. Writes stage in an overlay and
 * only reach the shared store on commit — a failed or aborted
 * transaction rolls its writes back, exactly like the real API, instead
 * of leaving a half-applied delete or put behind. Reads see the
 * transaction's own writes first (read-your-writes), then committed data.
 */
class FakeIDBTransactionStore {
    readonly #base: FakeIDBObjectStore;
    readonly #factory: FakeIDBFactory;
    readonly #overlay = new Map<unknown, unknown>();
    readonly #deleted = new Set<unknown>();
    /** Called when one of this store's requests fails; set per transaction. */
    onRequestFailed: ((error: unknown) => void) | null = null;

    constructor(base: FakeIDBObjectStore, factory: FakeIDBFactory) {
        this.#base = base;
        this.#factory = factory;
    }

    put(value: unknown, key: unknown): FakeIDBRequest {
        const request = new FakeIDBRequest();
        const failure = this.#factory.takeNextRequestError();
        if (failure !== NO_FAILURE) {
            request.fail(failure);
            this.onRequestFailed?.(failure);
            return request;
        }
        this.#overlay.set(key, value);
        this.#deleted.delete(key);
        request.succeed(key);
        return request;
    }

    get(key: unknown): FakeIDBRequest {
        const request = new FakeIDBRequest();
        const failure = this.#factory.takeNextRequestError();
        if (failure !== NO_FAILURE) {
            request.fail(failure);
            this.onRequestFailed?.(failure);
            return request;
        }
        if (this.#overlay.has(key)) {
            request.succeed(this.#overlay.get(key));
        } else if (this.#deleted.has(key)) {
            request.succeed(undefined);
        } else {
            request.succeed(this.#base.readCommitted(key));
        }
        return request;
    }

    delete(key: unknown): FakeIDBRequest {
        const request = new FakeIDBRequest();
        const failure = this.#factory.takeNextRequestError();
        if (failure !== NO_FAILURE) {
            request.fail(failure);
            this.onRequestFailed?.(failure);
            return request;
        }
        this.#overlay.delete(key);
        this.#deleted.add(key);
        request.succeed(undefined);
        return request;
    }

    /** Move the staged writes into the shared store. Runs on commit only. */
    commit(): void {
        this.#base.commit(this.#overlay, this.#deleted);
    }
}

class FakeIDBTransaction {
    oncomplete: (() => void) | null = null;
    onerror: (() => void) | null = null;
    error: unknown = null;
    readonly #store: FakeIDBTransactionStore;
    /** True once onerror or oncomplete has been decided; guards double delivery. */
    #settled = false;
    /** True once a request failure aborted this transaction. */
    #aborted = false;

    constructor(store: FakeIDBTransactionStore, failError: unknown = NO_FAILURE) {
        this.#store = store;
        store.onRequestFailed = (error) => this.notifyRequestFailed(error);
        // Fire after the current synchronous work, so storage.ts has set
        // oncomplete/onerror by the time anything runs — mirroring the real
        // ordering. The first microtask only *schedules* oncomplete, one
        // tick later, so a request handler (queued in the same synchronous
        // turn, after this constructor) always runs first: on a request
        // failure the transaction aborts and oncomplete never fires.
        queueMicrotask(() => {
            if (this.#settled) {
                return;
            }
            if (failError !== NO_FAILURE) {
                // The transaction failed: the staged writes are discarded,
                // never committed — the real API rolls back with it.
                this.#settled = true;
                this.error = failError;
                this.onerror?.();
                return;
            }
            queueMicrotask(() => {
                if (this.#settled || this.#aborted) {
                    return;
                }
                this.#settled = true;
                this.#store.commit();
                this.oncomplete?.();
            });
        });
    }

    /** A request in this transaction failed: abort, firing onerror, not oncomplete. */
    notifyRequestFailed(error: unknown): void {
        if (this.#settled || this.#aborted) {
            return;
        }
        // Mark aborted only — not settled: the transaction's own error
        // (from the injected failure, if any) still fires first from the
        // already-queued microtask, and oncomplete is suppressed by the
        // #aborted check when its turn comes. Settling here instead would
        // swallow the transaction error and let the request error win.
        this.#aborted = true;
        this.error = error;
        queueMicrotask(() => {
            this.onerror?.();
        });
    }

    objectStore(_name: string): FakeIDBTransactionStore {
        return this.#store;
    }
}

export class FakeIDBDatabase {
    readonly #stores = new Map<string, FakeIDBObjectStore>();
    readonly #factory: FakeIDBFactory;
    /** How many times close() ran — lets tests assert close-on-complete. */
    closeCount = 0;
    readonly objectStoreNames = {
        contains: (name: string): boolean => this.#stores.has(name),
    };

    constructor(factory: FakeIDBFactory) {
        this.#factory = factory;
    }

    createObjectStore(name: string): FakeIDBObjectStore {
        const store = new FakeIDBObjectStore();
        this.#stores.set(name, store);
        return store;
    }

    transaction(storeName: string, _mode: IDBTransactionMode): FakeIDBTransaction {
        const store = this.#stores.get(storeName);
        if (store === undefined) {
            throw new Error(`No such object store: ${storeName}`);
        }
        return new FakeIDBTransaction(
            new FakeIDBTransactionStore(store, this.#factory),
            this.#factory.takeNextTransactionError(),
        );
    }

    close(): void {
        // In-memory: nothing to close; the count is the observable effect.
        this.closeCount += 1;
    }
}

class FakeIDBOpenRequest extends FakeIDBRequest {
    onupgradeneeded: RequestHandler | null = null;

    constructor(database: FakeIDBDatabase, isNew: boolean, failError: unknown = NO_FAILURE) {
        super();
        this.result = database;
        if (failError !== NO_FAILURE) {
            this.error = failError;
            queueMicrotask(() => {
                this.onerror?.({ target: this });
            });
            return;
        }
        queueMicrotask(() => {
            if (isNew) {
                this.onupgradeneeded?.({ target: this });
            }
            this.onsuccess?.({ target: this });
        });
    }
}

class FakeIDBFactory {
    readonly #databases = new Map<string, FakeIDBDatabase>();
    #nextOpenError: unknown = NO_FAILURE;
    #nextTransactionError: unknown = NO_FAILURE;
    #nextRequestError: unknown = NO_FAILURE;

    open(name: string, _version?: number): FakeIDBOpenRequest {
        const openError = this.takeNextOpenError();
        const existing = this.#databases.get(name);
        if (existing !== undefined) {
            return new FakeIDBOpenRequest(existing, false, openError);
        }
        const database = new FakeIDBDatabase(this);
        // A failed open creates nothing: a later retry must still see a
        // fresh database and run onupgradeneeded, as the real API does.
        if (openError === NO_FAILURE) {
            this.#databases.set(name, database);
        }
        return new FakeIDBOpenRequest(database, true, openError);
    }

    /** The live database instance, if one has been opened — no side effects. */
    peekDatabase(name: string): FakeIDBDatabase | undefined {
        return this.#databases.get(name);
    }

    /** Arm the next open() to fail with this error (one-shot). */
    failNextOpen(error: unknown): void {
        this.#nextOpenError = error;
    }

    /** Arm the next transaction() to fail with this error (one-shot). */
    failNextTransaction(error: unknown): void {
        this.#nextTransactionError = error;
    }

    /** Arm the next store put/get/delete to fail with this error (one-shot). */
    failNextRequest(error: unknown): void {
        this.#nextRequestError = error;
    }

    takeNextOpenError(): unknown {
        const error = this.#nextOpenError;
        this.#nextOpenError = NO_FAILURE;
        return error;
    }

    takeNextTransactionError(): unknown {
        const error = this.#nextTransactionError;
        this.#nextTransactionError = NO_FAILURE;
        return error;
    }

    takeNextRequestError(): unknown {
        const error = this.#nextRequestError;
        this.#nextRequestError = NO_FAILURE;
        return error;
    }

    reset(): void {
        this.#databases.clear();
        this.#nextOpenError = NO_FAILURE;
        this.#nextTransactionError = NO_FAILURE;
        this.#nextRequestError = NO_FAILURE;
    }
}

export const fakeIndexedDB = new FakeIDBFactory();

/** Point the global indexedDB at the in-memory stand-in. */
export function installFakeIndexedDB(): void {
    (globalThis as unknown as { indexedDB: FakeIDBFactory }).indexedDB = fakeIndexedDB;
}

/** Drop every fake database, so each test starts from empty storage. */
export function resetFakeIndexedDB(): void {
    fakeIndexedDB.reset();
}

/** Install the stand-in and clear it before every test in the file. */
export function useFakeIndexedDB(): void {
    beforeEach(() => {
        installFakeIndexedDB();
        resetFakeIndexedDB();
    });
}
