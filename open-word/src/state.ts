/**
 * Open Word's single state owner.
 *
 * The embedded SuperDoc editor owns the document model; this class owns
 * only the host shell's view of it — file name, dirty flag, page count,
 * status line, and the pending replacement action waiting on the
 * confirmation dialog. Every mutation goes through an explicit method
 * and notifies subscribers once, so header/status rendering has one
 * entry point instead of scattered DOM writes.
 */
import { CONFIG } from './config';
import { displayFileName } from './files';

export type PendingAction = 'new' | 'open' | null;

export type DocumentStateSnapshot = {
    fileName: string;
    dirty: boolean;
    pageCount: number;
    status: string;
    statusIsError: boolean;
    pendingAction: PendingAction;
    busy: boolean;
};

type Listener = (snapshot: DocumentStateSnapshot) => void;

export class DocumentState {
    #snapshot: DocumentStateSnapshot = {
        fileName: CONFIG.DEFAULT_FILE_NAME,
        dirty: false,
        pageCount: 0,
        status: 'Loading…',
        statusIsError: false,
        pendingAction: null,
        busy: true,
    };
    #listeners = new Set<Listener>();

    /** Current immutable-by-convention snapshot for rendering. */
    get snapshot(): DocumentStateSnapshot {
        return this.#snapshot;
    }

    /** Subscribe to state changes; returns the unsubscribe function. */
    subscribe(listener: Listener): () => void {
        this.#listeners.add(listener);
        return () => this.#listeners.delete(listener);
    }

    #update(patch: Partial<DocumentStateSnapshot>): void {
        this.#snapshot = { ...this.#snapshot, ...patch };
        for (const listener of this.#listeners) {
            listener(this.#snapshot);
        }
    }

    /** A document finished loading (new, restored, or opened). */
    documentLoaded(fileName: string, status: string): void {
        this.#update({
            fileName: displayFileName(fileName),
            dirty: false,
            pageCount: 0,
            status,
            statusIsError: false,
            pendingAction: null,
            busy: false,
        });
    }

    /** The engine reports edits appearing, or a download clearing them. */
    setDirty(dirty: boolean): void {
        if (this.#snapshot.dirty !== dirty) {
            this.#update({ dirty });
        }
    }

    /**
     * Page count from the engine's pagination. The count comes from
     * inside the document's layout, so it is floored and clamped at
     * zero before it reaches the footer.
     */
    setPageCount(pageCount: number): void {
        if (!Number.isFinite(pageCount)) {
            return;
        }
        const clean = Math.max(0, Math.floor(pageCount));
        if (this.#snapshot.pageCount !== clean) {
            this.#update({ pageCount: clean });
        }
    }

    /** Normal status-line message. */
    setStatus(status: string): void {
        this.#update({ status, statusIsError: false });
    }

    /** Error status-line message (rendered with alert styling). */
    setError(status: string): void {
        this.#update({ status, statusIsError: true, busy: false });
    }

    /** Busy flag for load/save operations; disables host actions. */
    setBusy(busy: boolean, status?: string): void {
        this.#update(status === undefined ? { busy } : { busy, status, statusIsError: false });
    }

    /**
     * Ask whether replacing the document needs confirmation. Only a
     * dirty document does: a clean one is already downloaded or
     * untouched, so replacing it loses nothing. A dirty document is
     * autosaved locally, but the user has not kept a file copy yet, so
     * replacing it still deserves the Word-style prompt.
     */
    needsReplaceConfirmation(): boolean {
        return this.#snapshot.dirty;
    }

    /** Remember which replacement the confirmation dialog is deciding. */
    setPendingAction(action: PendingAction): void {
        this.#update({ pendingAction: action });
    }
}
