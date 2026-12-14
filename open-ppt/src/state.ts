/**
 * Open PPT's single state owner.
 *
 * The embedded viewer owns the document model; this class owns only the
 * host shell's view of it — file name, dirty flag, slide count, status
 * line, and the pending replacement action waiting on the confirmation
 * dialog. Every mutation goes through an explicit method and notifies
 * subscribers once, so the header/status rendering has one entry point
 * instead of scattered DOM writes.
 */
import { CONFIG } from './config';
import { displayFileName } from './files';

export type PendingAction = 'new' | 'open' | null;

export type PresentationStateSnapshot = {
    fileName: string;
    dirty: boolean;
    slideCount: number;
    status: string;
    statusIsError: boolean;
    pendingAction: PendingAction;
    busy: boolean;
};

type Listener = (snapshot: PresentationStateSnapshot) => void;

export class PresentationState {
    #snapshot: PresentationStateSnapshot = {
        fileName: CONFIG.DEFAULT_FILE_NAME,
        dirty: false,
        slideCount: 0,
        status: 'Loading…',
        statusIsError: false,
        pendingAction: null,
        busy: true,
    };
    #listeners = new Set<Listener>();

    /** Current immutable-by-convention snapshot for rendering. */
    get snapshot(): PresentationStateSnapshot {
        return this.#snapshot;
    }

    /** Subscribe to state changes; returns the unsubscribe function. */
    subscribe(listener: Listener): () => void {
        this.#listeners.add(listener);
        return () => this.#listeners.delete(listener);
    }

    #update(patch: Partial<PresentationStateSnapshot>): void {
        this.#snapshot = { ...this.#snapshot, ...patch };
        for (const listener of this.#listeners) {
            listener(this.#snapshot);
        }
    }

    /** A deck finished loading (new, restored, or opened). */
    deckLoaded(fileName: string, slideCount: number, status: string): void {
        this.#update({
            fileName: displayFileName(fileName),
            dirty: false,
            slideCount: Math.max(0, Math.floor(slideCount)),
            status,
            statusIsError: false,
            pendingAction: null,
            busy: false,
        });
    }

    /** The engine reports unsaved edits appearing or clearing. */
    setDirty(dirty: boolean): void {
        if (this.#snapshot.dirty !== dirty) {
            this.#update({ dirty });
        }
    }

    /** Slide count changed inside the engine (add/delete/load). */
    setSlideCount(slideCount: number): void {
        const clean = Math.max(0, Math.floor(slideCount));
        if (this.#snapshot.slideCount !== clean) {
            this.#update({ slideCount: clean });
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
     * Ask whether replacing the deck needs confirmation. Only a dirty
     * deck does: a clean deck is already autosaved and downloadable, so
     * replacing it loses nothing the user has not already kept.
     */
    needsReplaceConfirmation(): boolean {
        return this.#snapshot.dirty;
    }

    /** Remember which replacement the confirmation dialog is deciding. */
    setPendingAction(action: PendingAction): void {
        this.#update({ pendingAction: action });
    }
}
