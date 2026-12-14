/**
 * Adapter between Open Word's host shell and the SuperDoc engine.
 *
 * Keeping every engine option in this one module matters for privacy:
 * SuperDoc's document-open telemetry is enabled by default, so the
 * switch that turns it off lives here, once, and cannot be forgotten by
 * a later feature that mounts a second editor. The same goes for what
 * is deliberately absent — no collaboration source, no AI module, no
 * proofing provider, no image-upload handler, no font pack — so the
 * document never leaves the device. The engine is dynamically imported
 * so the host shell paints before the large editor bundle arrives.
 */
import type { SuperDoc } from 'superdoc';
import { CONFIG } from './config';
import { exportStem } from './files';

export type EditorCallbacks = {
    /** The document changed (typing, formatting, comments, …). */
    onUpdate: () => void;
    /** Pagination settled on a new total page count. */
    onPageCount: (totalPages: number) => void;
    /** A non-fatal engine error after the document was ready. */
    onError: (message: string) => void;
};

/**
 * One mounted SuperDoc instance plus the host's lifecycle promises.
 *
 * SuperDoc's constructor returns before the document is ready, and load
 * failures surface through callbacks rather than a rejected promise, so
 * this wrapper turns "ready or failed" into one promise the shell can
 * await — with a timeout, because a hung load must roll back instead of
 * wedging the shell. Replacing a document destroys and remounts rather
 * than using the engine's in-place replace: the shell keeps the
 * previous document's bytes and can remount them if the new document
 * fails, which an in-place replace cannot guarantee.
 */
export class WordEditor {
    #instance: SuperDoc;
    #acceptUpdates = false;
    #destroyed = false;

    private constructor(instance: SuperDoc, ready: Promise<void>) {
        this.#instance = instance;
        // Updates that fire while the document is still loading (the
        // engine normalising styles, laying out pages) are not user
        // edits; only start reporting changes once ready has resolved.
        void ready.then(
            () => {
                this.#acceptUpdates = true;
            },
            () => undefined,
        );
    }

    /**
     * Mount an editor showing `bytes`, or a blank document when `bytes`
     * is null. Resolves once the engine reports the document ready;
     * rejects on an engine exception/content error before ready, or
     * after the ready timeout.
     */
    static async create(
        editorHost: HTMLElement,
        toolbarHost: HTMLElement,
        bytes: Uint8Array | null,
        fileName: string,
        callbacks: EditorCallbacks,
    ): Promise<WordEditor> {
        const { SuperDoc: SuperDocEngine } = await import('superdoc');

        let settleReady: (() => void) | null = null;
        let failReady: ((error: Error) => void) | null = null;
        const ready = new Promise<void>((resolve, reject) => {
            settleReady = resolve;
            failReady = reject;
        });
        const timeout = window.setTimeout(() => {
            failReady?.(new Error('The document took too long to open.'));
        }, CONFIG.EDITOR_READY_TIMEOUT_MS);
        void ready.then(
            () => window.clearTimeout(timeout),
            () => window.clearTimeout(timeout),
        );

        let editor: WordEditor | null = null;
        const reportError = (message: string): void => {
            // Before ready, an engine error fails the load so the shell
            // can roll back. After ready, the document is usable and the
            // error is only surfaced on the status line.
            if (editor === null || !editor.#acceptUpdates) {
                failReady?.(new Error(message));
            } else {
                callbacks.onError(message);
            }
        };

        const instance = new SuperDocEngine({
            selector: editorHost,
            // Bytes, never a URL: a URL document would be fetched, and
            // Open Word makes no network requests. Omitting the
            // document opens the engine's blank DOCX.
            document:
                bytes === null
                    ? undefined
                    : new Blob([bytes.slice()], {
                          type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                      }),
            documentMode: 'editing',
            // Comment and tracked-change author. A generic name, not a
            // personal one: it is written into exported .docx files.
            user: { name: 'Open Word User' },
            // Fallback export name; the shell always passes an explicit
            // exportedName as well.
            title: exportStem(fileName),
            // The shell is a fixed-height app frame; contained mode
            // scrolls inside the editor host instead of growing the page.
            contained: true,
            // REQUIRED for local-only: document-open telemetry is on by
            // default in SuperDoc 2.40.0 and posts to the vendor's
            // endpoint each time a document becomes ready.
            telemetry: { enabled: false },
            // No collaboration (omitted), no AI module (omitted), no
            // proofing provider (omitted, and off by default), no
            // handleImageUpload (omitted, so inserted images embed in
            // the document instead of uploading), no font pack (system
            // fonts; nothing is fetched).
            ui: {
                toolbar: { container: toolbarHost },
                // Built-in find/replace, intercepting Cmd/Ctrl+F the
                // way Word does. Comments and the context menu keep
                // their defaults because they are local document
                // features, not services.
                search: true,
            },
            onReady: () => settleReady?.(),
            onEditorUpdate: (event) => {
                if (editor !== null && editor.#acceptUpdates && !event.isRemote) {
                    callbacks.onUpdate();
                }
            },
            onPaginationUpdate: ({ totalPages }) => callbacks.onPageCount(totalPages),
            onException: () => reportError('The document could not be opened.'),
            onContentError: () => reportError('The document content could not be read.'),
        });

        editor = new WordEditor(instance, ready);
        try {
            await ready;
        } catch (error) {
            editor.destroy();
            throw error;
        }
        return editor;
    }

    /**
     * Serialise the current document to .docx bytes without triggering
     * a browser download. Used for both Download (the shell saves the
     * bytes itself, under a name it controls) and autosave.
     */
    async exportBytes(fileName: string): Promise<Uint8Array> {
        const blob = await this.#instance.export({
            exportType: ['docx'],
            exportedName: exportStem(fileName),
            triggerDownload: false,
        });
        return new Uint8Array(await blob.arrayBuffer());
    }

    /** Move keyboard focus into the document. */
    focus(): void {
        if (!this.#destroyed) {
            this.#instance.focus();
        }
    }

    /** Tear the instance down; the shell clears the host elements. */
    destroy(): void {
        if (!this.#destroyed) {
            this.#destroyed = true;
            this.#acceptUpdates = false;
            this.#instance.destroy();
        }
    }
}
