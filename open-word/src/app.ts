/**
 * Open Word host shell: header actions, file open/new/download,
 * confirmation dialog, drag-and-drop, status line, and autosave wiring.
 *
 * The document itself lives in the embedded SuperDoc editor; this class
 * owns the shell state (via DocumentState) and the byte snapshots used
 * for autosave and load rollback. File names and error messages are
 * always written with textContent — never innerHTML — because both can
 * contain untrusted text from a picked file.
 */
import { CONFIG, FILE_INPUT_ACCEPT } from './config';
import {
    displayFileName,
    downloadFileName,
    validateDocumentBytes,
    validatePickedFile,
} from './files';
import { DocumentState, type PendingAction } from './state';
import { loadSavedDocument, saveDocument } from './storage';
import { WordEditor } from './editor';

type Elements = {
    fileName: HTMLElement;
    status: HTMLElement;
    pageCount: HTMLElement;
    toolbarHost: HTMLElement;
    editorHost: HTMLElement;
    fileInput: HTMLInputElement;
    dialog: HTMLDialogElement;
    dialogFileName: HTMLElement;
    buttons: HTMLButtonElement[];
};

function requireElement<T extends HTMLElement>(selector: string): T {
    const element = document.querySelector<T>(selector);
    if (element === null) {
        throw new Error(`Open Word shell is missing ${selector}`);
    }
    return element;
}

export class App {
    readonly #state = new DocumentState();
    #elements: Elements | null = null;
    #editor: WordEditor | null = null;
    #pendingFile: File | null = null;
    #autosaveTimer: number | null = null;
    #autosaveSequence = 0;
    // Bytes of the document currently on screen, as last loaded or
    // exported. This is the rollback snapshot if a replacement load
    // fails halfway: the shell remounts these bytes so a bad file can
    // never leave the user staring at a broken editor.
    #currentBytes: Uint8Array | null = null;
    // Latest page count the engine reported. Pagination can settle
    // before the load finishes, so the count is buffered here and
    // applied after documentLoaded resets the shell state.
    #lastPageCount = 0;

    /** Mount the shell, restore the autosaved document, or start blank. */
    async start(spriteUrl: string): Promise<void> {
        this.#elements = {
            fileName: requireElement('#document-name'),
            status: requireElement('#status'),
            pageCount: requireElement('#page-count'),
            toolbarHost: requireElement('#toolbar-host'),
            editorHost: requireElement('#editor-host'),
            fileInput: requireElement<HTMLInputElement>('#open-file-input'),
            dialog: requireElement<HTMLDialogElement>('#replace-dialog'),
            dialogFileName: requireElement('#replace-file-name'),
            buttons: [...document.querySelectorAll<HTMLButtonElement>('[data-action]')],
        };
        this.#wireIcons(spriteUrl);
        this.#wireEvents();
        this.#state.subscribe(() => this.#render());
        this.#render();

        try {
            const saved = await loadSavedDocument().catch(() => null);
            if (saved !== null) {
                await this.#loadDocument(
                    saved.bytes,
                    saved.fileName,
                    `Restored autosaved “${displayFileName(saved.fileName)}”.`,
                );
            } else {
                await this.#loadDocument(
                    null,
                    CONFIG.DEFAULT_FILE_NAME,
                    'New document ready. Files stay on this device.',
                );
            }
        } catch (error) {
            console.error('Failed to start Open Word.', error);
            this.#state.setError('Open Word failed to load — see the browser console.');
        }
    }

    #wireIcons(spriteUrl: string): void {
        // Icons are real SVG files (assets/icons/sprite.svg); the host
        // only points each <use> at its symbol.
        for (const use of document.querySelectorAll<SVGUseElement>('[data-icon]')) {
            use.setAttribute('href', `${spriteUrl}#${use.dataset.icon ?? ''}`);
        }
    }

    #wireEvents(): void {
        const elements = this.#elements;
        if (elements === null) {
            return;
        }
        elements.fileInput.accept = FILE_INPUT_ACCEPT;
        elements.fileInput.addEventListener('change', () => {
            const file = elements.fileInput.files?.[0] ?? null;
            // Reset so picking the same file twice still fires change.
            elements.fileInput.value = '';
            if (file !== null) {
                void this.#requestOpen(file);
            }
        });

        document.addEventListener('click', (event) => {
            const button = (event.target as HTMLElement).closest<HTMLButtonElement>(
                '[data-action]',
            );
            if (button === null || button.disabled) {
                return;
            }
            void this.#handleAction(button.dataset.action ?? '');
        });

        elements.dialog.addEventListener('close', () => {
            void this.#handleDialogClose(elements.dialog.returnValue);
            elements.dialog.returnValue = '';
        });

        // Drag-and-drop anywhere on the shell. preventDefault on
        // dragover is what allows the drop; the class gives feedback.
        window.addEventListener('dragover', (event) => {
            event.preventDefault();
            document.body.classList.add('dragging-file');
        });
        window.addEventListener('dragleave', (event) => {
            if (event.relatedTarget === null) {
                document.body.classList.remove('dragging-file');
            }
        });
        window.addEventListener('drop', (event) => {
            event.preventDefault();
            document.body.classList.remove('dragging-file');
            const file = event.dataTransfer?.files?.[0] ?? null;
            if (file !== null) {
                void this.#requestOpen(file);
            }
        });

        window.addEventListener('beforeunload', (event) => {
            // Autosave is debounced; warn only while edits are unsaved
            // and un-downloaded, matching Word's close prompt.
            if (this.#state.snapshot.dirty) {
                event.preventDefault();
            }
        });
    }

    #render(): void {
        const elements = this.#elements;
        if (elements === null) {
            return;
        }
        const snapshot = this.#state.snapshot;
        elements.fileName.textContent = snapshot.fileName;
        elements.status.textContent = snapshot.status;
        elements.status.classList.toggle('status-error', snapshot.statusIsError);
        elements.pageCount.textContent =
            snapshot.pageCount > 0
                ? `${snapshot.pageCount} ${snapshot.pageCount === 1 ? 'page' : 'pages'}`
                : '';
        document.title = `${snapshot.dirty ? '• ' : ''}${snapshot.fileName} — Open Word`;
        for (const button of elements.buttons) {
            button.disabled = snapshot.busy;
        }
    }

    async #handleAction(action: string): Promise<void> {
        switch (action) {
            case 'new':
                await this.#requestNew();
                break;
            case 'open':
                this.#elements?.fileInput.click();
                break;
            case 'download':
                await this.#download();
                break;
            default:
                break;
        }
    }

    async #requestNew(): Promise<void> {
        if (this.#state.needsReplaceConfirmation()) {
            this.#pendingFile = null;
            this.#showReplaceDialog('new');
            return;
        }
        await this.#newDocument();
    }

    async #requestOpen(file: File): Promise<void> {
        // Validate before confirmation so a bad pick never prompts.
        const picked = validatePickedFile(file);
        if (!picked.ok) {
            this.#state.setError(picked.message);
            return;
        }
        if (this.#state.needsReplaceConfirmation()) {
            this.#pendingFile = file;
            this.#showReplaceDialog('open');
            return;
        }
        await this.#openFile(file);
    }

    #showReplaceDialog(action: Exclude<PendingAction, null>): void {
        const elements = this.#elements;
        if (elements === null) {
            return;
        }
        this.#state.setPendingAction(action);
        elements.dialogFileName.textContent = this.#state.snapshot.fileName;
        if (!elements.dialog.open) {
            elements.dialog.showModal();
        }
    }

    async #handleDialogClose(returnValue: string): Promise<void> {
        const action = this.#state.snapshot.pendingAction;
        const pendingFile = this.#pendingFile;
        this.#pendingFile = null;
        this.#state.setPendingAction(null);
        if (action === null || returnValue === 'cancel' || returnValue === '') {
            return;
        }
        if (returnValue === 'save') {
            await this.#download();
        }
        if (action === 'new') {
            await this.#newDocument();
        } else if (pendingFile !== null) {
            await this.#openFile(pendingFile);
        }
    }

    async #newDocument(): Promise<void> {
        this.#state.setBusy(true, 'Creating a new document…');
        try {
            await this.#loadDocument(null, CONFIG.DEFAULT_FILE_NAME, 'New document ready.');
            this.#editor?.focus();
        } catch (error) {
            console.error('Open Word could not create a document.', error);
            this.#state.setError('Open Word could not create a new document.');
        }
    }

    async #openFile(file: File): Promise<void> {
        const picked = validatePickedFile(file);
        if (!picked.ok) {
            this.#state.setError(picked.message);
            return;
        }
        this.#state.setBusy(true, `Opening “${displayFileName(file.name)}”…`);
        try {
            const bytes = new Uint8Array(await file.arrayBuffer());
            const checked = validateDocumentBytes(bytes);
            if (!checked.ok) {
                this.#state.setError(checked.message);
                return;
            }
            await this.#loadDocument(
                bytes,
                displayFileName(file.name),
                `Opened “${displayFileName(file.name)}”.`,
            );
            this.#editor?.focus();
        } catch (error) {
            console.error('Open Word could not open the file.', error);
            this.#state.setError(
                `Open Word could not open “${displayFileName(file.name)}”. The current document is unchanged.`,
            );
        } finally {
            if (this.#state.snapshot.busy) {
                this.#state.setBusy(false);
            }
        }
    }

    /**
     * Replace the on-screen document with `bytes` (or a blank document
     * when null) by destroying and remounting the editor. If the new
     * document fails to load, the previous document's bytes are
     * remounted so the user keeps their work; the failure is rethrown
     * for the caller to report.
     */
    async #loadDocument(
        bytes: Uint8Array | null,
        fileName: string,
        status: string,
    ): Promise<void> {
        const elements = this.#elements;
        if (elements === null) {
            throw new Error('Shell is not ready');
        }
        // Refresh the rollback snapshot from the live editor first, so
        // unsaved edits are part of what a failed load restores.
        if (this.#editor !== null && this.#state.snapshot.dirty) {
            try {
                this.#currentBytes = await this.#editor.exportBytes(
                    this.#state.snapshot.fileName,
                );
            } catch {
                // Keep the older snapshot; rollback is best-effort and
                // must not block the load the user asked for.
            }
        }
        const previousBytes = this.#currentBytes;
        const previousName = this.#state.snapshot.fileName;
        this.#lastPageCount = 0;

        this.#teardownEditor();
        try {
            this.#editor = await WordEditor.create(
                elements.editorHost,
                elements.toolbarHost,
                bytes,
                fileName,
                this.#editorCallbacks(),
            );
        } catch (error) {
            this.#teardownEditor();
            if (previousBytes !== null) {
                // Roll back to the document that was on screen. Its
                // name and dirty state are restored by the caller path
                // only if this remount succeeds; if it also fails, the
                // original error is the one worth reporting.
                this.#editor = await WordEditor.create(
                    elements.editorHost,
                    elements.toolbarHost,
                    previousBytes,
                    previousName,
                    this.#editorCallbacks(),
                ).catch(() => null);
            }
            throw error;
        }

        this.#state.documentLoaded(fileName, status);
        this.#state.setPageCount(this.#lastPageCount);
        // A blank document has no bytes until the engine serialises it;
        // export once so autosave and rollback share the bytes-plus-name
        // path with opened documents.
        const snapshotBytes =
            bytes ?? (await this.#editor.exportBytes(fileName).catch(() => null));
        this.#currentBytes = snapshotBytes;
        if (snapshotBytes !== null) {
            this.#scheduleAutosave(snapshotBytes, fileName);
        }
    }

    #editorCallbacks() {
        return {
            onUpdate: () => {
                this.#state.setDirty(true);
                this.#scheduleAutosaveFromEditor();
            },
            onPageCount: (totalPages: number) => {
                this.#lastPageCount = totalPages;
                this.#state.setPageCount(totalPages);
            },
            onError: (message: string) => this.#state.setError(message),
        };
    }

    #teardownEditor(): void {
        const elements = this.#elements;
        this.#editor?.destroy();
        this.#editor = null;
        if (elements !== null) {
            // The engine renders into both hosts; clearing them after
            // destroy guarantees no stale toolbar or page survives into
            // the next mount. replaceChildren avoids innerHTML entirely.
            elements.toolbarHost.replaceChildren();
            elements.editorHost.replaceChildren();
        }
    }

    async #download(): Promise<void> {
        if (this.#editor === null) {
            return;
        }
        const name = downloadFileName(this.#state.snapshot.fileName);
        this.#state.setBusy(true, `Saving “${name}”…`);
        try {
            const bytes = await this.#editor.exportBytes(name);
            const checked = validateDocumentBytes(bytes);
            if (!checked.ok) {
                throw new Error(checked.message);
            }
            this.#currentBytes = bytes;
            const url = URL.createObjectURL(
                new Blob([bytes.slice()], {
                    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                }),
            );
            const link = document.createElement('a');
            link.href = url;
            link.download = name;
            document.body.append(link);
            link.click();
            link.remove();
            // Revoke after the click has been dispatched; revoking in
            // the same tick can cancel the download in some browsers.
            window.setTimeout(() => URL.revokeObjectURL(url), 0);
            this.#state.setDirty(false);
            this.#state.setStatus(`Saved “${name}”.`);
            this.#scheduleAutosave(bytes, this.#state.snapshot.fileName);
        } catch (error) {
            console.error('Open Word could not save the document.', error);
            this.#state.setError('Open Word could not save the document.');
        } finally {
            this.#state.setBusy(false);
        }
    }

    /**
     * Debounced autosave after an edit: export fresh bytes from the
     * editor, then write them. The sequence guard means only the newest
     * scheduled snapshot writes, so a burst of edits cannot let an older
     * serialisation land after a newer one.
     */
    #scheduleAutosaveFromEditor(): void {
        const sequence = ++this.#autosaveSequence;
        if (this.#autosaveTimer !== null) {
            window.clearTimeout(this.#autosaveTimer);
        }
        this.#autosaveTimer = window.setTimeout(() => {
            if (sequence !== this.#autosaveSequence || this.#editor === null) {
                return;
            }
            const fileName = this.#state.snapshot.fileName;
            void this.#editor
                .exportBytes(fileName)
                .then((bytes) => {
                    if (sequence !== this.#autosaveSequence) {
                        return;
                    }
                    this.#currentBytes = bytes;
                    this.#writeAutosave(bytes, fileName);
                })
                .catch((error: unknown) => {
                    console.error('Open Word autosave export failed.', error);
                    this.#state.setError(
                        'Autosave failed — download the document to keep a copy.',
                    );
                });
        }, CONFIG.AUTOSAVE_DEBOUNCE_MS);
    }

    /** Debounced autosave of bytes the shell already has. */
    #scheduleAutosave(bytes: Uint8Array, fileName: string): void {
        const sequence = ++this.#autosaveSequence;
        if (this.#autosaveTimer !== null) {
            window.clearTimeout(this.#autosaveTimer);
        }
        this.#autosaveTimer = window.setTimeout(() => {
            if (sequence !== this.#autosaveSequence) {
                return;
            }
            this.#writeAutosave(bytes, fileName);
        }, CONFIG.AUTOSAVE_DEBOUNCE_MS);
    }

    #writeAutosave(bytes: Uint8Array, fileName: string): void {
        // A document that grew past the cap is not autosaved: restore
        // would reject it anyway, and writing it would evict the last
        // good record. The status line tells the user to download.
        if (!validateDocumentBytes(bytes).ok) {
            this.#state.setError(
                'This document is too large to autosave — download it to keep a copy.',
            );
            return;
        }
        void saveDocument({ bytes, fileName, savedAt: Date.now() })
            .then(() => {
                if (!this.#state.snapshot.statusIsError) {
                    this.#state.setStatus(
                        `Autosaved locally at ${new Date().toLocaleTimeString()}.`,
                    );
                }
            })
            .catch((error: unknown) => {
                console.error('Open Word autosave failed.', error);
                this.#state.setError(
                    'Autosave failed — download the document to keep a copy.',
                );
            });
    }
}
