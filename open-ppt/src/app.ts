/**
 * Open PPT host shell: header actions, file open/new/download/present,
 * confirmation dialog, drag-and-drop, status line, and autosave wiring.
 *
 * The document itself lives in the embedded viewer; this class owns the
 * shell state (via PresentationState) and the byte snapshots used for
 * autosave. File names and error messages are always written with
 * textContent — never innerHTML — because both can contain untrusted
 * text from a picked file.
 */
import { CONFIG, FILE_INPUT_ACCEPT } from './config';
import {
    displayFileName,
    downloadFileName,
    validatePickedFile,
    validatePresentationBytes,
} from './files';
import { PresentationState, type PendingAction } from './state';
import { loadSavedPresentation, savePresentation } from './storage';
import {
    createBlankPresentationBytes,
    createViewer,
    type PptxViewerInstance,
} from './viewer';

type Elements = {
    fileName: HTMLElement;
    status: HTMLElement;
    viewerHost: HTMLElement;
    fileInput: HTMLInputElement;
    dialog: HTMLDialogElement;
    dialogFileName: HTMLElement;
    buttons: HTMLButtonElement[];
};

function requireElement<T extends HTMLElement>(selector: string): T {
    const element = document.querySelector<T>(selector);
    if (element === null) {
        throw new Error(`Open PPT shell is missing ${selector}`);
    }
    return element;
}

export class App {
    readonly #state = new PresentationState();
    #elements: Elements | null = null;
    #viewer: PptxViewerInstance | null = null;
    #pendingFile: File | null = null;
    #autosaveTimer: number | null = null;
    #autosaveSequence = 0;
    // Loads the host initiated; an onLoad beyond these came from the
    // engine's own File > New, which the host adopts as a fresh deck.
    #expectedLoads = 0;

    /** Mount the shell, restore the autosaved deck, or start blank. */
    async start(spriteUrl: string): Promise<void> {
        this.#elements = {
            fileName: requireElement('#deck-name'),
            status: requireElement('#status'),
            viewerHost: requireElement('#viewer-host'),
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
            const saved = await loadSavedPresentation().catch(() => null);
            const bytes = saved?.bytes ?? (await createBlankPresentationBytes());
            const fileName = saved?.fileName ?? CONFIG.DEFAULT_FILE_NAME;
            this.#expectedLoads += 1;
            this.#viewer = await createViewer(
                this.#elements.viewerHost,
                bytes,
                fileName,
                {
                    onLoad: (slideCount) => this.#handleEngineLoad(slideCount),
                    onError: (message) => this.#state.setError(message),
                    onDirtyChange: (dirty) => this.#state.setDirty(dirty),
                    onContentChange: (content) => {
                        this.#state.setDirty(true);
                        this.#scheduleAutosave(content);
                    },
                    onSlideCountChange: (count) => this.#state.setSlideCount(count),
                    onOpenFile: () => this.#elements?.fileInput.click(),
                },
            );
            this.#state.deckLoaded(
                fileName,
                this.#viewer.getSlideCount(),
                saved === null
                    ? 'New presentation ready. Files stay on this device.'
                    : `Restored autosaved “${displayFileName(fileName)}”.`,
            );
            if (saved === null) {
                this.#scheduleAutosave(bytes);
            }
        } catch (error) {
            console.error('Failed to start Open PPT.', error);
            this.#state.setError('Open PPT failed to load — see the browser console.');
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
            // and un-downloaded, matching PowerPoint's close prompt.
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
        document.title = `${snapshot.dirty ? '• ' : ''}${snapshot.fileName} — Open PPT`;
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
            case 'present':
                await this.#present();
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
        await this.#newDeck();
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
            await this.#newDeck();
        } else if (pendingFile !== null) {
            await this.#openFile(pendingFile);
        }
    }

    async #newDeck(): Promise<void> {
        this.#state.setBusy(true, 'Creating a new presentation…');
        try {
            const bytes = await createBlankPresentationBytes();
            await this.#loadBytes(bytes, CONFIG.DEFAULT_FILE_NAME, 'New presentation ready.');
        } catch (error) {
            console.error('Open PPT could not create a presentation.', error);
            this.#state.setError('Open PPT could not create a new presentation.');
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
            const checked = validatePresentationBytes(bytes, picked.extension);
            if (!checked.ok) {
                this.#state.setError(checked.message);
                return;
            }
            await this.#loadBytes(
                bytes,
                displayFileName(file.name),
                `Opened “${displayFileName(file.name)}”.`,
            );
        } catch (error) {
            console.error('Open PPT could not open the file.', error);
            this.#state.setError(
                `Open PPT could not open “${displayFileName(file.name)}”. The current presentation is unchanged.`,
            );
        } finally {
            if (this.#state.snapshot.busy) {
                this.#state.setBusy(false);
            }
        }
    }

    async #loadBytes(bytes: Uint8Array, fileName: string, status: string): Promise<void> {
        if (this.#viewer === null) {
            throw new Error('Viewer is not ready');
        }
        this.#expectedLoads += 1;
        await this.#viewer.loadFile(bytes);
        this.#state.deckLoaded(fileName, this.#viewer.getSlideCount(), status);
        this.#scheduleAutosave(bytes);
    }

    #handleEngineLoad(slideCount: number): void {
        if (this.#expectedLoads > 0) {
            this.#expectedLoads -= 1;
            return;
        }
        // Engine File > New replaced the deck behind the host's back;
        // adopt it as an untitled deck and autosave its bytes.
        this.#state.deckLoaded(CONFIG.DEFAULT_FILE_NAME, slideCount, 'New presentation ready.');
        void this.#viewer
            ?.getContent()
            .then((bytes) => this.#scheduleAutosave(bytes))
            .catch(() => undefined);
    }

    async #download(): Promise<void> {
        if (this.#viewer === null) {
            return;
        }
        const name = downloadFileName(this.#state.snapshot.fileName);
        this.#state.setBusy(true, `Saving “${name}”…`);
        try {
            await this.#viewer.downloadPptx(name);
            this.#state.setDirty(false);
            this.#state.setStatus(`Saved “${name}”.`);
        } catch (error) {
            console.error('Open PPT could not save the presentation.', error);
            this.#state.setError('Open PPT could not save the presentation.');
        } finally {
            this.#state.setBusy(false);
        }
    }

    async #present(): Promise<void> {
        if (this.#viewer === null) {
            return;
        }
        try {
            await this.#viewer.enterPresentation();
        } catch (error) {
            console.error('Open PPT could not start the presentation.', error);
            this.#state.setError('Open PPT could not start the presentation.');
        }
    }

    #scheduleAutosave(bytes: Uint8Array): void {
        const sequence = ++this.#autosaveSequence;
        if (this.#autosaveTimer !== null) {
            window.clearTimeout(this.#autosaveTimer);
        }
        const fileName = this.#state.snapshot.fileName;
        this.#autosaveTimer = window.setTimeout(() => {
            // Only the newest snapshot writes; a burst of edits must not
            // let an older serialisation land after a newer one.
            if (sequence !== this.#autosaveSequence) {
                return;
            }
            void savePresentation({ bytes, fileName, savedAt: Date.now() })
                .then(() => {
                    if (!this.#state.snapshot.statusIsError) {
                        this.#state.setStatus(
                            `Autosaved locally at ${new Date().toLocaleTimeString()}.`,
                        );
                    }
                })
                .catch((error: unknown) => {
                    console.error('Open PPT autosave failed.', error);
                    this.#state.setError(
                        'Autosave failed — download the presentation to keep a copy.',
                    );
                });
        }, CONFIG.AUTOSAVE_DEBOUNCE_MS);
    }
}
