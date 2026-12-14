/**
 * The App: the single state owner for the whole page.
 * It owns the Univer instance, the workbook, and the shell; every change goes
 * through an explicit action (saveWorkbook, exportXlsx, resetWorkbook).
 * The formula engine runs on the main thread (no workerURL): the preset only
 * uses a worker when one is given, and the Phase 1 proof of concept does not
 * need one.
 */
import { createUniver, LocaleType, mergeLocales } from '@univerjs/presets';
import type { FUniver, Univer } from '@univerjs/presets';
import type { FWorkbook } from '@univerjs/preset-sheets-core';
import { UniverSheetsCorePreset } from '@univerjs/preset-sheets-core';
import UniverPresetSheetsCoreEnUS from '@univerjs/preset-sheets-core/locales/en-US';
import { UniverSheetsConditionalFormattingPlugin } from '@univerjs/sheets-conditional-formatting';
import UniverSheetsConditionalFormattingEnUS from '@univerjs/sheets-conditional-formatting/locale/en-US';
import {
    AddDataBarConditionalRuleCommand,
    AddIconSetConditionalRuleCommand,
    SheetsConditionalFormattingUIMenuSchema,
    UniverSheetsConditionalFormattingUIPlugin,
} from '@univerjs/sheets-conditional-formatting-ui';
import UniverSheetsConditionalFormattingUIEnUS from '@univerjs/sheets-conditional-formatting-ui/locale/en-US';
import { IMenuManagerService, RibbonInsertGroup } from '@univerjs/ui';
import type { IMenuItem } from '@univerjs/ui';
import { ICommandService } from '@univerjs/core';
import type { ICellData, IWorkbookData } from '@univerjs/core';
import { CONFIG } from './config';
import { buildBlankWorkbookSnapshot } from './blank-workbook';
import { deleteSnapshot, loadSnapshot, saveSavedSolvers, saveSnapshot } from './storage';
import { exportSnapshotToXlsx } from './exporter';
import { readXlsxFile } from './importer';
import type { ImportedSolverParams } from './importer';
import {
    clearStoredCredential,
    decodeCredential,
    disableGoogleAutoSelect,
    isSignInConfigured,
    loadStoredUser,
    promptGoogleSignIn,
    renderGoogleButton,
    storeCredential,
    waitForGoogleSignIn,
} from './auth';
import type { SignedInUser } from './auth';
import { createShell } from './ui';
import type { Shell, SolverConstraintInput, SolverFormValues, UnsavedChangesChoice } from './ui';
import {
    createConditionalFormattingDebug,
    openConditionalFormattingPanel,
    registerConditionalFormattingColorEntries,
} from './conditional-formatting';
import type { ConditionalFormattingDebug } from './conditional-formatting';
import { createLiveColumnResize } from './live-resize';
import { createSolver } from './solver/engine';
import type { Solver, SolverEvaluation } from './solver/engine';
import { formatSolverNumber } from './solver/format';
import { isEssentiallyOptimal } from './solver/results';
import type { SolverGoal } from './solver/results';
import { SolverModel, parseCellAddress, parseConstraint, parseRange, rangeSize } from './solver/model';
import type { CellRef, OriginalCell, RangeRef, SolverConstraint } from './solver/model';
import type { SolverParams } from './solver/params';
import { findSavedSolver, removeSavedSolver, upsertSavedSolver } from './solver/saved';
import type { SavedSolver } from './solver/saved';

/** One Solver run: the engine, the sheet it writes to, and what to restore. */
type SolverRun = {
    engine: Solver;
    model: SolverModel;
    objective: CellRef;
    changing: RangeRef;
    originals: OriginalCell[][];
    objectiveBefore: number | null;
    goal: SolverGoal;
    target: number | null;
    finished: boolean;
    restored: boolean;
    timer: number | undefined;
};

/** Test/debug hook exposed on window (documented in the README). */
export type AiOfficeDebugHandle = {
    setCell: (address: string, value: number | string) => void;
    getStatus: () => string;
    inspectCell: (address: string) => {
        value: unknown;
        rawValue: unknown;
        formula: string;
        displayValue: string;
        /** Fill color as stored ('' when none) — for the harness's fill check. */
        background: string;
        /** Font color as stored (null when none) — for the harness's text-color check. */
        color: string | null;
        /** Text style flags — for the menu-bar harness's Format checks. */
        style: { bold: boolean; italic: boolean; underline: boolean; strikethrough: boolean };
    } | null;
    /** Make a cell/range the active selection — menu commands act on it. */
    selectCell: (address: string) => void;
    /** Freeze + gridlines state of Sheet1 — for the menu-bar harness's View checks. */
    getSheetState: () => {
        freeze: { startRow: number; startColumn: number; xSplit: number; ySplit: number };
        showGridlines: boolean | null;
    } | null;
    listSheets: () => string[];
    /** Width of a column in px (null when there is no sheet) — for the live-resize harness. */
    getColumnWidth: (column: number) => number | null;
    getSignedInUser: () => SignedInUser | null;
    isSignInConfigured: () => boolean;
    /** Conditional formatting (see src/conditional-formatting.ts). */
    listCfRules: ConditionalFormattingDebug['listCfRules'];
    addCfRule: ConditionalFormattingDebug['addCfRule'];
    setCfRule: ConditionalFormattingDebug['setCfRule'];
    deleteCfRule: ConditionalFormattingDebug['deleteCfRule'];
    getCellCf: ConditionalFormattingDebug['getCellCf'];
};

/**
 * Rename the ribbon's first tab from "Start" to "Home". The label lives
 * in the UI locale under ui.ribbon.start — the preset locale is keyed by
 * package ({ design, sheets, ui, ... }), so the ribbon is NOT at the top
 * level. mergeLocales is a SHALLOW merge, so passing { ui: { ribbon: {
 * start: 'Home' } } } as an override would replace the whole `ui` object
 * and wipe every other UI label — verified by running mergeLocales in
 * Node. Instead, spread the merged locale's own `ui` and `ribbon` objects
 * and change only `start`, which keeps every other tab label and never
 * mutates the imported preset (the spreads make fresh objects; the
 * preset's own ui/ribbon are untouched).
 * Pure, so it has unit tests.
 */
export function renameRibbonStartTab(locale: Record<string, any>): Record<string, any> {
    const ui = locale.ui;
    if (ui === undefined || typeof ui !== 'object' || ui === null) {
        return locale;
    }
    const ribbon = (ui as Record<string, any>).ribbon;
    if (ribbon === undefined || typeof ribbon !== 'object' || ribbon === null) {
        return locale;
    }
    return {
        ...locale,
        ui: {
            ...(ui as Record<string, any>),
            ribbon: { ...(ribbon as Record<string, any>), start: 'Home' },
        },
    };
}

/**
 * Remove the "Create Conditional Formatting" entry from the Data Bar and
 * Icon Set quick menus in the Insert tab, so it appears only in the Data
 * tab's Conditional Formatting menu. The CF UI plugin registers those
 * two quick buttons under RibbonInsertGroup.CELL, and each button's
 * dropdown ends with a "Create Conditional Formatting" entry (plus a
 * "Clear Rules" entry) — the plugin's own design, but it reads as a
 * duplicate. The buttons themselves stay: they are the Insert tab's
 * only content in this build, so hiding them would hide the whole tab.
 * The fix wraps each button's original menu-item factory (reached
 * through the plugin's exported menu schema, so the plugin's own
 * presets/params are reused, not re-implemented) and filters the
 * returned menu item's `selections` to drop just the "Create" entry.
 * The replacement is merged with replace:true, so it supersedes the
 * plugin's registration; the Data tab menu is untouched.
 * Called once at startup, after createUniver.
 */
export function removeCreateEntryFromQuickConditionalFormattingMenus(univer: Univer): void {
    const menuManagerService = univer.__getInjector().get(IMenuManagerService);
    // The exported schema is typed narrowly; treat it as a plain record
    // keyed by ribbon position, then by command id.
    const schema = SheetsConditionalFormattingUIMenuSchema as unknown as Record<
        string,
        Record<string, { order?: number; menuItemFactory?: (accessor: unknown) => IMenuItem } | undefined>
    >;
    const cellGroup = schema[RibbonInsertGroup.CELL];
    const wrapFactory = (
        factory: ((accessor: unknown) => IMenuItem) | undefined,
    ): ((accessor: unknown) => IMenuItem) | undefined => {
        if (typeof factory !== 'function') {
            return undefined;
        }
        return (accessor: unknown) => {
            const item = factory(accessor);
            // The quick menus' selections are a plain array (not an
            // observable), so filtering it here drops the entry from the
            // dropdown. The "Create" entry is the one whose label is the
            // createConditionalFormatting locale key.
            if (Array.isArray((item as { selections?: unknown }).selections)) {
                (item as { selections: unknown[] }).selections = (
                    (item as { selections: unknown[] }).selections
                ).filter(
                    (selection) =>
                        (selection as { label?: unknown }).label !==
                        'sheets-conditional-formatting-ui.menu.createConditionalFormatting',
                );
            }
            return item;
        };
    };
    const overrideSchema: Record<string, Record<string, unknown>> = {
        [RibbonInsertGroup.CELL]: {},
    };
    for (const command of [AddDataBarConditionalRuleCommand, AddIconSetConditionalRuleCommand]) {
        const entry = cellGroup?.[command.id];
        const factory = wrapFactory(entry?.menuItemFactory);
        if (factory === undefined) {
            continue;
        }
        overrideSchema[RibbonInsertGroup.CELL][command.id] = {
            replace: true,
            order: entry?.order,
            menuItemFactory: factory,
        };
    }
    menuManagerService.mergeMenu(overrideSchema);
}

/**
 * True when a workbook snapshot holds any cell value or formula — i.e.
 * replacing the workbook would lose work. A blank workbook has no
 * cellData at all, so this is false for it; a cell whose value is null
 * or an empty string, and a cell with no formula, do not count.
 * Pure, so it has unit tests; the app uses it for the dirty check behind
 * the Reset and Open save prompts.
 */
export function snapshotHasData(snapshot: IWorkbookData): boolean {
    for (const sheet of Object.values(snapshot.sheets)) {
        const cellData = sheet.cellData ?? {};
        for (const row of Object.values(cellData)) {
            // The row is a map from column index to cell; typed as unknown
            // by the snapshot type, so read each entry as ICellData.
            for (const cell of Object.values(row) as ICellData[]) {
                if (cell.v !== undefined && cell.v !== null && cell.v !== '') {
                    return true;
                }
                if (typeof cell.f === 'string' && cell.f.length > 0) {
                    return true;
                }
            }
        }
    }
    return false;
}

export class App {
    #univer: Univer | null = null;
    #univerAPI: FUniver | null = null;
    #workbook: FWorkbook | null = null;
    #shell: Shell | null = null;
    #saveTimer: number | undefined = undefined;
    #statusMessage: string = CONFIG.STATUS_LOADING;
    /** File read and waiting on the open-confirm dialog, if any. */
    #pendingOpen: {
        fileName: string;
        snapshot: IWorkbookData;
        solverParams: ImportedSolverParams | null;
    } | null = null;
    /** Null while signed out; signing in never gates the sheet. */
    #signedInUser: SignedInUser | null = null;
    /** The Solver run in progress (or just finished, until it is decided). */
    #solverRun: SolverRun | null = null;
    /** True while a solve's async setup is running (no run assigned yet). */
    #solverStarting = false;
    /** The dialog was closed while a solve was starting: abandon it. */
    #solverSetupCancelled = false;
    /** The solve currently in setup: its model and pre-solve snapshot, so a cancel can stop trial writes and restore the originals at once. */
    #solverStartingState: {
        model: SolverModel;
        changing: RangeRef;
        originals: OriginalCell[][];
    } | null = null;
    /** The Solver dialog's last-used parameters, for prefilling on reopen. */
    #solverLastParams: SolverParams | null = null;
    /** The named Solver models saved with the workbook, oldest first. */
    #savedSolvers: SavedSolver[] = [];
    /**
     * The name shown in the header: the opened file's name (with
     * extension) when a file is open, otherwise the workbook's name
     * ('Untitled' for a blank workbook). It travels with the workbook
     * in IndexedDB so a reload keeps showing the same name.
     */
    #workbookFileName: string = CONFIG.WORKBOOK_NAME;

    /** Create Univer, load the saved workbook (or a blank one), wire the shell. */
    async start(spriteUrl: string): Promise<void> {
        const { univer, univerAPI } = createUniver({
            locale: LocaleType.EN_US,
            locales: {
                [LocaleType.EN_US]: renameRibbonStartTab(
                    mergeLocales(
                        UniverPresetSheetsCoreEnUS,
                        UniverSheetsConditionalFormattingEnUS,
                        UniverSheetsConditionalFormattingUIEnUS,
                    ),
                ),
            },
            plugins: [
                UniverSheetsConditionalFormattingPlugin,
                UniverSheetsConditionalFormattingUIPlugin,
            ],
            presets: [
                UniverSheetsCorePreset({
                    container: CONFIG.UNIVER_CONTAINER_ID,
                    header: true,
                    toolbar: true,
                    formulaBar: true,
                }),
            ],
        });
        this.#univer = univer;
        this.#univerAPI = univerAPI;

        // Drop "Create Conditional Formatting" from the Data Bar and Icon
        // Set quick menus in the Insert tab. The CF plugin puts those two
        // quick buttons in the Insert tab's Cells group, and each button's
        // dropdown ends with "Create Conditional Formatting" — so that
        // entry showed up in the Insert tab as well as in the Data tab's
        // own Conditional Formatting menu. The quick buttons stay (they
        // are the Insert tab's only content in this build, so hiding them
        // would hide the whole tab); only the duplicated "Create" entry
        // is removed from their dropdowns, leaving the Data tab menu as
        // the single place for it.
        removeCreateEntryFromQuickConditionalFormattingMenus(univer);

        this.#shell = createShell(spriteUrl, {
            onExport: () => {
                this.exportXlsx();
            },
            onResetRequest: () => {
                // A blank sheet has nothing to lose, so Reset goes straight
                // through; a sheet with data asks first (Save / Don't save /
                // Cancel) so a stray click cannot wipe the work.
                if (this.isWorkbookDirty()) {
                    this.#shell?.openResetDialog();
                } else {
                    void this.resetWorkbook();
                }
            },
            onResetDecision: (decision) => {
                if (decision === 'save') {
                    // Export the current workbook first, then reset.
                    this.exportXlsx();
                    void this.resetWorkbook();
                } else if (decision === 'discard') {
                    void this.resetWorkbook();
                }
                // 'cancel' (or a dismissal) does nothing.
            },
            onOpenFile: (file) => {
                void this.handleOpenFile(file);
            },
            onOpenDecision: (decision) => {
                void this.handleOpenDecision(decision);
            },
            onSignIn: () => {
                this.handleSignInClick();
            },
            onSignOut: () => {
                this.handleSignOut();
            },
            onSolverOpen: () => {
                this.handleSolverOpen();
            },
            onSolverSolve: (values, constraints) => {
                void this.handleSolverSolve(values, constraints).catch((error: unknown) => {
                    console.error('Solver failed to start.', error);
                    this.#shell?.setSolverError('The Solver could not start — see the browser console.');
                    this.setStatus(CONFIG.STATUS_SOLVER_INVALID);
                });
            },
            onSolverCancelRun: () => {
                this.handleSolverCancelRun();
            },
            onSolverKeep: () => {
                this.handleSolverKeep();
            },
            onSolverRestore: () => {
                this.handleSolverRestore();
            },
            onSavedSolverSelected: (name) => {
                this.handleSavedSolverSelected(name);
            },
            onSaveSolver: (name) => {
                void this.handleSaveSolver(name);
            },
            onDeleteSavedSolver: (name) => {
                void this.handleDeleteSavedSolver(name);
            },
            onSolverDialogClosed: () => {
                this.handleSolverDialogClosed();
            },
            onMenuCommand: (commandId, params) => {
                void this.executeMenuCommand(commandId, params);
            },
            onConditionalFormattingOpen: () => {
                void this.handleConditionalFormattingOpen();
            },
            onAbout: () => {
                // Help > About: name and version in the status line (the
                // footer carries the version too, but About should answer
                // where the user clicked).
                this.setStatus(`Open Sheet — Jim Open Office · v${CONFIG.APP_VERSION}`);
            },
        });

        // Restore the signed-in identity for this tab, if it is still valid.
        // Signing in is optional: a null user simply means "signed out",
        // and the sheet works exactly the same either way.
        this.#signedInUser = loadStoredUser();
        if (this.#signedInUser !== null) {
            this.#shell.setSignedIn(this.#signedInUser);
        } else {
            this.#shell.setSignedOut();
            void this.setupGoogleSignIn();
        }

        const saved = await loadSnapshot().catch((error: unknown) => {
            console.error('Failed to load the saved workbook; starting from a blank workbook.', error);
            return null;
        });
        // A saved workbook brings its Solver parameters with it, so the
        // dialog reopens prefilled after a reload exactly as it did
        // before the reload. A record saved before the parameters field
        // existed loads with null parameters and keeps the old behaviour.
        if (saved?.solverParams != null) {
            this.#solverLastParams = saved.solverParams;
        }
        // The saved models travel with the workbook the same way; a
        // record saved before the field existed loads an empty list.
        this.#savedSolvers = saved?.savedSolvers ?? [];
        // The header shows the opened file's name: the stored name when
        // there is one, else the snapshot's name (a record saved before
        // the file-name field existed carries the file name without its
        // extension there), else 'Untitled' for a blank workbook.
        this.#workbookFileName =
            saved?.fileName ?? saved?.snapshot.name ?? CONFIG.WORKBOOK_NAME;
        this.#shell.setWorkbookName(this.#workbookFileName);
        this.openWorkbook(saved?.snapshot ?? buildBlankWorkbookSnapshot());
        this.setStatus(saved === null ? CONFIG.STATUS_READY : CONFIG.STATUS_RESTORED);

        // Live column resize: dragging a border resizes the column
        // smoothly (see src/live-resize.ts). It listens on the DOM and
        // resolves the current scene on every move, so it survives a
        // workbook replacement (Reset / Open) without re-attaching.
        // The instance keeps itself alive through its own listeners.
        createLiveColumnResize(univer, CONFIG.UNIVER_CONTAINER_ID);

        // The Conditional formatting entry lives inside the color
        // popups (fill-color and font-color — see
        // src/conditional-formatting.ts). The sheets-ui plugin
        // registers its toolbar menu in onReady, which only runs when
        // the first workbook is created — so the registration must wait
        // until after openWorkbook, not just after createUniver.
        await registerConditionalFormattingColorEntries(univer, () => {
            void this.handleConditionalFormattingOpen();
        });

        window.addEventListener('pagehide', () => {
            void this.saveWorkbook();
        });
        this.exposeDebugHandle();
    }

    /** Open a workbook from a snapshot and subscribe the autosave. */
    private openWorkbook(snapshot: Parameters<FUniver['createWorkbook']>[0]): void {
        if (this.#univerAPI === null) {
            throw new Error('Univer is not started yet.');
        }
        this.#workbook = this.#univerAPI.createWorkbook(snapshot);
        this.#workbook.onCommandExecuted(() => {
            this.scheduleAutosave();
        });
    }

    /** Save the current workbook snapshot, its Solver parameters and saved models, and the opened file's name to IndexedDB. */
    async saveWorkbook(): Promise<void> {
        if (this.#workbook === null) {
            return;
        }
        try {
            await saveSnapshot(
                this.#workbook.save(),
                this.#solverLastParams,
                this.#savedSolvers,
                this.#workbookFileName,
            );
            this.setStatus(CONFIG.STATUS_SAVED);
        } catch (error) {
            console.error('Failed to save the workbook.', error);
            this.setStatus(CONFIG.STATUS_SAVE_FAILED);
        }
    }

    /** Schedule a debounced autosave after the latest edit. */
    private scheduleAutosave(): void {
        window.clearTimeout(this.#saveTimer);
        this.#saveTimer = window.setTimeout(() => {
            void this.saveWorkbook();
        }, CONFIG.AUTOSAVE_DELAY_MS);
    }

    /** Export the current workbook as an .xlsx download, with its Solver model. */
    private exportXlsx(): void {
        if (this.#workbook === null) {
            return;
        }
        try {
            exportSnapshotToXlsx(this.#workbook.save(), this.#solverLastParams);
            this.setStatus(CONFIG.STATUS_EXPORTED);
        } catch (error) {
            console.error('Failed to export the workbook.', error);
            this.setStatus(CONFIG.STATUS_EXPORT_FAILED);
        }
    }

    /** Replace the current workbook with a snapshot and save it. */
    private async replaceWorkbook(snapshot: IWorkbookData, status: string): Promise<void> {
        if (this.#univerAPI === null || this.#workbook === null) {
            return;
        }
        // The Solver dialog is modeless, so the user can replace the
        // workbook mid-solve; the run writes to the sheet being disposed,
        // so cancel it first (restoring the originals) and close the
        // dialog — its parameters belonged to the old workbook. A
        // finished run just needs its state cleared.
        if (this.#solverRun !== null) {
            if (!this.#solverRun.finished) {
                this.handleSolverCancelRun();
            } else {
                this.#solverRun = null;
                this.#shell?.closeSolverDialog();
            }
        }
        window.clearTimeout(this.#saveTimer);
        this.#univerAPI.disposeUnit(this.#workbook.getId());
        this.openWorkbook(snapshot);
        await this.saveWorkbook();
        this.setStatus(status);
    }

    /** True when the current workbook holds any cell value or formula. */
    private isWorkbookDirty(): boolean {
        const workbook = this.#workbook;
        if (workbook === null) {
            return false;
        }
        return snapshotHasData(workbook.save());
    }

    /** Replace the workbook with a fresh blank one. */
    private async resetWorkbook(): Promise<void> {
        await deleteSnapshot().catch((error: unknown) => {
            console.error('Failed to delete the saved snapshot.', error);
        });
        // The header goes back to 'Untitled' with the blank workbook;
        // set it before replaceWorkbook so the save carries the name.
        this.#workbookFileName = CONFIG.WORKBOOK_NAME;
        this.#shell?.setWorkbookName(this.#workbookFileName);
        await this.replaceWorkbook(buildBlankWorkbookSnapshot(), CONFIG.STATUS_RESET);
    }

    /** Read a picked file and ask whether to replace the workbook with it. */
    private async handleOpenFile(file: File): Promise<void> {
        if (file.size > CONFIG.OPEN_MAX_FILE_BYTES) {
            this.setStatus(CONFIG.STATUS_OPEN_TOO_LARGE);
            return;
        }
        let opened: Awaited<ReturnType<typeof readXlsxFile>>;
        try {
            opened = await readXlsxFile(file);
        } catch (error) {
            console.error('Failed to open the file.', error);
            this.setStatus(CONFIG.STATUS_OPEN_FAILED);
            return;
        }
        this.#pendingOpen = {
            fileName: file.name,
            snapshot: opened.snapshot,
            solverParams: opened.solverParams,
        };
        // A blank sheet has nothing to lose, so the file opens at once;
        // a sheet with data asks first (Save / Don't save / Cancel).
        if (this.isWorkbookDirty()) {
            this.#shell?.openConfirmDialog(file.name);
        } else {
            void this.handleOpenDecision('discard');
        }
    }

    /**
     * Replace the workbook with the pending file, per the user's choice.
     * 'save' exports the current workbook first; 'discard' opens the file
     * without saving; 'cancel' (or a dismissal) leaves everything as is.
     */
    private async handleOpenDecision(decision: UnsavedChangesChoice): Promise<void> {
        const pending = this.#pendingOpen;
        this.#pendingOpen = null;
        if (decision === 'cancel' || pending === null) {
            return;
        }
        if (decision === 'save') {
            this.exportXlsx();
        }
        // A file with a saved Solver model prefills the dialog; a file
        // without one leaves the last-used parameters untouched.
        if (pending.solverParams !== null) {
            this.#solverLastParams = { ...pending.solverParams };
        }
        // The header shows the opened file's name from here on; set it
        // before replaceWorkbook so the save carries the name.
        this.#workbookFileName = pending.fileName;
        this.#shell?.setWorkbookName(this.#workbookFileName);
        await this.replaceWorkbook(pending.snapshot, `Opened ${pending.fileName}.`);
    }

    /** Render Google's sign-in button once its script has loaded. */
    private async setupGoogleSignIn(): Promise<void> {
        if (!isSignInConfigured() || this.#signedInUser !== null) {
            return;
        }
        const ready = await waitForGoogleSignIn();
        if (!ready || this.#shell === null) {
            return;
        }
        const rendered = renderGoogleButton(this.#shell.getGoogleButtonSlot(), (credential) => {
            this.handleGoogleCredential(credential);
        });
        this.#shell.setGoogleButtonRendered(rendered);
    }

    /** Accept a Google ID token: identify the user, never gate the sheet. */
    private handleGoogleCredential(credential: string): void {
        const user = decodeCredential(credential);
        if (user === null) {
            this.setStatus(CONFIG.STATUS_SIGN_IN_FAILED);
            return;
        }
        storeCredential(credential);
        this.#signedInUser = user;
        this.#shell?.setSignedIn(user);
        this.setStatus(`Signed in as ${user.name}.`);
    }

    /** The fallback Sign in button: explain, or fall back to One Tap. */
    private handleSignInClick(): void {
        if (this.#signedInUser !== null) {
            return;
        }
        if (!isSignInConfigured()) {
            this.setStatus(CONFIG.STATUS_SIGN_IN_NOT_SET_UP);
            return;
        }
        if (!promptGoogleSignIn()) {
            this.setStatus(CONFIG.STATUS_SIGN_IN_UNAVAILABLE);
        }
    }

    /** Sign out: forget the identity, keep the workbook as it is. */
    private handleSignOut(): void {
        clearStoredCredential();
        disableGoogleAutoSelect();
        this.#signedInUser = null;
        this.#shell?.setSignedOut();
        this.setStatus(CONFIG.STATUS_SIGNED_OUT);
    }

    /** Open the conditional-formatting rules panel for the current selection. */
    /**
     * Run a Univer command chosen from the menu bar (Edit/View/Insert/
     * Format). The command ids and params come from the static menu
     * model (src/menu-bar.ts), never from user input, so there is no
     * injection surface here. A command that legitimately does nothing
     * (Undo with an empty history, Paste with an empty clipboard)
     * resolves false and stays silent; only a thrown error is reported,
     * in the status line and the console.
     */
    private async executeMenuCommand(
        commandId: string,
        params?: Record<string, unknown>,
    ): Promise<void> {
        if (this.#univer === null) {
            return;
        }
        try {
            await this.#univer
                .__getInjector()
                .get(ICommandService)
                .executeCommand(commandId, params);
        } catch (error) {
            console.error(`Menu command ${commandId} failed.`, error);
            this.setStatus(CONFIG.STATUS_MENU_COMMAND_FAILED);
        }
    }

    private async handleConditionalFormattingOpen(): Promise<void> {
        if (this.#univerAPI === null) {
            return;
        }
        try {
            const opened = await openConditionalFormattingPanel(this.#univerAPI);
            if (!opened) {
                this.setStatus(CONFIG.STATUS_CF_OPEN_FAILED);
            }
        } catch (error) {
            console.error('Failed to open conditional formatting.', error);
            this.setStatus(CONFIG.STATUS_CF_OPEN_FAILED);
        }
    }

    /** Open the Solver dialog, prefilled with the last-used parameters. */
    private handleSolverOpen(): void {
        this.#shell?.openSolverDialog(
            this.#solverLastParams ?? {
                objective: '',
                goal: 'max',
                targetValue: '',
                changing: '',
                nonNegative: true,
                method: 'grg',
                constraints: [],
            },
        );
        // The Saved model menu is a loader, not a persistent indicator:
        // it resets to the placeholder on every open, so a model picked
        // last time does not look like the current form. (When the
        // dialog is already open this just re-reads the list, which is
        // unchanged — the selection reset is harmless there.)
        this.#shell?.refreshSavedSolvers(this.#savedSolvers, null);
        // The dialog is modeless: it may have been closed and reopened
        // while a run is active — re-apply the solving state so Solve
        // stays disabled and Cancel stays visible for the whole run.
        const run = this.#solverRun;
        if (run !== null && !run.finished) {
            this.#shell?.setSolverSolving(true);
            this.#shell?.setSolverProgress(this.solverProgressMessage(run.engine.getState()));
        }
    }

    /** A saved model was picked from the menu: load it into the dialog. */
    private handleSavedSolverSelected(name: string): void {
        const found = findSavedSolver(this.#savedSolvers, name);
        if (found === undefined) {
            return;
        }
        this.#shell?.fillSolverForm({
            ...found.params,
            constraints: found.params.constraints.map((constraint) => ({ ...constraint })),
        });
    }

    /** Save the dialog's current parameters under the typed name. */
    private async handleSaveSolver(name: string): Promise<void> {
        const trimmed = name.trim();
        if (trimmed === '') {
            this.#shell?.setSolverError('Enter a name to save this Solver setup.');
            return;
        }
        if (trimmed.length > CONFIG.SOLVER_MAX_SAVED_NAME_LENGTH) {
            this.#shell?.setSolverError(
                `Solver names can be at most ${CONFIG.SOLVER_MAX_SAVED_NAME_LENGTH} characters.`,
            );
            return;
        }
        const current = this.#shell?.readSolverFormValues();
        if (current === undefined) {
            return;
        }
        // Saving overwrites an existing model of the same name
        // (case-insensitive); the dialog's typed-but-unadded constraint
        // is included, same as the dialog-close save.
        this.#savedSolvers = upsertSavedSolver(this.#savedSolvers, trimmed, {
            ...current,
            constraints: [...current.constraints],
        });
        try {
            await saveSavedSolvers(this.#savedSolvers);
        } catch (error) {
            console.error('Failed to save the Solver model.', error);
            this.#shell?.setSolverError('Could not save this Solver setup — see the browser console.');
            return;
        }
        this.#shell?.setSolverError(null);
        this.#shell?.refreshSavedSolvers(this.#savedSolvers, trimmed);
        // Success: the Save button goes disabled until the form changes
        // again. (Failures above return before this, so a failed save
        // leaves Save enabled for a retry.)
        this.#shell?.markSolverSaved();
    }

    /** Delete the selected saved model. */
    private async handleDeleteSavedSolver(name: string): Promise<void> {
        this.#savedSolvers = removeSavedSolver(this.#savedSolvers, name);
        try {
            await saveSavedSolvers(this.#savedSolvers);
        } catch (error) {
            console.error('Failed to delete the saved Solver model.', error);
            this.#shell?.setSolverError('Could not delete this Solver setup — see the browser console.');
            return;
        }
        this.#shell?.refreshSavedSolvers(this.#savedSolvers, null);
    }

    /** The progress line for a Solver run's current engine state. */
    private solverProgressMessage(state: ReturnType<Solver['getState']>): string {
        return `Iteration ${state.iterations} — ${state.evaluations} evaluations — objective ${formatSolverNumber(state.bestObjective)}`;
    }

    /**
     * Start a Solver run from the dialog's inputs. Ignores the request
     * while a run is already going (or starting) — Cancel is the way to
     * stop it — and disables Solve immediately, before the async setup
     * below, so the modeless dialog can never start a second run.
     */
    private async handleSolverSolve(
        values: SolverFormValues,
        constraints: SolverConstraintInput[],
    ): Promise<void> {
        if (this.#solverRun !== null && !this.#solverRun.finished) {
            return;
        }
        if (this.#solverStarting) {
            return;
        }
        this.#solverStarting = true;
        this.#shell?.setSolverSolving(true);
        let started = false;
        try {
            started = await this.startSolverSolve(values, constraints);
        } finally {
            this.#solverStarting = false;
            this.#solverSetupCancelled = false;
            this.#solverStartingState = null;
            if (!started) {
                this.#shell?.setSolverSolving(false);
            }
        }
    }

    /** Validate the dialog's inputs and start a Solver run on the active sheet. Returns true when a run started. */
    private async startSolverSolve(
        values: SolverFormValues,
        constraints: SolverConstraintInput[],
    ): Promise<boolean> {
        const sheet = this.#workbook?.getActiveSheet();
        if (sheet === undefined || sheet === null) {
            this.#shell?.setSolverError('No workbook is open.');
            return false;
        }
        const objective = parseCellAddress(values.objective);
        if (objective === null) {
            this.#shell?.setSolverError('Set Objective must be a cell address, e.g. BM60.');
            this.setStatus(CONFIG.STATUS_SOLVER_INVALID);
            return false;
        }
        const changing = parseRange(values.changing);
        if (changing === null) {
            this.#shell?.setSolverError(
                'By Changing Variable Cells must be a cell or a range, e.g. BM31:BM49.',
            );
            this.setStatus(CONFIG.STATUS_SOLVER_INVALID);
            return false;
        }
        const changingCellCount = rangeSize(changing);
        if (changingCellCount > CONFIG.SOLVER_MAX_VARIABLES) {
            this.#shell?.setSolverError(
                `By Changing Variable Cells can contain at most ${CONFIG.SOLVER_MAX_VARIABLES} cells.`,
            );
            this.setStatus(CONFIG.STATUS_SOLVER_INVALID);
            return false;
        }
        if (
            objective.row >= changing.start.row &&
            objective.row <= changing.end.row &&
            objective.col >= changing.start.col &&
            objective.col <= changing.end.col
        ) {
            this.#shell?.setSolverError('The objective cell cannot be one of the changing cells.');
            this.setStatus(CONFIG.STATUS_SOLVER_INVALID);
            return false;
        }
        let target: number | null = null;
        if (values.goal === 'value') {
            target = Number(values.targetValue);
            if (values.targetValue === '' || !Number.isFinite(target)) {
                this.#shell?.setSolverError('Value Of needs a number, e.g. 0.5.');
                this.setStatus(CONFIG.STATUS_SOLVER_INVALID);
                return false;
            }
        }
        if (values.method !== 'grg') {
            this.#shell?.setSolverError('Only the GRG Nonlinear method is implemented in this version.');
            this.setStatus(CONFIG.STATUS_SOLVER_INVALID);
            return false;
        }
        if (constraints.length > CONFIG.SOLVER_MAX_CONSTRAINTS) {
            this.#shell?.setSolverError(
                `Solver supports at most ${CONFIG.SOLVER_MAX_CONSTRAINTS} constraints.`,
            );
            this.setStatus(CONFIG.STATUS_SOLVER_INVALID);
            return false;
        }
        const parsedConstraints: SolverConstraint[] = [];
        let constraintCellCount = 0;
        for (let index = 0; index < constraints.length; index++) {
            const input = constraints[index];
            const parsed = parseConstraint(input?.left ?? '', input?.operator ?? '', input?.right ?? '');
            if (parsed === null) {
                this.#shell?.setSolverError(
                    `Constraint ${index + 1} is not valid — check its cell or range, operator, and number or cell.`,
                );
                this.setStatus(CONFIG.STATUS_SOLVER_INVALID);
                return false;
            }
            constraintCellCount += rangeSize(parsed.left);
            if (constraintCellCount > CONFIG.SOLVER_MAX_CONSTRAINT_CELLS) {
                this.#shell?.setSolverError(
                    `Constraints can cover at most ${CONFIG.SOLVER_MAX_CONSTRAINT_CELLS} cells in total.`,
                );
                this.setStatus(CONFIG.STATUS_SOLVER_INVALID);
                return false;
            }
            parsedConstraints.push(parsed);
        }
        const model = new SolverModel(sheet);
        // Let any just-entered formula calculate before reading the start.
        const objectiveCurrent = model.readCell(objective);
        await model.settle(objective, objectiveCurrent);
        const initialValues = model.readRange(changing).flat();
        const formulas = model.readFormulas(changing).flat();
        if (formulas.some((formula) => formula !== '')) {
            this.#shell?.setSolverError('Changing Variable Cells cannot include formula cells.');
            this.setStatus(CONFIG.STATUS_SOLVER_INVALID);
            return false;
        }
        if (
            initialValues.some(
                (value) =>
                    value !== null &&
                    (typeof value !== 'number' || !Number.isFinite(value)),
            )
        ) {
            this.#shell?.setSolverError(
                'Changing Variable Cells must contain only numbers or empty cells.',
            );
            this.setStatus(CONFIG.STATUS_SOLVER_INVALID);
            return false;
        }
        const initial = initialValues.map((value) => (typeof value === 'number' ? value : 0));
        const originals = model.readOriginals(changing);
        this.#solverStartingState = { model, changing, originals };
        const objectiveBefore = model.readCell(objective);
        if (objectiveBefore === null) {
            this.#shell?.setSolverError('The objective cell does not contain a number yet.');
            this.setStatus(CONFIG.STATUS_SOLVER_INVALID);
            return false;
        }
        // Remember the parameters so the dialog reopens prefilled.
        this.#solverLastParams = {
            ...values,
            constraints: constraints.map((constraint) => ({ ...constraint })),
        };
        const targetValue = target;
        const evaluate = async (trial: number[]): Promise<SolverEvaluation> => {
            const result = await model.evaluate(objective, changing, trial, parsedConstraints);
            if (values.goal === 'value' && targetValue !== null) {
                // Value Of: minimize the distance to the target.
                return {
                    objective: result.objective === null ? null : Math.abs(result.objective - targetValue),
                    violations: result.violations,
                };
            }
            return result;
        };
        const count = changingCellCount;
        // Project trials onto the feasible set before they are written:
        // a trial that would break a projectable rule (a weight below
        // zero, over its cap, or a total over its cap) is repaired
        // first, so the sheet never shows one breaking it mid-solve.
        const projectTrial = model.projector(changing, parsedConstraints);
        const engine = await createSolver({
            goal: values.goal === 'min' || values.goal === 'value' ? 'min' : 'max',
            initial,
            lowerBounds: Array.from({ length: count }, () => (values.nonNegative ? 0 : null)),
            upperBounds: Array.from({ length: count }, () => null as number | null),
            evaluate,
            project: projectTrial,
        });
        // The dialog was closed while the setup was running: the user
        // meant to cancel, so abandon the run and restore the originals
        // instead of starting a solve nobody can see.
        if (this.#solverSetupCancelled) {
            model.writeOriginals(changing, originals);
            this.setStatus(CONFIG.STATUS_SOLVER_CANCELLED);
            return false;
        }
        this.#solverRun = {
            engine,
            model,
            objective,
            changing,
            originals,
            objectiveBefore,
            goal: values.goal,
            target,
            finished: false,
            restored: false,
            timer: undefined,
        };
        this.#shell?.setSolverError(null);
        this.#shell?.setSolverSolving(true);
        this.setStatus('Solving…');
        this.#solverRun.timer = window.setTimeout(() => {
            void this.runSolverSlice();
        }, 0);
        return true;
    }

    /** Run one slice of the stepwise engine, then schedule the next. */
    private async runSolverSlice(): Promise<void> {
        const run = this.#solverRun;
        if (run === null || run.finished) {
            return;
        }
        let finished = false;
        for (let index = 0; index < CONFIG.SOLVER_STEPS_PER_SLICE; index++) {
            // A cancel (or a new run) clears #solverRun mid-slice: stop.
            if (this.#solverRun !== run) {
                return;
            }
            if (await run.engine.step()) {
                finished = true;
                break;
            }
        }
        if (this.#solverRun !== run) {
            return;
        }
        const state = run.engine.getState();
        this.#shell?.setSolverProgress(this.solverProgressMessage(state));
        if (finished) {
            void this.finishSolverRun();
        } else {
            run.timer = window.setTimeout(() => {
                void this.runSolverSlice();
            }, 0);
        }
    }

    /** A run finished: apply the solution (when there is one) and show results. */
    private async finishSolverRun(): Promise<void> {
        const run = this.#solverRun;
        if (run === null) {
            return;
        }
        run.finished = true;
        window.clearTimeout(run.timer);
        const state = run.engine.getState();
        const { model, objective, changing, originals } = run;
        let objectiveAfter: number | null = null;
        let message = '';
        if (state.status === 'optimal' || state.status === 'max-iterations') {
            const objectiveBeforeWrite = model.readCell(objective);
            if (state.bestX.length > 0) {
                model.writeValues(changing, state.bestX);
            }
            // The write lands synchronously but the formula recalculates
            // asynchronously, so read only after the value has settled.
            await model.settle(objective, objectiveBeforeWrite);
            objectiveAfter = model.readCell(objective);
            if (state.status === 'max-iterations') {
                message =
                    'The solver stopped at the iteration limit; the values shown are the best found so far.';
            }
        } else {
            // Infeasible, unbounded, or cancelled: no solution to keep.
            const objectiveBeforeWrite = model.readCell(objective);
            if (!run.restored) {
                model.writeOriginals(changing, originals);
                run.restored = true;
            }
            await model.settle(objective, objectiveBeforeWrite);
            objectiveAfter = model.readCell(objective);
            if (state.status === 'infeasible') {
                message = 'No point satisfies all the constraints; the original values were restored.';
            } else if (state.status === 'unbounded') {
                message =
                    'The objective kept improving with no bound, so no solution was kept and the original values were restored.';
            } else {
                message = 'The solve was cancelled; the original values were restored.';
            }
        }
        const statusLabels: Record<string, string> = {
            optimal: 'Optimal solution found',
            'max-iterations': 'Stopped at the iteration limit',
            infeasible: 'Infeasible — no point satisfies all constraints',
            unbounded: 'Unbounded — the objective keeps improving',
            cancelled: 'Cancelled',
        };
        const statusLabel = statusLabels[state.status] ?? state.status;
        // A kept solution that barely improved the objective means the
        // start was already (near-)optimal — say so in the results view.
        // Only a converged solve can show it: a run that stopped at the
        // iteration limit may still have been climbing, so a small
        // improvement there says nothing about the start. Restored runs
        // (infeasible, unbounded, cancelled) never show it.
        const alreadyOptimal =
            state.status === 'optimal' &&
            isEssentiallyOptimal(run.goal, run.objectiveBefore, objectiveAfter, run.target);
        this.#shell?.showSolverResults({
            status: statusLabel,
            message,
            objectiveBefore: formatSolverNumber(run.objectiveBefore),
            objectiveAfter: formatSolverNumber(objectiveAfter),
            iterations: state.iterations,
            evaluations: state.evaluations,
            alreadyOptimal,
            // Only a converged (or iteration-limited) run produced
            // values worth keeping; infeasible, unbounded, and
            // cancelled runs already restored the originals.
            keepable: state.status === 'optimal' || state.status === 'max-iterations',
        });
        if (state.status === 'infeasible') {
            this.setStatus(CONFIG.STATUS_SOLVER_INFEASIBLE);
        } else if (state.status === 'cancelled') {
            this.setStatus(CONFIG.STATUS_SOLVER_CANCELLED);
        } else {
            this.setStatus(
                `Solver finished: ${statusLabel.toLowerCase()} — objective ${formatSolverNumber(objectiveAfter)} (was ${formatSolverNumber(run.objectiveBefore)}).`,
            );
        }
    }

    /**
     * Abandon a solve still in setup: stop any further trial writes and
     * restore the originals now. The setup's own abort branch repeats
     * the restore when it returns, so a cancel lands synchronously
     * instead of leaving trial values on the sheet until the setup
     * resolves.
     */
    private abandonSolverSetup(): void {
        this.#solverSetupCancelled = true;
        const starting = this.#solverStartingState;
        if (starting !== null) {
            starting.model.cancel();
            starting.model.writeOriginals(starting.changing, starting.originals);
        }
    }

    /** Cancel a running solve, restore the originals, and close the dialog. */
    private handleSolverCancelRun(): void {
        // Cancelled while the setup was still running: there is no run
        // to restore yet — abandon the setup and close the dialog now.
        if (this.#solverStarting) {
            this.abandonSolverSetup();
            this.#shell?.setSolverSolving(false);
            this.#shell?.setSolverProgress(null);
            this.#shell?.closeSolverDialog();
            this.setStatus(CONFIG.STATUS_SOLVER_CANCELLED);
            return;
        }
        const run = this.#solverRun;
        if (run === null) {
            return;
        }
        this.#solverRun = null;
        window.clearTimeout(run.timer);
        run.engine.cancel();
        // Flag the model first: an evaluation already in flight must not
        // write another trial over the originals being restored.
        run.model.cancel();
        if (!run.restored) {
            run.model.writeOriginals(run.changing, run.originals);
            run.restored = true;
        }
        this.#shell?.setSolverSolving(false);
        this.#shell?.setSolverProgress(null);
        this.#shell?.closeSolverDialog();
        this.setStatus(CONFIG.STATUS_SOLVER_CANCELLED);
    }

    /** Keep Solution: the solved values stay in the sheet; close the dialog. */
    private handleSolverKeep(): void {
        const run = this.#solverRun;
        this.#solverRun = null;
        if (run !== null) {
            window.clearTimeout(run.timer);
        }
        this.#shell?.closeSolverDialog();
    }

    /** Restore Original Values: write the pre-solve values back; close the dialog. */
    private handleSolverRestore(): void {
        const run = this.#solverRun;
        this.#solverRun = null;
        if (run !== null) {
            window.clearTimeout(run.timer);
            if (!run.restored) {
                run.model.writeOriginals(run.changing, run.originals);
                run.restored = true;
            }
        }
        this.#shell?.closeSolverDialog();
        this.setStatus(CONFIG.STATUS_SOLVER_RESTORED);
    }

    /** The dialog closed without a button deciding the outcome. */
    private handleSolverDialogClosed(): void {
        // Remember whatever is in the form — even if the user never
        // clicked Solve — so the dialog reopens prefilled with the
        // last-used parameters instead of blank defaults. The close
        // event fires for every close path (Close button, Esc,
        // programmatic close), so this covers them all. No validation
        // here: a half-filled form is still worth remembering, and
        // Solve-time validation is unchanged.
        const current = this.#shell?.readSolverFormValues();
        if (current !== undefined) {
            this.#solverLastParams = { ...current, constraints: [...current.constraints] };
        }
        // Closing the dialog writes no cells, so no edit would trigger
        // the autosave — schedule one, so the remembered parameters are
        // persisted promptly instead of only on the next edit or tab close.
        this.scheduleAutosave();
        if (this.#solverStarting) {
            // Closed while the setup was still running: abandon it so
            // the setup never starts a run nobody can see.
            this.abandonSolverSetup();
            return;
        }
        const run = this.#solverRun;
        if (run === null) {
            return;
        }
        if (!run.finished) {
            // Dismissed mid-solve (Esc, backdrop, or Close): cancel it.
            this.handleSolverCancelRun();
            return;
        }
        // Dismissed on the results view: the solution stays (same as Keep).
        this.#solverRun = null;
    }

    private setStatus(message: string): void {
        this.#statusMessage = message;
        this.#shell?.setStatus(message);
    }

    private exposeDebugHandle(): void {
        const handle: AiOfficeDebugHandle = {
            setCell: (address, value) => {
                this.#workbook
                    ?.getSheetByName(CONFIG.SHEET_NAME)
                    ?.getRange(address)
                    .setValue(value);
            },
            getStatus: () => this.#statusMessage,
            inspectCell: (address) => {
                const sheet = this.#workbook?.getSheetByName(CONFIG.SHEET_NAME);
                if (sheet === null || sheet === undefined) {
                    return null;
                }
                const range = sheet.getRange(address);
                // IStyleData flags are BooleanNumber (1 = on); underline
                // and strikethrough nest theirs under .s.
                const styleData = range.getCellStyleData();
                return {
                    value: range.getValue(),
                    rawValue: range.getRawValue(),
                    formula: range.getFormula(),
                    displayValue: range.getDisplayValue(),
                    background: range.getBackground(),
                    color: range.getCellStyle()?.color?.rgb ?? null,
                    style: {
                        bold: styleData?.bl === 1,
                        italic: styleData?.it === 1,
                        underline: styleData?.ul?.s === 1,
                        strikethrough: styleData?.st?.s === 1,
                    },
                };
            },
            selectCell: (address) => {
                const sheet = this.#workbook?.getSheetByName(CONFIG.SHEET_NAME);
                if (sheet !== null && sheet !== undefined) {
                    sheet.setActiveRange(sheet.getRange(address));
                }
            },
            getSheetState: () => {
                const sheet = this.#workbook?.getSheetByName(CONFIG.SHEET_NAME);
                if (sheet === null || sheet === undefined || this.#workbook === null) {
                    return null;
                }
                // Gridlines live on the worksheet snapshot (BooleanNumber);
                // the facade has no direct getter, so read the saved form.
                const snapshot = this.#workbook.save();
                const sheetSnapshot = Object.values(snapshot.sheets).find(
                    (candidate) => candidate.name === CONFIG.SHEET_NAME,
                );
                return {
                    freeze: sheet.getFreeze(),
                    showGridlines:
                        sheetSnapshot?.showGridlines === undefined
                            ? null
                            : sheetSnapshot.showGridlines === 1,
                };
            },
            listSheets: () =>
                this.#workbook?.getSheets().map((sheet) => sheet.getSheetName()) ?? [],
            getColumnWidth: (column: number) => {
                const sheet = this.#workbook?.getSheetByName(CONFIG.SHEET_NAME);
                if (sheet === null || sheet === undefined) {
                    return null;
                }
                return sheet.getColumnWidth(column);
            },
            getSignedInUser: () => this.#signedInUser,
            isSignInConfigured: () => isSignInConfigured(),
            // Conditional formatting: the workbook is replaced on Reset /
            // Open, so the helpers resolve it on every call.
            ...createConditionalFormattingDebug(this.#univer, () => this.#workbook),
        };
        (window as unknown as { __aiOffice?: AiOfficeDebugHandle }).__aiOffice = handle;
    }
}
