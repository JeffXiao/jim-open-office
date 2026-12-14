/**
 * The app shell: header (title, account, and the menu bar), status line,
 * the reset-confirmation dialog, and the Solver dialog. Only the shell is
 * ours — the spreadsheet grid itself is rendered by Univer, so no Modern
 * Web Guidance rule is applied inside it.
 *
 * Applied guides (see the delivery disclosure):
 * - app-menus + menu: the Google Sheets-style menu bar (src/menu-bar.ts).
 * - toolbar: the account area keeps role="toolbar", one tab stop via
 *   focusgroup with a roving-tabindex fallback; feedback goes to the
 *   status live region.
 * - dialog + light-dismiss-a-dialog: native <dialog> with closedby="any",
 *   autofocus on the safe action, returnValue read in the close listener,
 *   backdrop-click fallback where closedby is unsupported.
 * - css: cascade layers and design tokens live in css/style.css.
 */

import type { SignedInUser } from './auth';
import { CONFIG } from './config';
import { createMenuBar } from './menu-bar';
import type { MenuShellAction } from './menu-bar';
import type { ConditionalFormattingView } from './conditional-formatting';
import type { SavedSolver } from './solver/saved';

/** What the user chose when asked about unsaved changes before a destructive action: save a copy first, proceed without saving, or cancel. */
export type UnsavedChangesChoice = 'save' | 'discard' | 'cancel';

export type ShellActions = {
    onExport: () => void;
    /** File > New was chosen: the app decides whether the sheet has data worth asking about. */
    onResetRequest: () => void;
    /** The reset dialog closed with the user's choice (dismissal counts as Cancel). */
    onResetDecision: (decision: UnsavedChangesChoice) => void;
    /** A file was picked in the Open picker. */
    onOpenFile: (file: File) => void;
    /** The open dialog closed with the user's choice (dismissal counts as Cancel). */
    onOpenDecision: (decision: UnsavedChangesChoice) => void;
    /** The fallback Sign in button was clicked. */
    onSignIn: () => void;
    /** The Sign out button was clicked. */
    onSignOut: () => void;
    /** Tools > Solver was chosen. */
    onSolverOpen: () => void;
    /** Solve was requested with the dialog's current inputs. */
    onSolverSolve: (values: SolverFormValues, constraints: SolverConstraintInput[]) => void;
    /** Cancel was clicked while a solve was running. */
    onSolverCancelRun: () => void;
    /** Keep Solution was clicked after a solve finished. */
    onSolverKeep: () => void;
    /** Restore Original Values was clicked after a solve finished. */
    onSolverRestore: () => void;
    /** A saved Solver model was picked from the menu: load it into the dialog. */
    onSavedSolverSelected: (name: string) => void;
    /** Save was clicked with the name typed in the dialog (trimmed, may be empty). */
    onSaveSolver: (name: string) => void;
    /** Delete was clicked for the selected saved model. */
    onDeleteSavedSolver: (name: string) => void;
    /** The Solver dialog closed without a button deciding the outcome. */
    onSolverDialogClosed: () => void;
    /**
     * A menu item that runs a Univer command was chosen (Edit/View/
     * Insert/Format menus). The App executes it through ICommandService;
     * params ride along for the commands that need them (insert counts).
     */
    onMenuCommand: (commandId: string, params?: Record<string, unknown>) => void;
    /** Format > Number format was chosen: apply the pattern (null = General). */
    onNumberFormat: (pattern: string | null) => void;
    /**
     * Conditional formatting was chosen: the rules panel (Data menu) or
     * the data-bar / icon-set editor (Insert menu).
     */
    onConditionalFormattingOpen: (view: ConditionalFormattingView) => void;
    /** Help > About Open Sheet was chosen: show name + version in the status line. */
    onAbout: () => void;
};

/** What the user wants the Solver to do with the objective cell. */
export type SolverGoalInput = 'max' | 'min' | 'value';

/** The Solver dialog's inputs (the constraint list travels separately). */
export type SolverFormValues = {
    objective: string;
    goal: SolverGoalInput;
    targetValue: string;
    changing: string;
    nonNegative: boolean;
    method: string;
};

/** One row of the dialog's constraint list, exactly as typed. */
export type SolverConstraintInput = {
    left: string;
    operator: string;
    right: string;
};

/** The finished-solve outcome shown in the Solver dialog (no popup: it lands in the dialog's status line, and the Solve button becomes Keep Solution when there is a solution to keep). */
export type SolverResultView = {
    status: string;
    message: string;
    objectiveBefore: string;
    objectiveAfter: string;
    iterations: number;
    evaluations: number;
    /** The objective barely improved: the start was already (near-)optimal. */
    alreadyOptimal: boolean;
    /** The solve produced values worth keeping (optimal, or stopped at the iteration limit). Infeasible, unbounded, and cancelled runs restore the originals, so there is nothing to keep. */
    keepable: boolean;
};

/**
 * Everything Save stores: the form values, the constraints, and the name
 * typed in the Save row. The name is part of the snapshot because saving
 * the same parameters under a different name is a different save.
 */
export type SolverSaveSnapshot = SolverFormValues & {
    constraints: SolverConstraintInput[];
    saveName: string;
};

/** Two Solver snapshots hold the same setup (deep on the constraint list). */
export function solverSaveSnapshotsEqual(a: SolverSaveSnapshot, b: SolverSaveSnapshot): boolean {
    return (
        a.objective === b.objective &&
        a.goal === b.goal &&
        a.targetValue === b.targetValue &&
        a.changing === b.changing &&
        a.nonNegative === b.nonNegative &&
        a.method === b.method &&
        a.saveName === b.saveName &&
        a.constraints.length === b.constraints.length &&
        a.constraints.every(
            (constraint, index) =>
                constraint.left === b.constraints[index].left &&
                constraint.operator === b.constraints[index].operator &&
                constraint.right === b.constraints[index].right,
        )
    );
}

export type Shell = {
    setStatus: (message: string) => void;
    /**
     * Show the opened file's name in the header (replacing the old
     * "Univer Sheets" label). The name is untrusted text from the file
     * picker, so it goes through textContent, never innerHTML.
     */
    setWorkbookName: (name: string) => void;
    openResetDialog: () => void;
    /** Ask whether to replace the workbook with the picked file's contents. */
    openConfirmDialog: (fileName: string) => void;
    /** Show the signed-in state (name + avatar, Sign out button). */
    setSignedIn: (user: SignedInUser) => void;
    /** Show the signed-out state (Sign in button, or Google's button). */
    setSignedOut: () => void;
    /** Hide the fallback Sign in button once Google's button has rendered. */
    setGoogleButtonRendered: (rendered: boolean) => void;
    /** The slot Google's own sign-in button renders into. */
    getGoogleButtonSlot: () => HTMLElement;
    /** Show the Solver dialog, prefilled with the last-used parameters. */
    openSolverDialog: (prefill: SolverFormValues & { constraints: SolverConstraintInput[] }) => void;
    /** Read the dialog's current form values (for remembering them on close). */
    readSolverFormValues: () => SolverFormValues & { constraints: SolverConstraintInput[] };
    /** Fill every dialog field from a saved model's parameters. */
    fillSolverForm: (prefill: SolverFormValues & { constraints: SolverConstraintInput[] }) => void;
    /**
     * Rebuild the Saved model menu from the saved models, selecting the
     * named one (null selects the placeholder). The menu is a loader,
     * not a persistent indicator: it resets to the placeholder when the
     * dialog opens.
     */
    refreshSavedSolvers: (models: SavedSolver[], selectedName: string | null) => void;
    /** Show a validation message in the Solver dialog (null clears it). */
    setSolverError: (message: string | null) => void;
    /** Show or hide the solving state (progress line, Cancel, disabled Solve). */
    setSolverSolving: (solving: boolean) => void;
    /** Show the current solving progress (null hides the line). */
    setSolverProgress: (message: string | null) => void;
    /**
     * Show the finished-solve outcome in the dialog's status line (no
     * popup): when the solve produced a solution to keep, the Solve
     * button becomes Keep Solution and Restore Original Values appears.
     */
    showSolverResults: (result: SolverResultView) => void;
    /**
     * The app saved the Solver setup successfully: the Save button goes
     * disabled until the form changes again. The UI captured what was
     * saved at click time, so this just promotes that snapshot.
     */
    markSolverSaved: () => void;
    /** Close the Solver dialog if it is open. */
    closeSolverDialog: () => void;
};

/**
 * All account-toolbar buttons carry one of these actions. Open, Export,
 * Reset, and Solver used to be toolbar buttons too; they live in the
 * menu bar now (File > New/Open/Download, Tools > Solver), so their old
 * data-action values are no longer handled here.
 */
const TOOLBAR_ACTIONS = ['signin', 'signout'] as const;
type ToolbarAction = (typeof TOOLBAR_ACTIONS)[number];

/**
 * Whether a data-action string names a toolbar button the shell handles.
 * Exported for unit tests: the check is pure (a list lookup), even though
 * the rest of this module is DOM-bound and covered by the Playwright
 * harness instead. Unknown actions (including removed ones like the old
 * 'format', 'open', 'export', 'reset', and 'solver' buttons) are ignored
 * by the delegated click listener.
 */
export function isToolbarAction(value: string | null): value is ToolbarAction {
    return value !== null && (TOOLBAR_ACTIONS as readonly string[]).includes(value);
}

/**
 * Map a dialog's returnValue to the unsaved-changes choice. The button
 * values are 'save', 'discard', and 'cancel'; anything else — including
 * '' from a dismissal (Esc, backdrop click, close control) — is Cancel,
 * the safe choice that discards nothing. Pure, so it has unit tests.
 */
export function readUnsavedChangesChoice(value: string): UnsavedChangesChoice {
    if (value === 'save') {
        return 'save';
    }
    if (value === 'discard') {
        return 'discard';
    }
    return 'cancel';
}

/**
 * Install a roving-tabindex fallback for toolbars where the focusgroup
 * attribute is unsupported (Chrome 150+ / Edge 150+ only, at time of writing).
 * Only one button is in the tab order; arrow keys move focus within the group.
 */
function installFocusgroupFallback(toolbar: HTMLElement): void {
    if ('focusGroup' in HTMLElement.prototype) {
        return;
    }
    const buttons = Array.from(toolbar.querySelectorAll<HTMLButtonElement>('button'));
    buttons.forEach((button, index) => {
        button.tabIndex = index === 0 ? 0 : -1;
    });
    toolbar.addEventListener('keydown', (event) => {
        const current = document.activeElement;
        // Only visible buttons take part: Sign out is hidden while signed
        // out, and the fallback Sign in is hidden once Google's button renders.
        const visible = buttons.filter((button) => !button.classList.contains('hidden'));
        if (!(current instanceof HTMLButtonElement) || !visible.includes(current)) {
            return;
        }
        const index = visible.indexOf(current);
        let next: number | null = null;
        if (event.key === 'ArrowRight' || event.key === 'ArrowDown') {
            next = (index + 1) % visible.length;
        } else if (event.key === 'ArrowLeft' || event.key === 'ArrowUp') {
            next = (index - 1 + visible.length) % visible.length;
        } else if (event.key === 'Home') {
            next = 0;
        } else if (event.key === 'End') {
            next = visible.length - 1;
        }
        if (next === null) {
            return;
        }
        event.preventDefault();
        for (const button of buttons) {
            button.tabIndex = button === visible[next] ? 0 : -1;
        }
        visible[next].focus();
    });
}

/**
 * Backdrop-click (light dismiss) fallback for <dialog closedby="any">
 * where the attribute is unsupported (Safari, at time of writing).
 * Both pointerdown and pointerup must land outside the dialog, so a
 * text-selection drag ending on the backdrop does not dismiss it.
 */
function installLightDismissFallback(dialog: HTMLDialogElement): void {
    if ('closedBy' in HTMLDialogElement.prototype) {
        return;
    }
    let pointerDownOutside = false;
    dialog.addEventListener('pointerdown', (event) => {
        pointerDownOutside = event.target === dialog;
    });
    dialog.addEventListener('pointerup', (event) => {
        if (pointerDownOutside && event.target === dialog) {
            dialog.close();
        }
        pointerDownOutside = false;
    });
}

/** Build the shell: wire the menu bar, account toolbar, status line, and dialogs. */
export function createShell(spriteUrl: string, actions: ShellActions): Shell {
    const toolbar = document.querySelector<HTMLElement>('#app-toolbar');
    const menuBar = document.querySelector<HTMLElement>('#app-menu-bar');
    const workbookName = document.querySelector<HTMLElement>('#workbook-name');
    const status = document.querySelector<HTMLElement>('#status');
    const appVersion = document.querySelector<HTMLElement>('#app-version');
    // The footer version (bottom right): one constant, set once at startup.
    if (appVersion !== null) {
        appVersion.textContent = `v${CONFIG.APP_VERSION}`;
    }
    const dialog = document.querySelector<HTMLDialogElement>('#reset-dialog');
    const openDialog = document.querySelector<HTMLDialogElement>('#open-dialog');
    const openFileName = document.querySelector<HTMLElement>('#open-file-name');
    const fileInput = document.querySelector<HTMLInputElement>('#open-file-input');
    const googleSlot = document.querySelector<HTMLElement>('#google-signin-button');
    const signinButton = document.querySelector<HTMLButtonElement>('#signin-button');
    const signoutButton = document.querySelector<HTMLButtonElement>('#signout-button');
    const signedInUser = document.querySelector<HTMLElement>('#signed-in-user');
    const signedInAvatar = document.querySelector<HTMLImageElement>('#signed-in-avatar');
    const signedInName = document.querySelector<HTMLElement>('#signed-in-name');
    const solverDialog = document.querySelector<HTMLDialogElement>('#solver-dialog');
    const solverForm = document.querySelector<HTMLFormElement>('#solver-form');
    const solverObjective = document.querySelector<HTMLInputElement>('#solver-objective');
    const solverTarget = document.querySelector<HTMLInputElement>('#solver-target');
    const solverChanging = document.querySelector<HTMLInputElement>('#solver-changing');
    const solverNonNegative = document.querySelector<HTMLInputElement>('#solver-nonnegative');
    const solverMethod = document.querySelector<HTMLSelectElement>('#solver-method');
    const solverSavedSelect = document.querySelector<HTMLSelectElement>('#solver-saved-select');
    const solverDeleteSaved = document.querySelector<HTMLButtonElement>('#solver-delete-saved');
    const solverSaveName = document.querySelector<HTMLInputElement>('#solver-save-name');
    const solverSaveButton = document.querySelector<HTMLButtonElement>('#solver-save');
    const solverError = document.querySelector<HTMLElement>('#solver-error');
    const solverProgress = document.querySelector<HTMLElement>('#solver-progress');
    const solverConstraintsList = document.querySelector<HTMLElement>('#solver-constraints');
    const solverConstraintLeft = document.querySelector<HTMLInputElement>('#solver-constraint-left');
    const solverConstraintOperator =
        document.querySelector<HTMLSelectElement>('#solver-constraint-operator');
    const solverConstraintRight =
        document.querySelector<HTMLInputElement>('#solver-constraint-right');
    const solverAddConstraint = document.querySelector<HTMLButtonElement>('#solver-add-constraint');
    const solverChangeConstraint =
        document.querySelector<HTMLButtonElement>('#solver-change-constraint');
    const solverDeleteConstraint =
        document.querySelector<HTMLButtonElement>('#solver-delete-constraint');
    const solverSolveButton = document.querySelector<HTMLButtonElement>('#solver-solve');
    const solverCancelRunButton = document.querySelector<HTMLButtonElement>('#solver-cancel-run');
    const solverCloseButton = document.querySelector<HTMLButtonElement>('#solver-close');
    const solverRestoreButton = document.querySelector<HTMLButtonElement>('#solver-restore');
    if (
        toolbar === null ||
        menuBar === null ||
        workbookName === null ||
        status === null ||
        dialog === null ||
        openDialog === null ||
        openFileName === null ||
        fileInput === null ||
        googleSlot === null ||
        signinButton === null ||
        signoutButton === null ||
        signedInUser === null ||
        signedInAvatar === null ||
        signedInName === null ||
        solverDialog === null ||
        solverForm === null ||
        solverObjective === null ||
        solverTarget === null ||
        solverChanging === null ||
        solverNonNegative === null ||
        solverMethod === null ||
        solverSavedSelect === null ||
        solverDeleteSaved === null ||
        solverSaveName === null ||
        solverSaveButton === null ||
        solverError === null ||
        solverProgress === null ||
        solverConstraintsList === null ||
        solverConstraintLeft === null ||
        solverConstraintOperator === null ||
        solverConstraintRight === null ||
        solverAddConstraint === null ||
        solverChangeConstraint === null ||
        solverDeleteConstraint === null ||
        solverSolveButton === null ||
        solverCancelRunButton === null ||
        solverCloseButton === null ||
        solverRestoreButton === null
    ) {
        throw new Error('App shell markup is missing (menu bar, toolbar, status, dialog, or account area).');
    }

    // Whether Google's own button has rendered into the slot. The signed-out
    // view shows the slot when true, the fallback Sign in button otherwise.
    let googleButtonRendered = false;

    // The Solver dialog's constraint list lives here (form state, owned by
    // the shell); the app reads the finished list when Solve is clicked.
    let solverConstraints: SolverConstraintInput[] = [];
    let selectedConstraint: number | null = null;

    // Whether a solve finished with a solution to keep: the Solve button
    // reads "Keep Solution" and Restore Original Values is shown. Any
    // edit to the parameters, or a new run, clears it — the kept
    // solution belongs to the parameters that produced it.
    let solverSolved = false;

    // The Save button's baseline: the setup as of the last successful
    // Save in this dialog session (null = nothing saved yet, so Save
    // starts enabled). Save goes disabled while the form still matches
    // the baseline, and re-enables on any change.
    let savedSnapshot: SolverSaveSnapshot | null = null;
    // Captured at Save click: if the app reports success, this becomes
    // the baseline. Capturing at click (not at success) matters — the
    // user could edit between the click and the async save, and the
    // baseline must be what was actually saved, not the edited form.
    let pendingSaveSnapshot: SolverSaveSnapshot | null = null;

    /**
     * The constraint list as the app will save it: the added rows, plus
     * a constraint typed into the edit row but not yet added — that is
     * still something the user entered, so it must survive a close or a
     * save. But the edit row also keeps the last added (or selected)
     * constraint after Add/Change, so only keep it when it is not
     * already in the list — otherwise every close would duplicate that
     * entry, and the duplicate would leak into the next problem's
     * constraints.
     */
    const collectSolverConstraints = (): SolverConstraintInput[] => {
        const constraints = [...solverConstraints];
        const pending = readConstraintEdit();
        if (
            pending !== null &&
            !constraints.some(
                (constraint) =>
                    constraint.left === pending.left &&
                    constraint.operator === pending.operator &&
                    constraint.right === pending.right,
            )
        ) {
            constraints.push(pending);
        }
        return constraints;
    };

    /** Everything Save stores, as the form stands right now. */
    const snapshotSolverState = (): SolverSaveSnapshot => ({
        ...readSolverForm(),
        constraints: collectSolverConstraints(),
        saveName: solverSaveName.value.trim(),
    });

    /** Save is disabled only once a save has landed and nothing has changed since it. Before the first save of the session there is no baseline to match, so Save stays enabled (the user may open the dialog just to save the prefilled parameters). */
    const syncSaveButton = (): void => {
        solverSaveButton.disabled =
            savedSnapshot !== null && solverSaveSnapshotsEqual(snapshotSolverState(), savedSnapshot);
    };

    /** Turn the Solve button into Keep Solution (or back) and show or hide Restore. */
    const setSolverSolvedState = (solved: boolean): void => {
        solverSolved = solved;
        solverSolveButton.textContent = solved ? 'Keep Solution' : 'Solve';
        solverRestoreButton.classList.toggle('hidden', !solved);
    };

    /**
     * Any edit to the Solver parameters ends the solved state (the kept
     * solution belongs to the old parameters) and re-checks Save: a
     * change after a save re-enables it.
     */
    const onSolverFormChanged = (): void => {
        setSolverSolvedState(false);
        syncSaveButton();
    };

    /** Render the constraint list from the shell's list state. */
    const renderSolverConstraints = (): void => {
        solverConstraintsList.replaceChildren();
        if (solverConstraints.length === 0) {
            const empty = document.createElement('li');
            empty.className = 'solver-empty';
            empty.textContent = 'No constraints yet.';
            solverConstraintsList.append(empty);
            return;
        }
        solverConstraints.forEach((constraint, index) => {
            const item = document.createElement('li');
            item.dataset.index = String(index);
            if (index === selectedConstraint) {
                item.classList.add('selected');
            }
            item.textContent = `${constraint.left} ${constraint.operator} ${constraint.right}`;
            solverConstraintsList.append(item);
        });
    }

    /** Read the constraint edit row (null when either side is blank). */
    const readConstraintEdit = (): SolverConstraintInput | null => {
        const left = solverConstraintLeft.value.trim();
        const right = solverConstraintRight.value.trim();
        if (left === '' || right === '') {
            return null;
        }
        return { left, operator: solverConstraintOperator.value, right };
    }

    /** Fill the constraint edit row from a list entry. */
    const fillConstraintEdit = (constraint: SolverConstraintInput): void => {
        solverConstraintLeft.value = constraint.left;
        solverConstraintOperator.value = constraint.operator;
        solverConstraintRight.value = constraint.right;
    }

    /** Read the dialog's goal radio (defaults to Max when none is checked). */
    const readSolverGoal = (): SolverGoalInput => {
        const checked = solverForm.querySelector<HTMLInputElement>(
            'input[name="solver-goal"]:checked',
        );
        const value = checked?.value ?? 'max';
        return value === 'min' || value === 'value' ? value : 'max';
    }

    /** Enable the target input only when Value Of is the selected goal. */
    const syncSolverTarget = (): void => {
        solverTarget.disabled = readSolverGoal() !== 'value';
    }

    /** Read the whole Solver form (the constraint list travels separately). */
    const readSolverForm = (): SolverFormValues => {
        return {
            objective: solverObjective.value.trim(),
            goal: readSolverGoal(),
            targetValue: solverTarget.value.trim(),
            changing: solverChanging.value.trim(),
            nonNegative: solverNonNegative.checked,
            method: solverMethod.value,
        };
    }

    /** Fill every dialog field from a set of parameters (open prefill or a saved model). */
    const fillSolverFormValues = (
        prefill: SolverFormValues & { constraints: SolverConstraintInput[] },
    ): void => {
        solverObjective.value = prefill.objective;
        solverChanging.value = prefill.changing;
        solverTarget.value = prefill.targetValue;
        solverNonNegative.checked = prefill.nonNegative;
        solverMethod.value = prefill.method;
        const goal = solverForm.querySelector<HTMLInputElement>(
            `input[name="solver-goal"][value="${prefill.goal}"]`,
        );
        if (goal !== null) {
            goal.checked = true;
        }
        solverConstraints = [...prefill.constraints];
        selectedConstraint = null;
        solverConstraintLeft.value = '';
        solverConstraintRight.value = '';
        syncSolverTarget();
        renderSolverConstraints();
        // A fill is a change to the parameters (a loaded model, a fresh
        // prefill): the solved state ends and Save re-checks itself.
        onSolverFormChanged();
    }

    /** Delete is only available when a saved model is selected. */
    const syncDeleteSavedButton = (): void => {
        solverDeleteSaved.disabled = solverSavedSelect.value === '';
    }

    /**
     * Rebuild the Saved model menu. Names are user text: they go in
     * through textContent, never innerHTML, so a name can never inject
     * markup. Selecting a name the list no longer holds (a model deleted
     * elsewhere) falls back to the placeholder.
     */
    const refreshSavedSolversList = (models: SavedSolver[], selectedName: string | null): void => {
        solverSavedSelect.replaceChildren();
        const placeholder = document.createElement('option');
        placeholder.value = '';
        placeholder.textContent = '— Choose a saved model —';
        solverSavedSelect.append(placeholder);
        for (const model of models) {
            const option = document.createElement('option');
            option.value = model.name;
            option.textContent = model.name;
            solverSavedSelect.append(option);
        }
        solverSavedSelect.value = selectedName ?? '';
        syncDeleteSavedButton();
    }

    /** Show or clear the inline validation message in the Solver dialog. */
    const setSolverErrorText = (message: string | null): void => {
        solverError.textContent = message ?? '';
        solverError.classList.toggle('hidden', message === null);
    }

    /** Show or hide the solving state on the dialog's buttons and inputs. */
    const setSolverSolvingState = (solving: boolean): void => {
        // A new run starts from the current parameters: the previous
        // solution (if any) no longer belongs to them.
        if (solving) {
            setSolverSolvedState(false);
        }
        solverSolveButton.disabled = solving;
        solverAddConstraint.disabled = solving;
        solverChangeConstraint.disabled = solving;
        solverDeleteConstraint.disabled = solving;
        solverObjective.disabled = solving;
        solverChanging.disabled = solving;
        solverTarget.disabled = solving || readSolverGoal() !== 'value';
        solverNonNegative.disabled = solving;
        solverMethod.disabled = solving;
        solverCancelRunButton.classList.toggle('hidden', !solving);
    }

    /** Note shown when the start was already (near-)optimal. */
    const SOLVER_ALREADY_OPTIMAL_NOTE =
        'Your current values are already (near-)optimal — the solution is essentially your starting values.';

    /**
     * Show the finished-solve outcome in the dialog's status line — no
     * popup, no view swap; the form stays put. When the solve produced
     * a solution to keep, the Solve button becomes Keep Solution and
     * Restore Original Values appears; otherwise the button stays
     * Solve (the originals were already restored) and only the message
     * shows. The line is textContent, never innerHTML: the status and
     * message are app strings, but the rule costs nothing.
     */
    const showSolverOutcome = (result: SolverResultView): void => {
        const parts = [
            `${result.status} — objective ${result.objectiveAfter} (was ${result.objectiveBefore}).`,
            `Iterations: ${result.iterations}, Evaluations: ${result.evaluations}.`,
        ];
        if (result.message !== '') {
            parts.push(result.message);
        }
        if (result.alreadyOptimal) {
            parts.push(SOLVER_ALREADY_OPTIMAL_NOTE);
        }
        solverProgress.textContent = parts.join(' ');
        solverProgress.classList.remove('hidden');
        setSolverSolvedState(result.keepable);
        if (result.keepable) {
            solverSolveButton.focus();
        }
    }

    installFocusgroupFallback(toolbar);
    installLightDismissFallback(dialog);
    installLightDismissFallback(openDialog);
    // The Solver dialog is modeless (show, not showModal) so the sheet
    // stays interactive while it is open; it has closedby="closerequest",
    // so Esc closes it and a click outside does not dismiss it. No light
    // dismiss fallback: an outside click must never close it mid-solve.
    fileInput.accept = CONFIG.OPEN_ACCEPT;
    // The name cap bounds the input at the UI level too; the app still
    // validates at its boundary (a maxlength can be bypassed).
    solverSaveName.maxLength = CONFIG.SOLVER_MAX_SAVED_NAME_LENGTH;

    // The menu bar: shell actions map onto the same handlers the old
    // toolbar buttons called, so File > New still asks before discarding
    // a sheet with data, File > Open still uses the hidden file input,
    // and Tools > Solver opens the same dialog. Univer commands go to
    // the App, which owns the Univer instance.
    const onMenuShellAction = (action: MenuShellAction): void => {
        if (action === 'new') {
            // The app decides: a blank sheet resets at once, a sheet with
            // data shows the save prompt first.
            actions.onResetRequest();
        } else if (action === 'open') {
            fileInput.click();
        } else if (action === 'download') {
            actions.onExport();
        } else if (action === 'solver') {
            actions.onSolverOpen();
        } else if (action === 'conditional-formatting') {
            actions.onConditionalFormattingOpen('panel');
        } else if (action === 'data-bar') {
            actions.onConditionalFormattingOpen('data-bar');
        } else if (action === 'icon-set') {
            actions.onConditionalFormattingOpen('icon-set');
        } else if (action === 'about') {
            actions.onAbout();
        }
    };
    createMenuBar(menuBar, spriteUrl, {
        onShellAction: onMenuShellAction,
        onCommand: (commandId, params) => {
            actions.onMenuCommand(commandId, params);
        },
        onNumberFormat: (pattern) => {
            actions.onNumberFormat(pattern);
        },
    });

    // One delegated click listener for the account toolbar (see the
    // skill: event delegation, never a fresh listener per button).
    toolbar.addEventListener('click', (event) => {
        const button = (event.target as HTMLElement).closest('button');
        if (button === null) {
            return;
        }
        const action = button.getAttribute('data-action');
        if (!isToolbarAction(action)) {
            return;
        }
        if (action === 'signin') {
            actions.onSignIn();
        } else if (action === 'signout') {
            actions.onSignOut();
        }
    });

    // The file picker reports through change; clearing the value lets the
    // user pick the same file again afterwards.
    fileInput.addEventListener('change', () => {
        const file = fileInput.files?.[0];
        fileInput.value = '';
        if (file !== undefined) {
            actions.onOpenFile(file);
        }
    });

    // The dialogs report their outcome through returnValue: 'save',
    // 'discard', or 'cancel' from the button pressed; '' means dismissed
    // without choosing (Esc, backdrop click, or the close control), which
    // counts as Cancel — nothing is discarded.
    dialog.addEventListener('close', () => {
        const decision = readUnsavedChangesChoice(dialog.returnValue);
        dialog.returnValue = '';
        actions.onResetDecision(decision);
    });

    openDialog.addEventListener('close', () => {
        const decision = readUnsavedChangesChoice(openDialog.returnValue);
        openDialog.returnValue = '';
        actions.onOpenDecision(decision);
    });

    // The Solver form submits on Solve — or on Keep Solution, once a
    // solve has finished and the button has changed its label: the
    // submit then keeps the solution instead of starting a new run.
    solverForm.addEventListener('submit', (event) => {
        event.preventDefault();
        setSolverErrorText(null);
        if (solverSolved) {
            actions.onSolverKeep();
            return;
        }
        actions.onSolverSolve(readSolverForm(), [...solverConstraints]);
    });

    // Any edit to the Solver parameters ends the solved state and
    // re-checks Save. `input` catches keystrokes in the text fields
    // (objective, target, changing, save name, constraint edit row);
    // `change` catches the radios, the checkbox, and the selects.
    solverForm.addEventListener('input', () => {
        onSolverFormChanged();
    });
    solverForm.addEventListener('change', (event) => {
        const input = event.target as HTMLElement;
        if (input instanceof HTMLInputElement && input.name === 'solver-goal') {
            syncSolverTarget();
        }
        onSolverFormChanged();
    });

    // One delegated listener for the constraint list: a row click selects it
    // and fills the edit row for Change or Delete.
    solverConstraintsList.addEventListener('click', (event) => {
        const item = (event.target as HTMLElement).closest('li');
        if (item === null || item.dataset.index === undefined) {
            return;
        }
        const index = Number(item.dataset.index);
        const constraint = solverConstraints[index];
        if (constraint === undefined) {
            return;
        }
        selectedConstraint = index;
        fillConstraintEdit(constraint);
        renderSolverConstraints();
        // Selecting a row refills the edit row, which changes the
        // pending constraint Save would store — re-check Save. The
        // solve parameters themselves are untouched, so the solved
        // state (Keep Solution) stays.
        syncSaveButton();
    });

    solverAddConstraint.addEventListener('click', () => {
        const constraint = readConstraintEdit();
        if (constraint === null) {
            setSolverErrorText('Enter a cell or range and a number or cell for the constraint.');
            return;
        }
        solverConstraints.push(constraint);
        selectedConstraint = solverConstraints.length - 1;
        setSolverErrorText(null);
        renderSolverConstraints();
        onSolverFormChanged();
    });

    solverChangeConstraint.addEventListener('click', () => {
        if (selectedConstraint === null) {
            setSolverErrorText('Select a constraint to change first.');
            return;
        }
        const constraint = readConstraintEdit();
        if (constraint === null) {
            setSolverErrorText('Enter a cell or range and a number or cell for the constraint.');
            return;
        }
        solverConstraints[selectedConstraint] = constraint;
        setSolverErrorText(null);
        renderSolverConstraints();
        onSolverFormChanged();
    });

    solverDeleteConstraint.addEventListener('click', () => {
        if (selectedConstraint === null) {
            setSolverErrorText('Select a constraint to delete first.');
            return;
        }
        solverConstraints.splice(selectedConstraint, 1);
        selectedConstraint = null;
        solverConstraintLeft.value = '';
        solverConstraintRight.value = '';
        setSolverErrorText(null);
        renderSolverConstraints();
        onSolverFormChanged();
    });

    // Picking a saved model loads it into the dialog; picking the
    // placeholder just leaves the form as it is.
    solverSavedSelect.addEventListener('change', () => {
        syncDeleteSavedButton();
        const name = solverSavedSelect.value;
        if (name !== '') {
            setSolverErrorText(null);
            actions.onSavedSolverSelected(name);
        }
    });

    // Save stores the dialog's current parameters under the typed name.
    // The button is type="button", so this never submits the form.
    // Capture what is about to be saved first: if the app reports
    // success, this snapshot becomes the baseline and Save goes
    // disabled until the form changes again.
    solverSaveButton.addEventListener('click', () => {
        pendingSaveSnapshot = snapshotSolverState();
        actions.onSaveSolver(solverSaveName.value.trim());
    });

    solverDeleteSaved.addEventListener('click', () => {
        const name = solverSavedSelect.value;
        if (name !== '') {
            actions.onDeleteSavedSolver(name);
        }
    });

    solverCancelRunButton.addEventListener('click', () => {
        actions.onSolverCancelRun();
    });

    solverCloseButton.addEventListener('click', () => {
        solverDialog.close();
    });

    solverRestoreButton.addEventListener('click', () => {
        actions.onSolverRestore();
    });

    // Dismissing the dialog without a decision (Esc, backdrop, or the Close
    // button) is itself a decision the app must act on: cancel a running
    // solve, or keep a finished solution.
    solverDialog.addEventListener('close', () => {
        setSolverSolvingState(false);
        actions.onSolverDialogClosed();
    });

    return {
        setStatus(message: string): void {
            status.textContent = message;
        },
        setWorkbookName(name: string): void {
            workbookName.textContent = name;
        },
        openResetDialog(): void {
            dialog.showModal();
        },
        openConfirmDialog(fileName: string): void {
            openFileName.textContent = fileName;
            openDialog.showModal();
        },
        setSignedIn(user: SignedInUser): void {
            googleSlot.classList.add('hidden');
            signinButton.classList.add('hidden');
            if (user.picture !== '') {
                signedInAvatar.src = user.picture;
                signedInAvatar.classList.remove('hidden');
            } else {
                signedInAvatar.removeAttribute('src');
                signedInAvatar.classList.add('hidden');
            }
            signedInName.textContent = user.name;
            signedInUser.classList.remove('hidden');
            signoutButton.classList.remove('hidden');
        },
        setSignedOut(): void {
            signedInUser.classList.add('hidden');
            signoutButton.classList.add('hidden');
            signedInAvatar.removeAttribute('src');
            signedInName.textContent = '';
            if (googleButtonRendered) {
                googleSlot.classList.remove('hidden');
                signinButton.classList.add('hidden');
            } else {
                googleSlot.classList.add('hidden');
                signinButton.classList.remove('hidden');
            }
        },
        setGoogleButtonRendered(rendered: boolean): void {
            googleButtonRendered = rendered;
            if (rendered) {
                googleSlot.classList.remove('hidden');
                signinButton.classList.add('hidden');
            }
        },
        getGoogleButtonSlot(): HTMLElement {
            return googleSlot;
        },
        openSolverDialog(prefill: SolverFormValues & { constraints: SolverConstraintInput[] }): void {
            // Modeless: reopening while it is already open just focuses
            // it — never reset the form mid-solve or discard a finished
            // result, and never call show() on an open dialog (it throws).
            if (solverDialog.open) {
                solverDialog.focus();
                return;
            }
            // Fresh session: no solve has finished yet and nothing has
            // been saved yet. Reset before filling: the fill re-checks
            // Save, and it must see the fresh (null) baseline, not a
            // stale one from the previous session.
            setSolverSolvedState(false);
            savedSnapshot = null;
            pendingSaveSnapshot = null;
            fillSolverFormValues(prefill);
            setSolverErrorText(null);
            setSolverSolvingState(false);
            solverProgress.textContent = '';
            solverProgress.classList.add('hidden');
            // Modeless (show, not showModal): the sheet stays clickable
            // and editable while the dialog is open, before solving and
            // after a solve finishes.
            solverDialog.show();
        },
        readSolverFormValues(): SolverFormValues & { constraints: SolverConstraintInput[] } {
            return { ...readSolverForm(), constraints: collectSolverConstraints() };
        },
        fillSolverForm(prefill: SolverFormValues & { constraints: SolverConstraintInput[] }): void {
            fillSolverFormValues(prefill);
        },
        refreshSavedSolvers(models: SavedSolver[], selectedName: string | null): void {
            refreshSavedSolversList(models, selectedName);
        },
        setSolverError(message: string | null): void {
            setSolverErrorText(message);
        },
        setSolverSolving(solving: boolean): void {
            setSolverSolvingState(solving);
        },
        setSolverProgress(message: string | null): void {
            solverProgress.textContent = message ?? '';
            solverProgress.classList.toggle('hidden', message === null);
        },
        showSolverResults(result: SolverResultView): void {
            setSolverSolvingState(false);
            showSolverOutcome(result);
        },
        markSolverSaved(): void {
            // Promote the snapshot captured at Save click: it is what
            // was actually saved. (If no click preceded this — it
            // cannot, the app only calls it after a successful save —
            // the baseline is left alone.)
            if (pendingSaveSnapshot !== null) {
                savedSnapshot = pendingSaveSnapshot;
                pendingSaveSnapshot = null;
            }
            syncSaveButton();
        },
        closeSolverDialog(): void {
            if (solverDialog.open) {
                solverDialog.close();
            }
        },
    };
}
