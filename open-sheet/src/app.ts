/**
 * The App: the single state owner for the whole page.
 * It owns the Univer instance, the workbook, and the shell; every change goes
 * through an explicit action (exportXlsx, resetWorkbook). The file is
 * the only persistence (Jeff, Dec 19, 2026): the site always starts
 * with an empty workbook, nothing is saved to or loaded from browser
 * storage, and Save (.xlsx) carries the cells plus the full Solver
 * state (current parameters and named saved models).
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
    SheetsConditionalFormattingUIMenuSchema,
    UniverSheetsConditionalFormattingUIPlugin,
} from '@univerjs/sheets-conditional-formatting-ui';
import UniverSheetsConditionalFormattingUIEnUS from '@univerjs/sheets-conditional-formatting-ui/locale/en-US';
import { SheetsUIMenuSchema } from '@univerjs/sheets-ui';
import { IMenuManagerService, RibbonStartGroup } from '@univerjs/ui';
import { ICommandService } from '@univerjs/core';
import type { ICellData, IWorkbookData } from '@univerjs/core';
import { CONFIG } from './config';
import { buildBlankWorkbookSnapshot } from './blank-workbook';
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
import type {
    ConditionalFormattingDebug,
    ConditionalFormattingView,
} from './conditional-formatting';
import { createLiveColumnResize } from './live-resize';
import { createSolver } from './solver/engine';
import type { Solver, SolverEvaluation } from './solver/engine';
import { formatSolverNumber } from './solver/format';
import { isEssentiallyOptimal } from './solver/results';
import type { SolverGoal } from './solver/results';
import { SolverModel, computeViolations, parseCellAddress, parseConstraint, parseRange, rangeSize } from './solver/model';
import type { CellRef, OriginalCell, RangeRef, SolverConstraint } from './solver/model';
import { buildFastEvaluator, FastEvalUnsupported } from './solver/fast-eval';
import type { FastEvaluator } from './solver/fast-eval';
import { shouldWriteDisplay } from './solver/display';
import { solverParamsHasContent, type SolverParams } from './solver/params';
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
    /**
     * Display write-back (fast path only): whether cosmetic writes of
     * the current best point into the changing cells are still
     * wanted. Shared with the evaluate closure, which flips it off
     * if the fast path is abandoned mid-run (the sheet-backed path
     * writes every trial itself, so display writes would be
     * redundant there) — and flipped off here if a display write
     * ever throws, so a cosmetic failure cannot repeat every
     * interval for the rest of the solve.
     */
    displayActive: { active: boolean };
    /** When the last display write happened; run start counts, so a quick solve never display-writes. */
    displayLastWriteAt: number;
    /** The point last shown in the changing cells; starts as the initial point. */
    displayLastWritten: number[];
};

/** Test/debug hook exposed on window (documented in the README). */
export type AiOfficeDebugHandle = {
    /** Set a cell on Sheet1, or on the named sheet when given. */
    setCell: (address: string, value: number | string, sheetName?: string) => void;
    getStatus: () => string;
    inspectCell: (address: string, sheetName?: string) => {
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
        /** Font family/size as stored (null when unset) — Format > Font checks. */
        fontFamily: string | null;
        fontSize: number | null;
        /** Alignment/wrap enum values as stored (null when unset). */
        horizontalAlign: number | null;
        verticalAlign: number | null;
        wrapStrategy: number | null;
        /** Text rotation as stored: angle, or vertical flag (null when unset). */
        textRotation: { angle: number; vertical: boolean } | null;
        shrinkToFit: boolean;
        /** Border sides present, e.g. ['t','b','l','r'] (empty when none). */
        borderSides: string[];
        /** Number-format pattern as stored (null = General). */
        numberFormat: string | null;
    } | null;
    /** Make a cell/range the active selection — menu commands act on it. */
    selectCell: (address: string) => void;
    /** Freeze, gridlines, zoom, and merges of Sheet1 — View/Format checks. */
    getSheetState: () => {
        freeze: { startRow: number; startColumn: number; xSplit: number; ySplit: number };
        showGridlines: boolean | null;
        zoomRatio: number | null;
        /** Merged ranges as A1 notations, e.g. ['A1:B2']. */
        merges: string[];
    } | null;
    listSheets: () => string[];
    /** Name of the currently active tab, or null — Solver targeting checks. */
    getActiveSheetName: () => string | null;
    /** Make the named tab active — Solver targeting checks. */
    setActiveSheet: (sheetName: string) => void;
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
 * Curate the single icon toolbar row (Univer's 'simple' ribbon).
 *
 * The simple ribbon renders only the ribbon.start position — the old
 * Home tab's groups (history, format, layout, number, others) — with no
 * tab strip. That leaves the Insert/Data/View functions Jeff uses often
 * (conditional formatting, data bars, icon sets, freeze) reachable
 * only through our menu bar. This merges those four items into the
 * start position's layout group as well, reusing the plugins' own
 * menu-item factories from their exported schemas, so icons, dropdowns,
 * disabled/hidden state, and commands are exactly Univer's — nothing is
 * re-implemented and no DOM is patched.
 *
 * Why borrow factories instead of writing our own toolbar buttons: the
 * factories carry the observables (value$, disabled$, hidden$) and the
 * selection dropdowns (freeze choices, zoom percentages, data-bar and
 * icon-set presets) that a hand-rolled button would have to duplicate
 * and keep in sync with Univer's state.
 *
 * Why each curated copy gets a NEW item id (commandId keeps the real
 * command): the simple ribbon flattens every tab's groups into one
 * row, so at wide windows (~1640px+, when nothing collapses into the
 * overflow) the original Insert/Data/View copies render next to our
 * curated copies. Univer 1.5.2 keys its single open-toolbar-dropdown
 * state by item id, so two visible copies sharing an id fight over
 * that state and the dropdown never opens (Jeff's wide-window bug,
 * reproduced 2026-12-14: popup absent at 1680/1920/2560px, fine at
 * <=1600px where the originals are still collapsed). A distinct id
 * with commandId pointing at the original command is Univer's own
 * documented shape for reusing a command under two menu items.
 *
 * Why the layout group: it is the last group that stays visible at
 * ordinary window widths. The number group (the wide "General"
 * selector) and the others group after it overflow into the toolbar's
 * ⋮ menu around 1440px, which would hide the very icons this adds.
 * Orders: layout holds alignment/wrap/merge at 0–9, so the curated
 * items follow at 20+ as their own cluster. If a future Univer
 * renames a schema key, that item is skipped (and the harness, which
 * clicks every curated toolbar icon, fails loudly) rather than startup
 * breaking over a toolbar extra.
 *
 * The Data Bar / Icon Set dropdowns keep their "Create Conditional
 * Formatting" entry: with the tab strip gone there is no Data tab for
 * it to duplicate, and the entry opens the editor for that rule type,
 * which is the useful path from the toolbar. (The old dedup that
 * stripped it existed only because the Insert and Data tabs both
 * showed it.)
 */
export function curateSimpleToolbar(univer: Univer): void {
    const layout = curatedToolbarLayout(
        SheetsConditionalFormattingUIMenuSchema as unknown as ToolbarCfSchema,
        SheetsUIMenuSchema as unknown as ToolbarSheetsSchema,
    );
    const menuManager = univer.__getInjector().get(IMenuManagerService);
    menuManager.mergeMenu({ [RibbonStartGroup.LAYOUT]: layout });
    menuManager.updateMenuConfig(TOOLBAR_HIDDEN_MENU_CONFIG);
}

/** One node of a Univer menu schema (the subset curation reads). */
export type ToolbarSchemaNode = {
    order?: number;
    menuItemFactory?: (accessor: unknown) => unknown;
    [key: string]: unknown;
};

/**
 * The CF plugin's menu schema shape: flat, keyed by ribbon group then
 * item id ({ 'ribbon.insert.cell': {…}, 'ribbon.data.rules': {…} }).
 */
export type ToolbarCfSchema = Record<string, Record<string, ToolbarSchemaNode | undefined>>;

/**
 * The sheets-ui menu schema shape: groups nested under their tab
 * position ({ 'ribbon.view': { 'ribbon.view.display': {…} } }).
 */
export type ToolbarSheetsSchema = Record<
    string,
    Record<string, Record<string, ToolbarSchemaNode | undefined>>
>;

/**
 * The subset of a Univer menu item curation rewrites. Everything else
 * (icon, tooltip, observables, params, type) passes through untouched
 * by spreading the factory's item, so plugin state stays authoritative.
 */
export type CuratedToolbarItem = {
    id: string;
    commandId?: string;
    selections?: unknown;
    [key: string]: unknown;
};

/** One dropdown option of a selector item (the subset curation reads). */
export type CuratedToolbarOption = {
    id?: string;
    label?: unknown;
    value?: string | number;
    params?: unknown;
    [key: string]: unknown;
};

/**
 * Data-bar colour presets offered in the curated dropdown. Univer's
 * own dropdown has a single row labelled just "Data Bar" which applies
 * the default orange preset — it works, but reads as a dead/empty
 * option because nothing says clicking it applies anything (Jeff,
 * 2026-12-14). Naming the colours makes every row's effect obvious,
 * and the extra colours are the choice Google Sheets offers. Colours
 * are static literals (never user input), so no validation surface is
 * added; the rest of each preset's params are copied from Univer's
 * own default option so min/max/gradient semantics stay the plugin's.
 */
export const DATA_BAR_PRESETS: readonly {
    label: string;
    value: string;
    positiveColor: string;
    nativeColor: string;
}[] = [
    // First entry matches Univer's default (main-button) colours.
    { label: 'Orange data bar', value: 'open-sheet.data-bar.orange', positiveColor: '#ffbe38', nativeColor: '#abd91a' },
    { label: 'Blue data bar', value: 'open-sheet.data-bar.blue', positiveColor: '#5b9bd5', nativeColor: '#f8696b' },
    { label: 'Green data bar', value: 'open-sheet.data-bar.green', positiveColor: '#63be7b', nativeColor: '#f8696b' },
    { label: 'Purple data bar', value: 'open-sheet.data-bar.purple', positiveColor: '#a371f7', nativeColor: '#f8696b' },
];

/**
 * Clearer names for Univer's icon-set preset rows. "Rank / Shape /
 * Direction" are category names that do not say what appears in the
 * cell; each row actually applies a concrete icon style, so the label
 * now names that style first and keeps Univer's category in brackets.
 * Keyed by the plugin's locale keys so a renamed key simply leaves
 * the original label in place instead of breaking the dropdown.
 */
export const ICON_SET_PRESET_LABELS: Record<string, string> = {
    'sheets-conditional-formatting-ui.iconSet.rank': 'Stars (rank)',
    'sheets-conditional-formatting-ui.iconSet.shape': 'Traffic lights (shape)',
    'sheets-conditional-formatting-ui.iconSet.direction': 'Arrows (direction)',
};

/**
 * Rewrite one factory-produced item for its curated toolbar copy:
 * unique id (see curateSimpleToolbar for the wide-window dropdown
 * bug), commandId preserved, and — for Data Bar / Icon Set — dropdown
 * rows that say what they apply. Pure and defensive: any shape it
 * does not recognise passes through with only the id/commandId
 * rewrite, so a future Univer change degrades to the old behaviour
 * instead of breaking the toolbar. The factory's item and options
 * are never mutated (the original copy elsewhere in the row shares
 * those objects).
 */
export function curatedToolbarItem(originalId: string, item: unknown): unknown {
    if (typeof item !== 'object' || item === null) {
        return item;
    }
    const source = item as CuratedToolbarItem;
    const curated: CuratedToolbarItem = {
        ...source,
        id: `open-sheet.toolbar.${originalId}`,
        // Main-button clicks execute commandId ?? id; without this the
        // unique id would be sent as a command and silently do nothing.
        commandId: source.commandId ?? originalId,
    };
    if (Array.isArray(source.selections)) {
        const options = source.selections as CuratedToolbarOption[];
        if (originalId === 'sheet.command.add-data-bar-conditional-rule') {
            curated.selections = dataBarPresetOptions(options);
        } else if (originalId === 'sheet.command.add-icon-set-conditional-rule') {
            curated.selections = options.map((option) =>
                typeof option.label === 'string' &&
                ICON_SET_PRESET_LABELS[option.label] !== undefined
                    ? { ...option, label: ICON_SET_PRESET_LABELS[option.label] }
                    : option,
            );
        }
    }
    return curated;
}

/**
 * Expand Univer's single "Data Bar" preset row into named colour
 * presets, keeping its Create/Clear rows (the ones carrying their own
 * command ids) after them. The preset row is recognised as the option
 * with no id of its own — it executes through the item's
 * selectionsCommandId with its params. If that shape is not found,
 * the options pass through unchanged.
 */
export function dataBarPresetOptions(
    options: CuratedToolbarOption[],
): CuratedToolbarOption[] {
    const presetIndex = options.findIndex((option) => option.id === undefined);
    const preset = presetIndex >= 0 ? options[presetIndex] : undefined;
    if (
        preset === undefined ||
        typeof preset.params !== 'object' ||
        preset.params === null
    ) {
        return options;
    }
    const baseParams = preset.params as Record<string, unknown>;
    const presets = DATA_BAR_PRESETS.map((colour) => ({
        ...preset,
        label: colour.label,
        // Distinct values: the dropdown marks the row matching the
        // item's current value, and Univer's preset and Clear rows
        // share one value, which made the checkmark ambiguous.
        value: colour.value,
        params: {
            ...baseParams,
            positiveColor: colour.positiveColor,
            nativeColor: colour.nativeColor,
        },
    }));
    return [
        ...options.slice(0, presetIndex),
        ...presets,
        ...options.slice(presetIndex + 1),
    ];
}

/**
 * Build the layout-group merge for the curated toolbar icons from the
 * plugins' exported schemas. Pure (schemas in, merge record out) so
 * the skip-on-missing, distinct-key, order, and placeholder-on-throw
 * behaviour is unit-tested without a Univer instance; the harness
 * then clicks the real icons in the served build.
 */
export function curatedToolbarLayout(
    cfSchema: ToolbarCfSchema,
    sheetsSchema: ToolbarSheetsSchema,
): Record<string, { order: number; menuItemFactory: (accessor: unknown) => unknown }> {
    const viewDisplay = sheetsSchema['ribbon.view']?.['ribbon.view.display'];
    // [item id, schema entry, order in the layout group]. The ids are
    // Univer 1.5.2's command/menu ids; the harness clicks each curated
    // icon and asserts its effect, so a renamed id cannot slip through.
    const curated: [string, ToolbarSchemaNode | undefined, number][] = [
        // Data > Conditional formatting (the rules panel).
        [
            'sheet.operation.open.conditional.formatting.panel',
            cfSchema['ribbon.data.rules']?.['sheet.operation.open.conditional.formatting.panel'],
            20,
        ],
        // Insert > Data Bar / Icon Set quick presets.
        [
            'sheet.command.add-data-bar-conditional-rule',
            cfSchema['ribbon.insert.cell']?.['sheet.command.add-data-bar-conditional-rule'],
            21,
        ],
        [
            'sheet.command.add-icon-set-conditional-rule',
            cfSchema['ribbon.insert.cell']?.['sheet.command.add-icon-set-conditional-rule'],
            22,
        ],
        // View > Freeze (dropdown: to selection / row / column / first
        // row / first column / cancel). Zoom is deliberately not
        // curated: the footer already carries a zoom slider and
        // percentage, and View > Zoom covers exact levels — the wide
        // selector would push Number format into the overflow.
        ['sheet.toolbar.sheet-frozen', viewDisplay?.['sheet.toolbar.sheet-frozen'], 23],
    ];
    const layout: Record<
        string,
        { order: number; menuItemFactory: (accessor: unknown) => unknown }
    > = {};
    for (const [id, entry, order] of curated) {
        if (typeof entry?.menuItemFactory !== 'function') {
            continue;
        }
        const factory = entry.menuItemFactory;
        // The schema key must differ from the item's own id: the same
        // factory also lives at its original position (Data/Insert/View
        // groups, which the simple ribbon still carries into its
        // overflow), and Univer's toolbar collapse measurement keys
        // items by schema key — a duplicate key makes the curated copy
        // collapse with the original's late position, hiding it at
        // every width (verified against the served build).
        layout[`open-sheet.toolbar.${id}`] = {
            order,
            menuItemFactory: (accessor: unknown) => {
                try {
                    return curatedToolbarItem(id, factory(accessor));
                } catch {
                    // The toolbar first renders before the first workbook
                    // exists, and some factories read plugin services
                    // (the conditional-formatting one reads the sheets
                    // selection service) that register only with that
                    // workbook. Throwing here breaks the toolbar's first
                    // render; a disabled placeholder keeps the row
                    // intact, and the re-render after the workbook opens
                    // calls the factory again and gets the real item
                    // (verified against the served build: the harness
                    // clicks every curated icon). The placeholder carries
                    // the same unique id + commandId as the real curated
                    // item so it can never share dropdown state with the
                    // original copy either.
                    return {
                        id: `open-sheet.toolbar.${id}`,
                        commandId: id,
                        title: id,
                        disabled: true,
                    };
                }
            },
        };
    }
    return layout;
}

/**
 * Toolbar defaults hidden to make room for the curated icons: at
 * ordinary window widths (~1440px) the row is already full, so the
 * curated icons would overflow into the ⋮ menu and never be one click
 * away. These low-frequency defaults move to menu-only (all are in
 * the Format menu): Clear formatting, Shrink to fit, Text rotate,
 * Increase/Decrease font size, Text wrap, and Vertical align. In
 * exchange the row gains conditional formatting, data bars, icon
 * sets, and freeze, and keeps Paste, horizontal align, merge, and the
 * Number format selector (with Percentage and Currency, which used to
 * overflow). This is Univer's own updateMenuConfig curation API;
 * removing an entry here brings the icon back.
 */
export const TOOLBAR_HIDDEN_MENU_CONFIG: Record<string, { hidden: boolean }> = {
    'ui.command.clear-formatting': { hidden: true },
    'sheet.command.set-shrink-to-fit': { hidden: true },
    'sheet.command.set-text-rotation': { hidden: true },
    'sheet.command.set-range-font-increase': { hidden: true },
    'sheet.command.set-range-font-decrease': { hidden: true },
    'sheet.command.set-text-wrap': { hidden: true },
    'sheet.command.set-vertical-text-align': { hidden: true },
    // The original Insert/Data/View copies of the curated icons. The
    // simple ribbon flattens all tabs into one row, so at wide windows
    // these render as duplicates beside the curated copies (and, before
    // the unique-id fix, broke their dropdowns). Menu config is keyed
    // by item id, and the curated copies now carry unique ids, so
    // hiding the original ids removes only the duplicates. Their
    // commands stay reachable from the curated icons and our menu bar.
    'sheet.operation.open.conditional.formatting.panel': { hidden: true },
    'sheet.command.add-data-bar-conditional-rule': { hidden: true },
    'sheet.command.add-icon-set-conditional-rule': { hidden: true },
    'sheet.toolbar.sheet-frozen': { hidden: true },
};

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

/** A rectangular selection range, as the facade reports it. */
export type NumberFormatRange = {
    row: number;
    col: number;
    height: number;
    width: number;
};

/**
 * Build the per-cell values Univer's numfmt command takes, or null
 * when the selection exceeds the cap (the caller then applies
 * nothing and explains in the status line — partial formatting would
 * be worse than none). Pure so the cap boundary, multi-range, and
 * General (null pattern) cases are unit-tested directly. Overlapping
 * ranges produce duplicate cells, which the command applies in
 * order; degenerate ranges (zero height/width) contribute nothing.
 */
export function numberFormatValues(
    ranges: readonly NumberFormatRange[],
    pattern: string | null,
    maxCells: number,
): { row: number; col: number; pattern: string | null }[] | null {
    let cellCount = 0;
    for (const range of ranges) {
        cellCount += range.height * range.width;
    }
    if (cellCount > maxCells) {
        return null;
    }
    const values: { row: number; col: number; pattern: string | null }[] = [];
    for (const range of ranges) {
        for (let row = 0; row < range.height; row++) {
            for (let col = 0; col < range.width; col++) {
                values.push({ row: range.row + row, col: range.col + col, pattern });
            }
        }
    }
    return values;
}

export class App {
    #univer: Univer | null = null;
    #univerAPI: FUniver | null = null;
    #workbook: FWorkbook | null = null;
    #shell: Shell | null = null;
    /**
     * True while the Solver dialog is open. Export reads the live form
     * then, so Save carries what is in the dialog right now — not
     * only what was remembered when it last closed (Jeff, Dec 19: save
     * a model, save without closing, and the Solver was missing).
     */
    #solverDialogOpen = false;
    #statusMessage: string = CONFIG.STATUS_LOADING;
    /** File read and waiting on the open-confirm dialog, if any. */
    #pendingOpen: {
        fileName: string;
        snapshot: IWorkbookData;
        solverParams: ImportedSolverParams | null;
        savedSolvers: SavedSolver[];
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
     * extension) when a file is open, otherwise 'Untitled'. In-memory
     * only — a reload starts empty and shows 'Untitled' again.
     */
    #workbookFileName: string = CONFIG.WORKBOOK_NAME;

    /** Create Univer, open a fresh blank workbook, wire the shell. */
    async start(spriteUrl: string): Promise<void> {
        const { univer, univerAPI } = createUniver({
            locale: LocaleType.EN_US,
            locales: {
                [LocaleType.EN_US]: mergeLocales(
                    UniverPresetSheetsCoreEnUS,
                    UniverSheetsConditionalFormattingEnUS,
                    UniverSheetsConditionalFormattingUIEnUS,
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
                    // Google Sheets layout (Jeff, Dec 14): no ribbon tab
                    // strip (Home/Insert/Formulas/Data/View). The
                    // 'simple' ribbon renders one icon toolbar row —
                    // the old Home groups — under our menu bar, with
                    // the formula bar below it. The other tabs'
                    // functions live in the menu bar, plus the curated
                    // frequent icons curateSimpleToolbar adds to the
                    // row. (header:false is not an alternative: it
                    // removes the toolbar and formula bar too.)
                    ribbonType: 'simple',
                    formulaBar: true,
                }),
            ],
        });
        this.#univer = univer;
        this.#univerAPI = univerAPI;

        // Add the frequent Insert/Data/View icons (conditional
        // formatting, data bars, icon sets, freeze) to the single
        // toolbar row — see curateSimpleToolbar for why and how. Merged
        // now, before the first workbook, so the toolbar's first render
        // includes them (a later merge does not re-render the row).
        curateSimpleToolbar(univer);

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
                this.handleSaveSolver(name);
            },
            onDeleteSavedSolver: (name) => {
                this.handleDeleteSavedSolver(name);
            },
            onSolverDialogClosed: () => {
                this.handleSolverDialogClosed();
            },
            onMenuCommand: (commandId, params) => {
                void this.executeMenuCommand(commandId, params);
            },
            onNumberFormat: (pattern) => {
                void this.applyNumberFormat(pattern);
            },
            onConditionalFormattingOpen: (view) => {
                void this.handleConditionalFormattingOpen(view);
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

        // Always start empty (Jeff, Dec 19, 2026): no workbook, Solver
        // parameters, or saved models are loaded from browser storage.
        // Whatever the user wants back comes from opening their file,
        // which carries all of it. The legacy autosave database older
        // builds wrote is deleted so stale sheet data does not linger
        // in the browser; failure (private mode, another tab holding
        // it open) is harmless and ignored.
        try {
            indexedDB.deleteDatabase(CONFIG.IDB_DB_NAME);
        } catch {
            // No IndexedDB in this browser: nothing to clean up.
        }
        this.#shell.setWorkbookName(this.#workbookFileName);
        this.openWorkbook(buildBlankWorkbookSnapshot());
        this.setStatus(CONFIG.STATUS_READY);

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
            void this.handleConditionalFormattingOpen('panel');
        });


        this.exposeDebugHandle();
    }

    /** Open a workbook from a snapshot. Nothing is persisted: the file is the save. */
    private openWorkbook(snapshot: Parameters<FUniver['createWorkbook']>[0]): void {
        if (this.#univerAPI === null) {
            throw new Error('Univer is not started yet.');
        }
        this.#workbook = this.#univerAPI.createWorkbook(snapshot);
    }

    /**
     * The Solver parameters an export should carry: the live dialog
     * form while the dialog is open (what the user sees is what saves),
     * otherwise the last-used parameters. Reading the form also
     * refreshes the remembered parameters, so reopening the dialog
     * after a save shows the same values that were saved.
     */
    private currentSolverParams(): SolverParams | null {
        if (this.#solverDialogOpen) {
            const current = this.#shell?.readSolverFormValues();
            if (current !== undefined) {
                this.#solverLastParams = {
                    ...current,
                    constraints: current.constraints.map((constraint) => ({ ...constraint })),
                };
            }
        }
        return this.#solverLastParams;
    }

    /**
     * Save the current workbook as an .xlsx file, with everything:
     * cells, current Solver parameters, and named saved models. The
     * Excel solver_* names are scoped to the tab active right now, so
     * Excel's own Solver model belongs to the tab the user was on;
     * inside Open Sheet the parameters are unqualified addresses and
     * always run on whichever tab is active when Solve is clicked.
     */
    private exportXlsx(): void {
        if (this.#workbook === null) {
            return;
        }
        try {
            const activeSheetName =
                this.#workbook.getActiveSheet()?.getSheetName() ?? CONFIG.SHEET_NAME;
            exportSnapshotToXlsx(
                this.#workbook.save(),
                this.currentSolverParams(),
                this.#savedSolvers,
                activeSheetName,
            );
            this.setStatus(CONFIG.STATUS_EXPORTED);
        } catch (error) {
            console.error('Failed to export the workbook.', error);
            this.setStatus(CONFIG.STATUS_EXPORT_FAILED);
        }
    }

    /** Replace the current workbook with a snapshot (Open / Reset). */
    private async replaceWorkbook(snapshot: IWorkbookData, status: string): Promise<void> {
        if (this.#univerAPI === null || this.#workbook === null) {
            return;
        }
        // The Solver dialog is modeless, so the user can replace the
        // workbook mid-solve; the run writes to the sheet being disposed,
        // so cancel it first (restoring the originals) and close the
        // dialog — its parameters belonged to the old workbook. A
        // finished run just needs its state cleared. Cancelling never
        // closes the dialog itself (Cancel stops the run only — Jeff,
        // Dec 19, 2026), so the explicit close below is what dismisses
        // it here.
        if (this.#solverRun !== null) {
            if (!this.#solverRun.finished) {
                this.handleSolverCancelRun();
            } else {
                this.#solverRun = null;
            }
        }
        // Close the dialog without remembering its form: the caller has
        // already set the Solver state for the incoming workbook (the
        // file's, or empty on Reset), and the close handler reading the
        // old form would resurrect the previous workbook's parameters.
        // Clearing the open flag first is what tells the handler this
        // close is a replacement, not the user dismissing the dialog.
        this.#solverDialogOpen = false;
        this.#shell?.closeSolverDialog();
        this.#univerAPI.disposeUnit(this.#workbook.getId());
        this.openWorkbook(snapshot);
        this.setStatus(status);
    }

    /**
     * True when replacing the workbook would lose work: any cell value
     * or formula, any Solver parameters with content (including what
     * is typed in the open dialog right now), or any named saved
     * model. Solver-only work on a blank sheet still prompts — since
     * Dec 19 the file is the only save, so discarding it silently
     * would lose the model exactly like discarding cells.
     */
    private isWorkbookDirty(): boolean {
        const workbook = this.#workbook;
        if (workbook === null) {
            return false;
        }
        return (
            snapshotHasData(workbook.save()) ||
            solverParamsHasContent(this.currentSolverParams()) ||
            this.#savedSolvers.length > 0
        );
    }

    /** Replace the workbook with a fresh blank one, Solver state included. */
    private async resetWorkbook(): Promise<void> {
        // Everything goes: cells, current parameters, saved models,
        // and the header name. A reset that kept the Solver setup
        // would surprise exactly like the old reload-restore did.
        this.#solverLastParams = null;
        this.#savedSolvers = [];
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
            savedSolvers: opened.savedSolvers,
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
        // The Solver state becomes exactly the file's: its parameters
        // prefill the dialog, its saved models fill the menu, and a
        // file without them clears both — the previous workbook's
        // setup must not leak into this one. The parameters are
        // unqualified addresses, so Solve runs them on whichever tab
        // is active then, not the tab they were saved on.
        this.#solverLastParams =
            pending.solverParams === null ? null : { ...pending.solverParams };
        this.#savedSolvers = pending.savedSolvers;
        // The header shows the opened file's name from here on
        // (truncated to the display cap; written via textContent).
        this.#workbookFileName = pending.fileName.slice(
            0,
            CONFIG.WORKBOOK_MAX_FILE_NAME_LENGTH,
        );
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

    /**
     * Apply a Format > Number format pattern to the current selection.
     *
     * Univer's desktop command (sheet.command.numfmt.set.numfmt) takes
     * explicit per-cell values, not "the selection", so the values are
     * built here from the facade selection. The pattern is a static
     * string from the menu model (null = General, which clears the
     * format), never user input. The cell count is capped: a whole-
     * sheet selection is ~16M cells, and building that many value
     * objects would hang the tab — over the cap, nothing is applied and
     * the status line says so, rather than silently formatting part of
     * the selection.
     */
    private async applyNumberFormat(pattern: string | null): Promise<void> {
        if (this.#univer === null || this.#univerAPI === null) {
            return;
        }
        const worksheet = this.#univerAPI.getActiveWorkbook()?.getActiveSheet();
        const ranges = (worksheet?.getSelection()?.getActiveRangeList() ?? []).map((range) => ({
            row: range.getRow(),
            col: range.getColumn(),
            height: range.getHeight(),
            width: range.getWidth(),
        }));
        const values = numberFormatValues(ranges, pattern, CONFIG.NUMBER_FORMAT_MAX_CELLS);
        if (values === null) {
            this.setStatus(CONFIG.STATUS_NUMBER_FORMAT_TOO_LARGE);
            return;
        }
        if (values.length === 0) {
            return;
        }
        await this.executeMenuCommand('sheet.command.numfmt.set.numfmt', { values });
    }

    /**
     * Open conditional formatting for the current selection: the rules
     * panel (Data menu), or the data-bar / icon-set editor (Insert
     * menu) — see ConditionalFormattingView.
     */
    private async handleConditionalFormattingOpen(view: ConditionalFormattingView): Promise<void> {
        if (this.#univerAPI === null) {
            return;
        }
        try {
            const opened = await openConditionalFormattingPanel(this.#univerAPI, view);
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
        this.#solverDialogOpen = true;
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

    /**
     * A saved model was picked from the menu: load it into the dialog.
     * The parameters are unqualified addresses with no sheet attached,
     * so loading a model never retargets the tab it was saved on —
     * Solve runs it on whichever tab is active at that moment.
     */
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

    /**
     * Save the dialog's current parameters under the typed name. The
     * list lives in memory and travels in the saved file; there
     * is no browser-storage write to fail, so Save always succeeds
     * once the name is valid.
     */
    private handleSaveSolver(name: string): void {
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
        // is included, same as the dialog-close remember. The saved
        // form also becomes the current parameters, so a Save
        // right after Save — dialog still open — carries both.
        this.#solverLastParams = {
            ...current,
            constraints: current.constraints.map((constraint) => ({ ...constraint })),
        };
        this.#savedSolvers = upsertSavedSolver(this.#savedSolvers, trimmed, {
            ...current,
            constraints: [...current.constraints],
        });
        this.#shell?.setSolverError(null);
        this.#shell?.refreshSavedSolvers(this.#savedSolvers, trimmed);
        // The Save button goes disabled until the form changes again.
        this.#shell?.markSolverSaved();
    }

    /** Delete the selected saved model (in memory; the next Save reflects it). */
    private handleDeleteSavedSolver(name: string): void {
        this.#savedSolvers = removeSavedSolver(this.#savedSolvers, name);
        this.#shell?.refreshSavedSolvers(this.#savedSolvers, null);
    }

    /**
     * Build the fast trial evaluator for a solve, or null to use the
     * sheet-backed evaluation. Null when the workbook snapshot is
     * unavailable, when the dependency closure uses an unsupported
     * construct, or when the fast evaluation at the starting point
     * disagrees with the sheet's settled objective/constraint values
     * — the cross-check is what makes trusting a second formula
     * evaluator safe: a semantic difference shows up at the start,
     * before any trial depends on it.
     */
    #buildFastEvaluator(
        activeSheetName: string,
        objective: CellRef,
        changing: RangeRef,
        constraints: SolverConstraint[],
        initial: number[],
        objectiveBefore: number,
        model: SolverModel,
    ): FastEvaluator | null {
        if (this.#workbook === null) {
            return null;
        }
        let evaluator: FastEvaluator | null;
        try {
            const snapshot = this.#workbook.save();
            evaluator = buildFastEvaluator(
                Object.values(snapshot.sheets)
                    .filter((sheet) => sheet !== undefined && sheet !== null)
                    .map((sheet) => ({
                        name: sheet.name ?? '',
                        cellData: sheet.cellData ?? {},
                    })),
                activeSheetName,
                objective,
                changing,
                constraints,
            );
        } catch {
            // A snapshot that cannot be taken or read is not a solve
            // failure: the sheet path needs no snapshot.
            return null;
        }
        if (evaluator === null) {
            return null;
        }
        let check;
        try {
            check = evaluator.evaluate(initial);
        } catch {
            return null;
        }
        const agrees = (fast: number | null, sheetValue: number | null): boolean => {
            if (fast === null || sheetValue === null) {
                return fast === sheetValue;
            }
            return Math.abs(fast - sheetValue) <= 1e-9 * Math.max(1, Math.abs(sheetValue));
        };
        if (!agrees(check.objective, objectiveBefore)) {
            return null;
        }
        // Constraint sides too: a fast objective with wrong constraint
        // values would search the wrong feasible set.
        const sheetViolations = computeViolations(constraints, (ref) => model.readCell(ref));
        if (
            check.violations.length !== sheetViolations.length ||
            check.violations.some((violation, index) => !agrees(violation, sheetViolations[index] ?? null))
        ) {
            return null;
        }
        return evaluator;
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
        // The run targets the tab active RIGHT NOW (Jeff, Dec 19,
        // 2026): parameters are unqualified addresses with no sheet
        // attached — not the tab they were typed, saved, or loaded
        // from. The model binds to this sheet object for the whole
        // run, so switching tabs mid-solve does not retarget it.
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
        // Fast trial evaluation (Jeff, Dec 19, 2026): when the
        // objective's dependency closure uses only supported formula
        // constructs, trials are evaluated from a frozen snapshot in
        // JavaScript instead of writing each trial into the sheet and
        // waiting for a whole-workbook recalculation — measured ~2.8s
        // per evaluation on Jeff's three-sheet portfolio file, where
        // the objective depends on a few dozen cells. The sheet stays
        // the source of truth: the fast evaluator is cross-checked
        // against the sheet's settled values at the starting point
        // before it is trusted, anything unsupported falls back to
        // the sheet-backed evaluation, and the final solution (or the
        // restored originals) is still written through the sheet.
        let fastEvaluator = this.#buildFastEvaluator(
            sheet.getSheetName(),
            objective,
            changing,
            parsedConstraints,
            initial,
            objectiveBefore,
            model,
        );
        // Progress per evaluation, not per engine slice: one slice is
        // ten steps, and on a heavy workbook the first slice alone
        // took over a minute with a blank progress line (measured).
        // Updates are throttled so a fast solve does not repaint the
        // dialog thousands of times.
        // Display write-back state (see SolverRun.displayActive): on
        // only while the fast path is evaluating, because the
        // sheet-backed path already writes every trial into the
        // changing cells — the numbers move there without help.
        const displayActive = { active: fastEvaluator !== null };
        let evaluationCount = 0;
        let lastProgressAt = 0;
        const evaluate = async (trial: number[]): Promise<SolverEvaluation> => {
            let result;
            if (fastEvaluator !== null) {
                try {
                    result = fastEvaluator.evaluate(trial);
                } catch (error) {
                    if (!(error instanceof FastEvalUnsupported) && !(error instanceof RangeError)) {
                        throw error;
                    }
                    // A construct only met at run time (matrix in
                    // scalar context, a cycle, a dependency chain too
                    // deep to recurse): abandon the fast path for the
                    // rest of the run and evaluate this trial through
                    // the sheet instead.
                    fastEvaluator = null;
                    // The sheet path writes trials itself from here
                    // on; cosmetic display writes stop.
                    displayActive.active = false;
                    result = await model.evaluate(objective, changing, trial, parsedConstraints);
                }
            } else {
                result = await model.evaluate(objective, changing, trial, parsedConstraints);
            }
            evaluationCount++;
            const now = performance.now();
            // A cancel during the await above already put the
            // cancelled message in the progress line; a late result
            // must not overwrite it.
            if (
                !model.isCancelled &&
                now - lastProgressAt >= CONFIG.SOLVER_PROGRESS_MIN_INTERVAL_MS
            ) {
                lastProgressAt = now;
                this.#shell?.setSolverProgress(
                    `Solving… ${evaluationCount} evaluations` +
                        (result.objective === null
                            ? ''
                            : ` — objective ${formatSolverNumber(result.objective)}`),
                );
            }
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
            displayActive,
            displayLastWriteAt: performance.now(),
            displayLastWritten: [...initial],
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
            this.maybeWriteSolverDisplay(run, state.bestX);
            run.timer = window.setTimeout(() => {
                void this.runSolverSlice();
            }, 0);
        }
    }

    /**
     * Cosmetic display write-back during a fast solve (Jeff, Dec 19,
     * 2026: the changing-cell numbers used to move while running).
     * Throttled by shouldWriteDisplay so the whole-workbook
     * recalculation each write triggers stays rare next to thousands
     * of fast evaluations per second.
     *
     * Safety: the write cannot corrupt the solve. The fast
     * evaluator's snapshot was frozen and cross-checked before the
     * run started, evaluation never reads the sheet, and the
     * changing cells are validated non-formula cells — writing the
     * best point into them changes only what the user sees (and the
     * recalculated objective cell, which nothing reads until the
     * finish path settles it). The write is not awaited: Univer
     * recalculates asynchronously, and waiting for it would
     * reintroduce exactly the cost the fast path avoids. End states
     * stay exact because finishSolverRun writes the final solution
     * (or the originals) and Cancel/Close/restore write the
     * originals over whatever the display last showed; a cancel
     * also clears #solverRun, so no slice — and therefore no display
     * write — can land after it. A write that throws is cosmetic
     * only: log it, turn display writes off for this run, and let
     * the solve continue untouched.
     */
    private maybeWriteSolverDisplay(run: SolverRun, bestX: number[]): void {
        if (!run.displayActive.active || run.model.isCancelled) {
            return;
        }
        const now = performance.now();
        if (
            !shouldWriteDisplay({
                now,
                lastWriteAt: run.displayLastWriteAt,
                lastWritten: run.displayLastWritten,
                next: bestX,
                intervalMs: CONFIG.SOLVER_DISPLAY_WRITE_INTERVAL_MS,
            })
        ) {
            return;
        }
        try {
            run.model.writeValues(run.changing, bestX);
        } catch (error) {
            console.error('Solver display write failed; continuing without it.', error);
            run.displayActive.active = false;
            return;
        }
        run.displayLastWriteAt = now;
        run.displayLastWritten = [...bestX];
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

    /**
     * Cancel a running solve and restore the originals. The dialog
     * STAYS OPEN (Jeff, Dec 19, 2026): Cancel stops the run, it does
     * not dismiss the dialog — only Close, Esc, or the backdrop does
     * that, so the parameters are still there to adjust and re-solve.
     * Dialog ownership therefore lives with the callers that mean to
     * close: handleSolverDialogClosed runs after the dialog already
     * closed, and replaceWorkbook closes it explicitly right after
     * cancelling. This method never closes it itself.
     */
    private handleSolverCancelRun(): void {
        // Cancelled while the setup was still running: there is no run
        // to restore yet — abandon the setup now, dialog stays open.
        if (this.#solverStarting) {
            this.abandonSolverSetup();
            this.#shell?.setSolverSolving(false);
            // The outcome goes in the dialog's progress line as well as
            // the status bar: the dialog is still open in front of the
            // user, so the feedback belongs where they are looking.
            // (When this runs from the dialog-closed or replaceWorkbook
            // path the line is hidden with the dialog and cleared on
            // the next open, so setting it is harmless there.)
            this.#shell?.setSolverProgress(CONFIG.STATUS_SOLVER_CANCELLED);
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
        // Dialog stays open (see the method comment): report the
        // outcome in its progress line, not just the status bar.
        this.#shell?.setSolverProgress(CONFIG.STATUS_SOLVER_CANCELLED);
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
        // last-used parameters instead of blank defaults, and a
        // Save carries them. The close event fires for every close
        // path (Close button, Esc, programmatic close), so this covers
        // them all. No validation here: a half-filled form is still
        // worth remembering, and Solve-time validation is unchanged.
        // Exception: a close during workbook replacement (flag already
        // cleared by replaceWorkbook) must not resurrect the old
        // workbook's form over the incoming file's parameters.
        if (this.#solverDialogOpen) {
            const current = this.#shell?.readSolverFormValues();
            if (current !== undefined) {
                this.#solverLastParams = { ...current, constraints: [...current.constraints] };
            }
        }
        this.#solverDialogOpen = false;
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
            setCell: (address, value, sheetName) => {
                this.#workbook
                    ?.getSheetByName(sheetName ?? CONFIG.SHEET_NAME)
                    ?.getRange(address)
                    .setValue(value);
            },
            getStatus: () => this.#statusMessage,
            inspectCell: (address, sheetName) => {
                const sheet = this.#workbook?.getSheetByName(sheetName ?? CONFIG.SHEET_NAME);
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
                    fontFamily: styleData?.ff ?? null,
                    fontSize: styleData?.fs ?? null,
                    horizontalAlign: styleData?.ht ?? null,
                    verticalAlign: styleData?.vt ?? null,
                    wrapStrategy: styleData?.tb ?? null,
                    textRotation:
                        styleData?.tr == null
                            ? null
                            : {
                                  angle: styleData.tr.a ?? 0,
                                  vertical: styleData.tr.v === 1,
                              },
                    shrinkToFit: styleData?.stf === 1,
                    // Border sides are keyed t/b/l/r (plus diagonals);
                    // a side counts only when its style is set (not the
                    // NONE style a cleared border leaves behind).
                    borderSides: Object.entries(styleData?.bd ?? {})
                        .filter(([, side]) => side != null && side.s !== 0)
                        .map(([side]) => side),
                    numberFormat: styleData?.n?.pattern ?? null,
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
                    // Zoom also lives only on the snapshot (1 = 100%).
                    zoomRatio: sheetSnapshot?.zoomRatio ?? null,
                    merges: sheet.getMergeData().map((range) => range.getA1Notation()),
                };
            },
            listSheets: () =>
                this.#workbook?.getSheets().map((sheet) => sheet.getSheetName()) ?? [],
            getActiveSheetName: () =>
                this.#workbook?.getActiveSheet()?.getSheetName() ?? null,
            setActiveSheet: (sheetName) => {
                const sheet = this.#workbook?.getSheetByName(sheetName);
                if (sheet !== null && sheet !== undefined) {
                    this.#workbook?.setActiveSheet(sheet);
                }
            },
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
