/**
 * Conditional formatting: the Univer plugins, the color-popup entry
 * points, and the test/debug helpers for rules.
 *
 * The feature itself is Univer's official
 * @univerjs/sheets-conditional-formatting (+ -ui) plugins, pinned to the
 * same 1.5.2 as the rest of the app. They own the rule engine (number,
 * text, date, rank, duplicate/unique, average, custom formula, plus color
 * scale, data bars, and icon sets), the rules side panel and rule editor,
 * and live re-evaluation on edits and recalculation. This module only wires
 * them in: opening the panel, and the debug handle's rule helpers.
 *
 * Persistence: the plugin stores its rules in the workbook snapshot's
 * `resources` (via Univer's plugin-resource mechanism), so they live
 * as long as the workbook is open. The .xlsx export does NOT keep
 * them — SheetJS has no conditional-formatting support — and nothing
 * is saved to the browser, so a rule survives neither a saved file
 * nor a reload (known limit, documented in the README).
 * Custom-formula rules are evaluated by Univer's formula engine, never by
 * eval or new Function on user text.
 */
import '@univerjs/sheets-conditional-formatting/facade';
// WHY this import, though nothing is named from it: the facade module
// extends FWorksheet with the rule methods (add/get/set/delete
// ConditionalFormattingRule) that createConditionalFormattingDebug calls
// below. Remove it and those methods are undefined at runtime — the
// import's only effect is that side-effect registration, and TypeScript
// will not warn you because the calls go through the FWorkbook type.
import type { Univer } from '@univerjs/core';
import { CommandType, ICommandService } from '@univerjs/core';
import type { FUniver } from '@univerjs/presets';
import type { FWorkbook } from '@univerjs/preset-sheets-core';
import { SetBackgroundColorCommand } from '@univerjs/sheets';
import { SetRangeTextColorCommand } from '@univerjs/sheets-ui';
import { IMenuManagerService, MenuItemType } from '@univerjs/ui';
import { OpenConditionalFormattingOperator } from '@univerjs/sheets-conditional-formatting-ui';
import { ConditionalFormattingViewModel } from '@univerjs/sheets-conditional-formatting';
import type { IConditionFormattingRule } from '@univerjs/sheets-conditional-formatting';
import { parseCellAddress } from './solver/model';

/**
 * OpenConditionalFormattingOperator's "view rules" value (CF_MENU_OPERATION
 * in the UI package — declared in its operation file but not re-exported
 * from the package entry point, so the number is named here).
 *
 * WHY 2 is the right value: the operator is a switch on that enum, and
 * the other values open something else — 1 creates a fresh rule in the
 * editor, 3 opens the editor prefilled for a highlight-cell rule, 4 for
 * rank, 5 for formula, 6 for color scale, 7 for data bar, 8 for icon
 * set, and 9/10 clear rules instead of opening anything. Only 2 opens
 * the panel with no new rule, i.e. the "Manage rules" view the menu
 * entry promises. Verified against the 1.5.2 operation source; if the
 * enum ever gains a value, re-check this number against that file.
 */
const CF_PANEL_VIEW_RULE = 2;

/** One matched rule for a cell, as the engine reports it. */
export type CellConditionalFormat = {
    cfId: string;
    matched: boolean;
    /** The style the rule applies when it matches (empty when it does not). */
    result: unknown;
    priority: number;
};

/** Test/debug helpers for conditional formatting rules (see the README). */
export type ConditionalFormattingDebug = {
    /** All rules on the active sheet, in priority order. */
    listCfRules: () => IConditionFormattingRule[];
    /** Add a rule; returns its id. */
    addCfRule: (rule: IConditionFormattingRule) => string;
    /** Replace a rule (same id, new contents). */
    setCfRule: (cfId: string, rule: IConditionFormattingRule) => void;
    /** Delete a rule by id. */
    deleteCfRule: (cfId: string) => void;
    /** The rules evaluated for one cell (empty when none apply). */
    getCellCf: (address: string) => CellConditionalFormat[] | null;
};

/**
 * Which conditional-formatting surface to open: the rules panel (Data
 * menu), or the editor for one rule type (Insert > Data Bar / Icon
 * Set — those lived on the old Insert ribbon tab; with the tab strip
 * gone, the menu items and the curated toolbar icons are their home).
 */
export type ConditionalFormattingView = 'panel' | 'data-bar' | 'icon-set';

/** The plugin operator value for a view (see the enum above). */
export function conditionalFormattingOperator(view: ConditionalFormattingView): number {
    return view === 'data-bar' ? 7 : view === 'icon-set' ? 8 : CF_PANEL_VIEW_RULE;
}

/**
 * Open conditional formatting for the current selection: the built-in
 * rules panel (the "Manage rules" view), or the data-bar / icon-set
 * editor. Operator values per the enum documented above: 2 = view
 * rules, 7 = data-bar editor, 8 = icon-set editor (the "Create
 * Conditional Formatting" entries of the old Insert tab's quick menus).
 */
export async function openConditionalFormattingPanel(
    api: FUniver,
    view: ConditionalFormattingView = 'panel',
): Promise<boolean> {
    const operator = conditionalFormattingOperator(view);
    return api.executeCommand(OpenConditionalFormattingOperator.id, {
        value: operator,
    });
}

/** Command that opens the rules panel; invoked from the color popups. */
export const OPEN_CF_PANEL_COMMAND_ID = 'app.command.open-conditional-formatting-panel';

/**
 * Move the Conditional formatting entry point into the color popups.
 *
 * The popups are Univer's color BUTTON_SELECTOR menu items: the
 * fill-color one (SetBackgroundColorCommand) and the font-color one
 * (SetRangeTextColorCommand, from @univerjs/sheets-ui — the toolbar item
 * that delegates to SetTextColorCommand, or to the inline-format variant
 * while the cell editor is active). Each dropdown renders the color
 * picker plus any menu items registered as children of that item's id —
 * the same child-item mechanism Univer itself uses for each popup's
 * Reset row (ResetBackgroundColorCommand / ResetTextColorCommand, order
 * 0). This registers an open-the-panel command once and merges a
 * "Conditional formatting…" row (order 1, right after Reset) under both
 * ids. No Univer code is patched: the command and the menu rows are both
 * public extension points.
 *
 * Call after the first workbook is created. The sheets-ui plugin
 * registers its toolbar menu from SheetUIController, which is only
 * instantiated in the plugin's onReady — and onReady runs when the
 * first unit is created, i.e. inside createWorkbook, not inside
 * createUniver. mergeMenu silently drops a merge whose key is missing,
 * so this waits (bounded: 5s) for the keys to appear before merging,
 * and returns true only when the row is in place under both (verified
 * by reading the menu back); the served-build harness is the real check.
 */
export async function registerConditionalFormattingColorEntries(
    univer: Univer,
    openPanel: () => void,
): Promise<boolean> {
    const injector = univer.__getInjector();
    injector.get(ICommandService).registerCommand({
        id: OPEN_CF_PANEL_COMMAND_ID,
        type: CommandType.OPERATION,
        handler: () => {
            openPanel();
            return true;
            // WHY true, not void: the command contract is boolean — a
            // handler that returns undefined reads as "failed" to callers
            // that check the result (and Univer's own command plumbing
            // treats a falsy return as not-executed). The panel open has
            // no failure of its own to report here, so true always.
        },
    });
    const menuManager = injector.get(IMenuManagerService);
    const menuKeys = [SetBackgroundColorCommand.id, SetRangeTextColorCommand.id];
    // Wait for the sheets-ui toolbar menu to exist before merging (see
    // the doc comment above); mergeMenu silently drops unknown keys.
    const deadline = Date.now() + 5000;
    while (
        menuKeys.some((key) => menuManager.getMenuByPositionKey(key).length === 0) &&
        Date.now() < deadline
    ) {
        await new Promise((resolve) => setTimeout(resolve, 50));
    }
    // WHY a factory returning a fresh object per call, not one shared
    // literal merged under both keys: the two popups each own their copy
    // in the menu tree, so a later merge or replace under one key must
    // not be able to disturb the other's node through a shared reference.
    const cfRow = () => ({
        order: 1,
        menuItemFactory: () => ({
            id: OPEN_CF_PANEL_COMMAND_ID,
            commandId: OPEN_CF_PANEL_COMMAND_ID,
            title: 'Conditional formatting…',
            type: MenuItemType.BUTTON,
        }),
    });
    menuManager.mergeMenu({
        [SetBackgroundColorCommand.id]: {
            [OPEN_CF_PANEL_COMMAND_ID]: cfRow(),
        },
        [SetRangeTextColorCommand.id]: {
            [OPEN_CF_PANEL_COMMAND_ID]: cfRow(),
        },
    });
    const placed = menuKeys.every((key) =>
        menuManager
            .getMenuByPositionKey(key)
            .some((schema) => schema.key === OPEN_CF_PANEL_COMMAND_ID),
    );
    if (!placed) {
        // WHY console.error is the only signal here: there is no status
        // channel for this step — start() cannot show a toast for a menu
        // row that never landed, and throwing would break app startup
        // over a non-fatal entry point. The error in the console (and the
        // false return) is the whole failure surface; the served-build
        // harness is the check that it never happens in practice.
        console.error('Conditional formatting entry did not land in the color popups.');
    }
    return placed;
}

/** Build the debug handle's conditional-formatting helpers. */
export function createConditionalFormattingDebug(
    univer: Univer | null,
    getWorkbook: () => FWorkbook | null,
): ConditionalFormattingDebug {
    // The workbook is replaced on Reset/Open, so resolve it on every call
    // instead of closing over the one that existed at startup.
    const activeSheet = () => getWorkbook()?.getActiveSheet() ?? null;
    return {
        listCfRules(): IConditionFormattingRule[] {
            return activeSheet()?.getConditionalFormattingRules() ?? [];
        },
        addCfRule(rule: IConditionFormattingRule): string {
            const sheet = activeSheet();
            if (sheet === null) {
                // No sheet to add to: a silent no-op, returning the id the
                // caller passed ('' when none) so the return still means
                // "the id of the rule that now exists", which here is none.
                return rule.cfId;
            }
            // WHY the id is read back instead of returning rule.cfId: the
            // engine never mutates the object passed in — AddCfCommand
            // spreads it into a stored copy with `cfId: rule.cfId || <generated>`,
            // so a caller that passed '' would get '' back while the stored
            // rule carries a generated id (verified against the 1.5.2
            // command source; the old code returned '' here). The generated
            // id is found by diffing the list before/after the add. An
            // explicit cfId is kept by the engine, so it is returned as-is.
            const before = new Set(sheet.getConditionalFormattingRules().map((r) => r.cfId));
            sheet.addConditionalFormattingRule(rule);
            if (rule.cfId !== '') {
                return rule.cfId;
            }
            return (
                sheet.getConditionalFormattingRules().find((r) => !before.has(r.cfId))?.cfId ??
                rule.cfId
            );
        },
        setCfRule(cfId: string, rule: IConditionFormattingRule): void {
            activeSheet()?.setConditionalFormattingRule(cfId, rule);
        },
        deleteCfRule(cfId: string): void {
            activeSheet()?.deleteConditionalFormattingRule(cfId);
        },
        getCellCf(address: string): CellConditionalFormat[] | null {
            const ref = parseCellAddress(address);
            const workbook = getWorkbook();
            const sheet = activeSheet();
            if (ref === null || univer === null || workbook === null || sheet === null) {
                // WHY null here and [] below: null means "cannot evaluate"
                // — a bad address, or no Univer/workbook/sheet to evaluate
                // against — while [] means "evaluated, and no rule applies
                // to this cell" (including when the sheet has no rules at
                // all). Callers distinguish "nothing to show" from "no
                // sheet open" by that split, so do not collapse them.
                return null;
            }
            const viewModel = univer
                .__getInjector()
                .get(ConditionalFormattingViewModel);
            const found = viewModel.getCellCfs(
                workbook.getId(),
                sheet.getSheetId(),
                ref.row,
                ref.col,
            );
            if (found === undefined) {
                // Defensive only: the 1.5.2 view model always returns an
                // array (empty when nothing applies), never undefined, so
                // this branch is not reachable through the real engine —
                // it guards the type, which allows undefined, against a
                // future engine change. [] here keeps the same meaning as
                // the empty-array return below: evaluated, no rule applies.
                return [];
            }
            return found.map((entry) => ({
                cfId: entry.cfId,
                matched: entry.matched,
                result: entry.result,
                priority: entry.priority,
            }));
        },
    };
}
