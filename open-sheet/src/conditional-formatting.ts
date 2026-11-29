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
 * `resources` (via Univer's plugin-resource mechanism), so the IndexedDB
 * autosave keeps them and a reload restores them. The .xlsx export does
 * NOT keep them — SheetJS has no conditional-formatting support — so a
 * rule survives in the browser workbook but not in an exported file.
 * Custom-formula rules are evaluated by Univer's formula engine, never by
 * eval or new Function on user text.
 */
import '@univerjs/sheets-conditional-formatting/facade';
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

/** Open the built-in rules panel (the "Manage rules" view). */
export async function openConditionalFormattingPanel(api: FUniver): Promise<boolean> {
    return api.executeCommand(OpenConditionalFormattingOperator.id, {
        value: CF_PANEL_VIEW_RULE,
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
            activeSheet()?.addConditionalFormattingRule(rule);
            return rule.cfId;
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
