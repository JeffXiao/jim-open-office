/**
 * Conditional formatting: the Univer plugins, the toolbar entry point, and
 * the test/debug helpers for rules.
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
import type { FUniver } from '@univerjs/presets';
import type { FWorkbook } from '@univerjs/preset-sheets-core';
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
