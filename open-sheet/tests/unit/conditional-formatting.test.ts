/**
 * Unit tests for conditional formatting (Univer plugins
 * @univerjs/sheets-conditional-formatting and
 * @univerjs/sheets-conditional-formatting-ui).
 *
 * The engine is exercised headlessly: a Univer instance + Sheets plugin +
 * formula engine + CF core plugin run in Node (no DOM). The UI plugin is
 * not registered here — its panel is covered by the Playwright harness
 * (tests/verify-cf.mjs).
 *
 * Two engine behaviours shape these tests, both verified against the
 * 1.5.2 sources:
 *  - Evaluation can be asynchronous. Rules whose pre-computation runs
 *    through the formula engine (custom formula, average, rank,
 *    duplicate/unique, date rules) and rule/value changes in general only
 *    show up in getCellCfs after the engine settles and the view model's
 *    per-cell cache is refreshed. Tests therefore poll for the expected
 *    verdict (expectMatch) instead of asserting immediately after a
 *    mutation — the same settle pattern the Solver model uses.
 *  - Text comparison is case-SENSITIVE in 1.5.2 (plain indexOf/=== in the
 *    highlight-cell calculate unit; no lower-casing anywhere in the CF
 *    bundles), despite the docs page claiming case-insensitive matching.
 *    The text tests use same-case values and one test pins this behaviour.
 */
import { describe, expect, it } from 'vitest';
import {
    CellValueType,
    ICommandService,
    IResourceLoaderService,
    LocaleType,
    Univer,
    UniverInstanceType,
    type IWorkbookData,
} from '@univerjs/core';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import sheetsEnUS from '@univerjs/sheets/locale/en-US';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { SetRangeValuesCommand } from '@univerjs/sheets';
import cfEnUS from '@univerjs/sheets-conditional-formatting/locale/en-US';
import {
    AddCfCommand,
    CFNumberOperator,
    CFRuleType,
    CFSubRuleType,
    CFTextOperator,
    CFTimePeriodOperator,
    ConditionalFormattingRuleModel,
    ConditionalFormattingStyleComposer,
    ConditionalFormattingViewModel,
    DeleteCfCommand,
    SetCfCommand,
    UniverSheetsConditionalFormattingPlugin,
    type IConditionFormattingRule,
    type IConditionalFormattingRuleConfig,
    type IHighlightCell,
} from '@univerjs/sheets-conditional-formatting';
import { buildBlankWorkbookSnapshot } from '../../src/blank-workbook';
import { parseCellAddress } from '../../src/solver/model';
import { CONFIG } from '../../src/config';

const RED = '#ff0000';
const GREEN = '#00ff00';
const BLUE = '#0000ff';

/** Column A, rows 1-5 (0-based rows 0-4, column 0). */
const COLUMN_A = { startRow: 0, endRow: 4, startColumn: 0, endColumn: 0 };

function fill(bg: string): { bg: { rgb: string } } {
    return { bg: { rgb: bg } };
}

function numberRule(
    operator: CFNumberOperator,
    value: number,
    bg = RED,
    ranges = [COLUMN_A],
): IConditionFormattingRule {
    return {
        cfId: '',
        stopIfTrue: false,
        ranges,
        // The operator is the full enum here; the rule config type narrows
        // it per sub-type, so the config is cast (the callers only pass
        // single-value operators).
        rule: {
            type: CFRuleType.highlightCell,
            subType: CFSubRuleType.number,
            operator,
            value,
            style: fill(bg),
        } as IConditionalFormattingRuleConfig,
    };
}

function betweenRule(
    low: number,
    high: number,
    notBetween = false,
    bg = RED,
): IConditionFormattingRule {
    return {
        cfId: '',
        stopIfTrue: false,
        ranges: [COLUMN_A],
        rule: {
            type: CFRuleType.highlightCell,
            subType: CFSubRuleType.number,
            operator: notBetween ? CFNumberOperator.notBetween : CFNumberOperator.between,
            value: [low, high],
            style: fill(bg),
        },
    };
}

function textRule(
    operator: CFTextOperator,
    value: string,
    bg = RED,
): IConditionFormattingRule {
    return {
        cfId: '',
        stopIfTrue: false,
        ranges: [COLUMN_A],
        rule: {
            type: CFRuleType.highlightCell,
            subType: CFSubRuleType.text,
            operator,
            value,
            style: fill(bg),
        },
    };
}

/** Excel serial for local midnight today (Excel epoch 1899-12-30). */
function todaySerial(): number {
    const now = new Date();
    const localMidnightUtc = Date.UTC(now.getFullYear(), now.getMonth(), now.getDate());
    return Math.floor((localMidnightUtc - Date.UTC(1899, 11, 30)) / 86400000);
}

/** A headless Univer with Sheets + formula engine + CF core, one workbook. */
class CfHarness {
    private readonly univer: Univer;
    private readonly unitId: string;
    private readonly subUnitId: string;

    constructor(options: { values?: Record<string, string | number>; snapshot?: IWorkbookData } = {}) {
        // Load the Sheets + CF locales, as the app does: without them the
        // Sheets command permission check throws "Locale not initialized".
        this.univer = new Univer({
            locale: LocaleType.EN_US,
            locales: { [LocaleType.EN_US]: { ...sheetsEnUS, ...cfEnUS } },
        });
        this.univer.registerPlugin(UniverSheetsPlugin);
        this.univer.registerPlugin(UniverFormulaEnginePlugin);
        this.univer.registerPlugin(UniverSheetsConditionalFormattingPlugin);

        const snapshot = options.snapshot ?? buildBlankWorkbookSnapshot();
        if (options.values) {
            const sheet = Object.values(snapshot.sheets)[0];
            sheet.cellData = {};
            for (const [address, value] of Object.entries(options.values)) {
                const ref = parseCellAddress(address);
                if (!ref) throw new Error(`bad address ${address}`);
                const row = sheet.cellData[ref.row] ?? {};
                // The engine checks cell.t for date/average/rank rules, so
                // snapshot cells carry their type, as real typed cells do.
                row[ref.col] = {
                    v: value,
                    t: typeof value === 'number' ? CellValueType.NUMBER : CellValueType.STRING,
                };
                sheet.cellData[ref.row] = row;
            }
        }
        const workbook = this.univer.createUnit(UniverInstanceType.UNIVER_SHEET, snapshot) as unknown as {
            getUnitId(): string;
            getActiveSheet(): { getSheetId(): string };
        };
        this.unitId = workbook.getUnitId();
        this.subUnitId = workbook.getActiveSheet().getSheetId();
    }

    private get injector() {
        return this.univer.__getInjector();
    }

    dispose(): void {
        this.univer.dispose();
    }

    async addRule(rule: IConditionFormattingRule): Promise<boolean> {
        return this.injector
            .get(ICommandService)
            .executeCommand(AddCfCommand.id, {
                unitId: this.unitId,
                subUnitId: this.subUnitId,
                rule,
            });
    }

    async setRule(rule: IConditionFormattingRule): Promise<boolean> {
        return this.injector
            .get(ICommandService)
            .executeCommand(SetCfCommand.id, {
                unitId: this.unitId,
                subUnitId: this.subUnitId,
                rule,
            });
    }

    async deleteRule(cfId: string): Promise<boolean> {
        return this.injector
            .get(ICommandService)
            .executeCommand(DeleteCfCommand.id, {
                unitId: this.unitId,
                subUnitId: this.subUnitId,
                cfId,
            });
    }

    /** Write a cell value through the Sheets command (as the app does). */
    async setValue(row: number, col: number, value: string | number): Promise<boolean> {
        return this.injector
            .get(ICommandService)
            .executeCommand(SetRangeValuesCommand.id, {
                unitId: this.unitId,
                subUnitId: this.subUnitId,
                range: { startRow: row, endRow: row, startColumn: col, endColumn: col },
                value: [[{ v: value }]],
            });
    }

    listRules(): IConditionFormattingRule[] {
        return (
            this.injector
                .get(ConditionalFormattingRuleModel)
                .getSubunitRules(this.unitId, this.subUnitId) ?? []
        );
    }

    /** The engine's verdicts for one cell: only the matching entries. */
    matched(row: number, col: number): { cfId: string; result: unknown }[] {
        const found =
            this.injector
                .get(ConditionalFormattingViewModel)
                .getCellCfs(this.unitId, this.subUnitId, row, col) ?? [];
        return found.filter((entry) => entry.matched);
    }

    /**
     * Poll until the cell has exactly `expectedCount` matching rules (or
     * the deadline passes — the following expect then reports the failure).
     * Rule evaluation is partly asynchronous: a fresh verdict may take a
     * tick for the formula engine and the view-model cache to settle.
     */
    async waitForMatch(row: number, col: number, expectedCount: number, timeoutMs = 2000): Promise<void> {
        const deadline = Date.now() + timeoutMs;
        while (Date.now() < deadline) {
            if (this.matched(row, col).length === expectedCount) return;
            await new Promise((resolve) => setTimeout(resolve, 10));
        }
    }

    /** waitForMatch + the assertion, for one line per verdict. */
    async expectMatch(row: number, col: number, expectedCount: number): Promise<void> {
        await this.waitForMatch(row, col, expectedCount);
        expect(this.matched(row, col)).toHaveLength(expectedCount);
    }

    /** The composed style for one cell (null when no rule matches). */
    composedStyle(row: number, col: number): IHighlightCell['style'] | null {
        // The composer is an injectable service: it fetches the cell verdicts
        // itself and merges them, honouring stopIfTrue. Its result wraps the
        // merged style in a `{ style }` object.
        return (
            this.injector
                .get(ConditionalFormattingStyleComposer)
                .composeStyle(this.unitId, this.subUnitId, row, col)?.style ?? null
        );
    }

    /**
     * The full workbook snapshot the app autosaves (rules live in resources).
     * This is the same call the facade's FWorkbook.save() makes; the plain
     * model save() would drop the CF resources.
     */
    saveSnapshot(): IWorkbookData {
        return this.injector.get(IResourceLoaderService).saveUnit(this.unitId) as unknown as IWorkbookData;
    }
}

describe('conditional formatting rules', () => {
    it.each([
        [CFNumberOperator.greaterThan, 5, [true, false, false]],
        [CFNumberOperator.greaterThanOrEqual, 5, [true, false, true]],
        [CFNumberOperator.lessThan, 5, [false, true, false]],
        [CFNumberOperator.lessThanOrEqual, 5, [false, true, true]],
        [CFNumberOperator.equal, 5, [false, false, true]],
        [CFNumberOperator.notEqual, 5, [true, true, false]],
    ])('number %s against 10 / 3 / 5', async (operator, threshold, expected) => {
        const harness = new CfHarness({ values: { A1: 10, A2: 3, A3: 5 } });
        try {
            await harness.addRule(numberRule(operator, threshold));
            for (let i = 0; i < 3; i++) {
                await harness.expectMatch(i, 0, expected[i] ? 1 : 0);
            }
        } finally {
            harness.dispose();
        }
    });

    it('between matches the inclusive range; not between matches outside it', async () => {
        const harness = new CfHarness({ values: { A1: 1, A2: 5, A3: 9 } });
        try {
            await harness.addRule(betweenRule(3, 7));
            await harness.expectMatch(0, 0, 0);
            await harness.expectMatch(1, 0, 1);
            await harness.expectMatch(2, 0, 0);
            await harness.addRule(betweenRule(3, 7, true, GREEN));
            // The not-between rule matches the two outside cells.
            await harness.expectMatch(0, 0, 1);
            await harness.expectMatch(2, 0, 1);
        } finally {
            harness.dispose();
        }
    });

    it.each([
        [CFTextOperator.containsText, 'app', [true, false]],
        [CFTextOperator.notContainsText, 'app', [false, true]],
        [CFTextOperator.beginsWith, 'app', [true, false]],
        [CFTextOperator.endsWith, 'ple', [true, false]],
        [CFTextOperator.equal, 'apple', [true, false]],
        [CFTextOperator.notEqual, 'apple', [false, true]],
    ])('text %s against "apple" / "banana"', async (operator, needle, expected) => {
        const harness = new CfHarness({ values: { A1: 'apple', A2: 'banana' } });
        try {
            await harness.addRule(textRule(operator, needle));
            await harness.expectMatch(0, 0, expected[0] ? 1 : 0);
            await harness.expectMatch(1, 0, expected[1] ? 1 : 0);
        } finally {
            harness.dispose();
        }
    });

    it('text comparison is case-sensitive in 1.5.2 (docs claim otherwise)', async () => {
        const harness = new CfHarness({ values: { A1: 'Apple', A2: 'APPLE' } });
        try {
            await harness.addRule(textRule(CFTextOperator.containsText, 'app'));
            // 'Apple' does not contain lowercase 'app'; neither does 'APPLE'.
            await harness.expectMatch(0, 0, 0);
            await harness.expectMatch(1, 0, 0);
            await harness.addRule(textRule(CFTextOperator.containsText, 'App', GREEN));
            await harness.expectMatch(0, 0, 1);
            await harness.expectMatch(1, 0, 0);
        } finally {
            harness.dispose();
        }
    });

    it('empty / not-empty matches blank cells', async () => {
        const harness = new CfHarness({ values: { A1: 'x' } });
        try {
            await harness.addRule(textRule(CFTextOperator.equal, ''));
            await harness.expectMatch(0, 0, 0);
            await harness.expectMatch(1, 0, 1);
            await harness.addRule(textRule(CFTextOperator.notEqual, '', GREEN));
            await harness.expectMatch(0, 0, 1);
            await harness.expectMatch(1, 0, 1);
        } finally {
            harness.dispose();
        }
    });

    it('date is today matches only today', async () => {
        const serial = todaySerial();
        const harness = new CfHarness({ values: { A1: serial, A2: serial - 1, A3: serial + 1 } });
        try {
            await harness.addRule({
                cfId: '',
                stopIfTrue: false,
                ranges: [COLUMN_A],
                rule: {
                    type: CFRuleType.highlightCell,
                    subType: CFSubRuleType.timePeriod,
                    operator: CFTimePeriodOperator.today,
                    style: fill(RED),
                },
            });
            await harness.expectMatch(0, 0, 1);
            await harness.expectMatch(1, 0, 0);
            await harness.expectMatch(2, 0, 0);
        } finally {
            harness.dispose();
        }
    });

    it('custom formula evaluates through the formula engine', async () => {
        const harness = new CfHarness({ values: { A1: 10, A2: 3 } });
        try {
            await harness.addRule({
                cfId: '',
                stopIfTrue: false,
                ranges: [COLUMN_A],
                rule: {
                    type: CFRuleType.highlightCell,
                    subType: CFSubRuleType.formula,
                    // The formula lives in `value`, not a `formula` field
                    // (the facade's whenFormulaSatisfied sets rule.value).
                    value: '=A1>5',
                    style: fill(RED),
                },
            });
            await harness.expectMatch(0, 0, 1);
            await harness.expectMatch(1, 0, 0);
        } finally {
            harness.dispose();
        }
    });

    it('average rule compares against the range mean', async () => {
        const harness = new CfHarness({ values: { A1: 10, A2: 20, A3: 30 } });
        try {
            await harness.addRule({
                cfId: '',
                stopIfTrue: false,
                ranges: [COLUMN_A],
                rule: {
                    type: CFRuleType.highlightCell,
                    subType: CFSubRuleType.average,
                    operator: CFNumberOperator.greaterThan,
                    style: fill(RED),
                },
            });
            // Mean is 20, so only 30 is above it.
            await harness.expectMatch(0, 0, 0);
            await harness.expectMatch(1, 0, 0);
            await harness.expectMatch(2, 0, 1);
        } finally {
            harness.dispose();
        }
    });

    it('rank rule matches the top N', async () => {
        const harness = new CfHarness({ values: { A1: 10, A2: 20, A3: 30 } });
        try {
            await harness.addRule({
                cfId: '',
                stopIfTrue: false,
                ranges: [COLUMN_A],
                rule: {
                    type: CFRuleType.highlightCell,
                    subType: CFSubRuleType.rank,
                    value: 1,
                    isBottom: false,
                    isPercent: false,
                    style: fill(RED),
                },
            });
            await harness.expectMatch(0, 0, 0);
            await harness.expectMatch(1, 0, 0);
            await harness.expectMatch(2, 0, 1);
        } finally {
            harness.dispose();
        }
    });

    it('duplicate / unique rules split repeated values', async () => {
        const harness = new CfHarness({ values: { A1: 'x', A2: 'x', A3: 'y' } });
        try {
            await harness.addRule({
                cfId: '',
                stopIfTrue: false,
                ranges: [COLUMN_A],
                rule: {
                    type: CFRuleType.highlightCell,
                    subType: CFSubRuleType.duplicateValues,
                    style: fill(RED),
                },
            });
            await harness.expectMatch(0, 0, 1);
            await harness.expectMatch(1, 0, 1);
            await harness.expectMatch(2, 0, 0);
            await harness.addRule({
                cfId: '',
                stopIfTrue: false,
                ranges: [COLUMN_A],
                rule: {
                    type: CFRuleType.highlightCell,
                    subType: CFSubRuleType.uniqueValues,
                    style: fill(GREEN),
                },
            });
            await harness.expectMatch(2, 0, 1);
        } finally {
            harness.dispose();
        }
    });

    it('a rule only applies inside its range', async () => {
        const harness = new CfHarness({ values: { A1: 10, B1: 10 } });
        try {
            await harness.addRule(numberRule(CFNumberOperator.greaterThan, 5, RED, [COLUMN_A]));
            await harness.expectMatch(0, 0, 1);
            await harness.expectMatch(0, 1, 0);
        } finally {
            harness.dispose();
        }
    });

    it('the highest-priority (newest) matching rule wins the fill', async () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            await harness.addRule(numberRule(CFNumberOperator.greaterThan, 5, RED));
            await harness.addRule(numberRule(CFNumberOperator.greaterThan, 8, GREEN));
            await harness.waitForMatch(0, 0, 2);
            const style = await harness.composedStyle(0, 0);
            expect(style?.bg?.rgb).toBe(GREEN);
        } finally {
            harness.dispose();
        }
    });

    it('stopIfTrue suppresses lower-priority rules', async () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            // Lower rule: red fill AND blue font. Upper rule: green fill,
            // stopIfTrue. Both match, so getCellCfs reports two matches;
            // the composer is what applies stopIfTrue.
            const lower: IConditionFormattingRule = {
                cfId: '',
                stopIfTrue: false,
                ranges: [COLUMN_A],
                rule: {
                    type: CFRuleType.highlightCell,
                    subType: CFSubRuleType.number,
                    operator: CFNumberOperator.greaterThan,
                    value: 5,
                    style: { bg: { rgb: RED }, cl: { rgb: BLUE } },
                },
            };
            await harness.addRule(lower);
            const upper = numberRule(CFNumberOperator.greaterThan, 8, GREEN);
            upper.stopIfTrue = true;
            await harness.addRule(upper);
            await harness.waitForMatch(0, 0, 2);
            const style = harness.composedStyle(0, 0);
            expect(style?.bg?.rgb).toBe(GREEN);
            // The lower rule's font colour is suppressed, not merged in.
            expect(style?.cl).toBeUndefined();
        } finally {
            harness.dispose();
        }
    });

    it('editing a cell value re-evaluates the rule live', async () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            await harness.addRule(numberRule(CFNumberOperator.greaterThan, 5));
            await harness.expectMatch(0, 0, 1);
            await harness.setValue(0, 0, 3);
            await harness.expectMatch(0, 0, 0);
            await harness.setValue(0, 0, 7);
            await harness.expectMatch(0, 0, 1);
        } finally {
            harness.dispose();
        }
    });

    it('editing a rule changes which cells match', async () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            await harness.addRule(numberRule(CFNumberOperator.greaterThan, 5));
            await harness.expectMatch(0, 0, 1);
            const stored = harness.listRules()[0];
            const edited: IConditionFormattingRule = {
                ...stored,
                rule: {
                    ...stored.rule,
                    operator: CFNumberOperator.greaterThan,
                    value: 15,
                } as IConditionalFormattingRuleConfig,
            };
            await harness.setRule(edited);
            await harness.expectMatch(0, 0, 0);
        } finally {
            harness.dispose();
        }
    });

    it('deleting a rule clears its fill', async () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            await harness.addRule(numberRule(CFNumberOperator.greaterThan, 5));
            await harness.expectMatch(0, 0, 1);
            const cfId = harness.listRules()[0].cfId;
            await harness.deleteRule(cfId);
            await harness.expectMatch(0, 0, 0);
            expect(harness.listRules()).toHaveLength(0);
        } finally {
            harness.dispose();
        }
    });

    it('rules survive a save/load round trip', async () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        let saved: IWorkbookData;
        try {
            await harness.addRule(numberRule(CFNumberOperator.greaterThan, 5));
            await harness.expectMatch(0, 0, 1);
            saved = harness.saveSnapshot();
        } finally {
            harness.dispose();
        }
        // Restore from the saved snapshot in a fresh Univer, as the app
        // does when it reloads from IndexedDB.
        const restored = new CfHarness({ snapshot: saved });
        try {
            expect(restored.listRules()).toHaveLength(1);
            await restored.expectMatch(0, 0, 1);
        } finally {
            restored.dispose();
        }
    });

    it('the workbook id stays the app workbook id', () => {
        expect(CONFIG.WORKBOOK_ID).toBe('open-sheet-workbook');
    });
});
