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
 *
 * Coverage map (see also tests/verify-cf.mjs, which owns the served
 * panel): the first describe exercises the engine through its own
 * commands (Add/Set/DeleteCfCommand); the later describes exercise the
 * module's own exports in src/conditional-formatting.ts —
 * openConditionalFormattingPanel, registerConditionalFormattingColorEntries
 * and createConditionalFormattingDebug — which previously had zero direct
 * unit tests. The debug handle has no facade layer headlessly (no
 * presets, no FWorkbook), so CfHarness.fakeWorkbook() stands in for one:
 * its sheet methods call the same commands with the same params the
 * facade mixin (FWorksheetConditionalFormattingMixin) uses, and the
 * handle resolves the live workbook on every call, as the app does.
 */
import { describe, expect, it, vi } from 'vitest';
import {
    CellValueType,
    IConfigService,
    ICommandService,
    IResourceLoaderService,
    IUniverInstanceService,
    Injector,
    LocaleType,
    Univer,
    UniverInstanceType,
    type IWorkbookData,
} from '@univerjs/core';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import sheetsEnUS from '@univerjs/sheets/locale/en-US';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import {
    ResetBackgroundColorCommand,
    ResetTextColorCommand,
    SetBackgroundColorCommand,
    SetRangeValuesCommand,
} from '@univerjs/sheets';
import { SetRangeTextColorCommand } from '@univerjs/sheets-ui';
import { IMenuManagerService, MenuItemType, MenuManagerService } from '@univerjs/ui';
import type { FUniver } from '@univerjs/presets';
import type { FWorkbook } from '@univerjs/preset-sheets-core';
import { OpenConditionalFormattingOperator } from '@univerjs/sheets-conditional-formatting-ui';
import cfEnUS from '@univerjs/sheets-conditional-formatting/locale/en-US';
import {
    AddCfCommand,
    CFNumberOperator,
    CFRuleType,
    CFSubRuleType,
    CFTextOperator,
    CFTimePeriodOperator,
    CFValueType,
    ConditionalFormattingRuleModel,
    ConditionalFormattingStyleComposer,
    ConditionalFormattingViewModel,
    DeleteCfCommand,
    IIconSetType,
    SetCfCommand,
    UniverSheetsConditionalFormattingPlugin,
    type IConditionFormattingRule,
    type IConditionalFormattingRuleConfig,
    type IHighlightCell,
} from '@univerjs/sheets-conditional-formatting';
import { buildBlankWorkbookSnapshot } from '../../src/blank-workbook';
import { parseCellAddress } from '../../src/solver/model';
import { CONFIG } from '../../src/config';
import {
    conditionalFormattingOperator,
    createConditionalFormattingDebug,
    openConditionalFormattingPanel,
    registerConditionalFormattingColorEntries,
    OPEN_CF_PANEL_COMMAND_ID,
} from '../../src/conditional-formatting';
import type { ConditionalFormattingDebug } from '../../src/conditional-formatting';
import { snapshotToXlsxWorkbook } from '../../src/exporter';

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

function dateRule(
    operator: CFTimePeriodOperator,
    ranges = [COLUMN_A],
): IConditionFormattingRule {
    return {
        cfId: '',
        stopIfTrue: false,
        ranges,
        rule: {
            type: CFRuleType.highlightCell,
            subType: CFSubRuleType.timePeriod,
            operator,
            style: fill(RED),
        },
    };
}

function averageRule(
    operator: Exclude<CFNumberOperator, CFNumberOperator.between | CFNumberOperator.notBetween>,
): IConditionFormattingRule {
    return {
        cfId: '',
        stopIfTrue: false,
        ranges: [COLUMN_A],
        rule: {
            type: CFRuleType.highlightCell,
            subType: CFSubRuleType.average,
            operator,
            style: fill(RED),
        },
    };
}

function rankRule(
    value: number,
    isBottom = false,
    isPercent = false,
): IConditionFormattingRule {
    return {
        cfId: '',
        stopIfTrue: false,
        ranges: [COLUMN_A],
        rule: {
            type: CFRuleType.highlightCell,
            subType: CFSubRuleType.rank,
            value,
            isBottom,
            isPercent,
            style: fill(RED),
        },
    };
}

function duplicateRule(subType: CFSubRuleType): IConditionFormattingRule {
    return {
        cfId: '',
        stopIfTrue: false,
        ranges: [COLUMN_A],
        rule: {
            type: CFRuleType.highlightCell,
            subType,
            style: fill(RED),
        } as IConditionalFormattingRuleConfig,
    };
}

function formulaRule(value: string, ranges = [COLUMN_A]): IConditionFormattingRule {
    return {
        cfId: '',
        stopIfTrue: false,
        ranges,
        rule: {
            type: CFRuleType.highlightCell,
            subType: CFSubRuleType.formula,
            // The formula lives in `value`, not a `formula` field
            // (the facade's whenFormulaSatisfied sets rule.value).
            value,
            style: fill(RED),
        },
    };
}

/**
 * Excel serial for local midnight today (Excel epoch 1899-12-30).
 *
 * WHY Date.UTC of the LOCAL year/month/day: the serial counts whole days
 * since the epoch, so it is built from calendar fields in UTC — no local
 * timezone offset ever enters the subtraction, which keeps the value
 * identical whatever the machine's timezone or DST state is. (A
 * local-midnight timestamp would carry the offset in with it.)
 */
function todaySerial(): number {
    const now = new Date();
    const localMidnightUtc = Date.UTC(now.getFullYear(), now.getMonth(), now.getDate());
    return Math.floor((localMidnightUtc - Date.UTC(1899, 11, 30)) / 86400000);
}

/**
 * Whole-day offsets (relative to today) that pin one time-period
 * operator: two cells inside the period and two just outside it. The
 * offsets are computed from the real calendar, not hard-coded, so the
 * test means the same thing whatever weekday or month it runs on — the
 * week starts on Sunday (dayjs startOf('week') in the 1.5.2 sources),
 * and the month edges come from Date arithmetic.
 */
function timePeriodProbes(operator: CFTimePeriodOperator): {
    offsets: number[];
    expected: boolean[];
} {
    const now = new Date();
    const day = now.getDay(); // 0 = Sunday
    const weekStart = -day; // Sunday of this week
    const weekEnd = 6 - day; // Saturday of this week
    const monthStart = -(now.getDate() - 1); // 1st of this month
    const daysInMonth = new Date(now.getFullYear(), now.getMonth() + 1, 0).getDate();
    const monthEnd = daysInMonth - now.getDate(); // last day of this month
    const localMidnight = Date.UTC(now.getFullYear(), now.getMonth(), now.getDate());
    const offsetOf = (date: Date): number =>
        Math.round(
            (Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()) - localMidnight) /
                86400000,
        );
    const firstLastMonth = new Date(now.getFullYear(), now.getMonth() - 1, 1);
    const lastLastMonth = new Date(now.getFullYear(), now.getMonth(), 0);
    const firstNextMonth = new Date(now.getFullYear(), now.getMonth() + 1, 1);
    const lastNextMonth = new Date(now.getFullYear(), now.getMonth() + 2, 0);
    switch (operator) {
        case CFTimePeriodOperator.yesterday:
            return { offsets: [-2, -1, 0], expected: [false, true, false] };
        case CFTimePeriodOperator.tomorrow:
            return { offsets: [0, 1, 2], expected: [false, true, false] };
        case CFTimePeriodOperator.last7Days:
            return { offsets: [-7, -6, 0, 1], expected: [false, true, true, false] };
        case CFTimePeriodOperator.thisWeek:
            return {
                offsets: [weekStart - 1, weekStart, weekEnd, weekEnd + 1],
                expected: [false, true, true, false],
            };
        case CFTimePeriodOperator.lastWeek:
            return {
                offsets: [weekStart - 8, weekStart - 7, weekEnd - 7, weekStart],
                expected: [false, true, true, false],
            };
        case CFTimePeriodOperator.nextWeek:
            return {
                offsets: [weekEnd, weekStart + 7, weekEnd + 7, weekEnd + 8],
                expected: [false, true, true, false],
            };
        case CFTimePeriodOperator.thisMonth:
            return {
                offsets: [monthStart - 1, monthStart, monthEnd, monthEnd + 1],
                expected: [false, true, true, false],
            };
        case CFTimePeriodOperator.lastMonth:
            return {
                offsets: [
                    offsetOf(firstLastMonth) - 1,
                    offsetOf(firstLastMonth),
                    offsetOf(lastLastMonth),
                    monthStart,
                ],
                expected: [false, true, true, false],
            };
        case CFTimePeriodOperator.nextMonth:
            return {
                offsets: [
                    monthEnd,
                    offsetOf(firstNextMonth),
                    offsetOf(lastNextMonth),
                    offsetOf(lastNextMonth) + 1,
                ],
                expected: [false, true, true, false],
            };
        default:
            throw new Error(`no probes for time-period operator ${operator}`);
    }
}

/** A blank snapshot with a second sheet (Sheet2, A1 = 10). */
function twoSheetSnapshot(): IWorkbookData {
    const snapshot = buildBlankWorkbookSnapshot();
    const firstId = Object.keys(snapshot.sheets)[0];
    snapshot.sheets['sheet-2'] = {
        id: 'sheet-2',
        name: 'Sheet2',
        cellData: { 0: { 0: { v: 10, t: CellValueType.NUMBER } } },
        rowCount: 100,
        columnCount: 26,
    };
    snapshot.sheetOrder = [firstId, 'sheet-2'];
    return snapshot;
}

/** A Univer with the Sheets + formula + CF plugins, but no workbook yet. */
function bareUniver(): { univer: Univer; injector: Injector } {
    const univer = new Univer({
        locale: LocaleType.EN_US,
        locales: { [LocaleType.EN_US]: { ...sheetsEnUS, ...cfEnUS } },
    });
    univer.registerPlugin(UniverSheetsPlugin);
    univer.registerPlugin(UniverFormulaEnginePlugin);
    univer.registerPlugin(UniverSheetsConditionalFormattingPlugin);
    return { univer, injector: univer.__getInjector() };
}

type WorkbookHandle = {
    getUnitId(): string;
    getActiveSheet(): { getSheetId(): string };
    getSheets(): Array<{ getSheetId(): string }>;
    setActiveSheet(sheet: { getSheetId(): string }): void;
    getConfig(): IWorkbookData;
};

/** A headless Univer with Sheets + formula engine + CF core, one workbook. */
class CfHarness {
    private readonly univer: Univer;
    private workbook: WorkbookHandle;
    private unitId: string;
    private subUnitId: string;

    constructor(options: { values?: Record<string, string | number>; snapshot?: IWorkbookData } = {}) {
        // Load the Sheets + CF locales, as the app does: without them the
        // Sheets command permission check throws "Locale not initialized".
        const { univer } = bareUniver();
        this.univer = univer;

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
        this.workbook = this.univer.createUnit(
            UniverInstanceType.UNIVER_SHEET,
            snapshot,
        ) as unknown as WorkbookHandle;
        this.unitId = this.workbook.getUnitId();
        this.subUnitId = this.workbook.getActiveSheet().getSheetId();
    }

    get injector(): Injector {
        return this.univer.__getInjector();
    }

    /** The id of the currently active sheet (changes after activateSheet). */
    get activeSubUnitId(): string {
        return this.workbook.getActiveSheet().getSheetId();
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

    async addRuleTo(subUnitId: string, rule: IConditionFormattingRule): Promise<boolean> {
        return this.injector
            .get(ICommandService)
            .executeCommand(AddCfCommand.id, {
                unitId: this.unitId,
                subUnitId,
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

    listRules(subUnitId = this.activeSubUnitId): IConditionFormattingRule[] {
        return (
            this.injector
                .get(ConditionalFormattingRuleModel)
                .getSubunitRules(this.unitId, subUnitId) ?? []
        );
    }

    /** The engine's verdicts for one cell: only the matching entries. */
    matched(
        row: number,
        col: number,
        subUnitId = this.activeSubUnitId,
    ): { cfId: string; result: unknown }[] {
        return this.allEntries(row, col, subUnitId).filter((entry) => entry.matched);
    }

    /** All verdict entries for one cell, matching or not. */
    allEntries(
        row: number,
        col: number,
        subUnitId = this.activeSubUnitId,
    ): Array<{ cfId: string; matched: boolean; result: unknown; priority: number }> {
        return (
            this.injector
                .get(ConditionalFormattingViewModel)
                .getCellCfs(this.unitId, subUnitId, row, col) ?? []
        );
    }

    /**
     * Poll until the cell has exactly `expectedCount` matching rules (or
     * the deadline passes — the following expect then reports the failure).
     * Rule evaluation is partly asynchronous: a fresh verdict may take a
     * tick for the formula engine and the view-model cache to settle.
     */
    async waitForMatch(
        row: number,
        col: number,
        expectedCount: number,
        timeoutMs = 2000,
        subUnitId = this.activeSubUnitId,
    ): Promise<void> {
        const deadline = Date.now() + timeoutMs;
        while (Date.now() < deadline) {
            if (this.matched(row, col, subUnitId).length === expectedCount) return;
            await new Promise((resolve) => setTimeout(resolve, 10));
        }
    }

    /**
     * Poll until the view model has verdict entries for the cell at all.
     * Unlike waitForMatch(..., 0) — which passes immediately when nothing
     * has been evaluated yet — this proves the rule's calculate unit
     * produced verdicts, so a following "0 matches" assertion is a real
     * verdict and not a vacuous pass. Only meaningful for cells inside
     * the rule's range (outside it, entries never appear).
     */
    async waitForEvaluated(
        row: number,
        col: number,
        timeoutMs = 2000,
        subUnitId = this.activeSubUnitId,
    ): Promise<void> {
        const deadline = Date.now() + timeoutMs;
        while (Date.now() < deadline) {
            if (this.allEntries(row, col, subUnitId).length > 0) return;
            await new Promise((resolve) => setTimeout(resolve, 10));
        }
    }

    /** waitForMatch + the assertion, for one line per verdict. */
    async expectMatch(
        row: number,
        col: number,
        expectedCount: number,
        subUnitId?: string,
    ): Promise<void> {
        await this.waitForMatch(row, col, expectedCount, 2000, subUnitId);
        expect(this.matched(row, col, subUnitId)).toHaveLength(expectedCount);
    }

    /** The composed style for one cell (null when no rule matches). */
    composedStyle(
        row: number,
        col: number,
        subUnitId = this.activeSubUnitId,
    ): IHighlightCell['style'] | null {
        // The composer is an injectable service: it fetches the cell verdicts
        // itself and merges them, honouring stopIfTrue. Its result wraps the
        // merged style in a `{ style }` object.
        return (
            this.injector
                .get(ConditionalFormattingStyleComposer)
                .composeStyle(this.unitId, subUnitId, row, col)?.style ?? null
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

    /**
     * Replace the workbook in this same Univer instance (dispose the old
     * unit, create a new one from the snapshot) — the headless analogue
     * of the app's Reset/Open, which swaps the workbook without a reload.
     */
    async replaceWithSnapshot(snapshot: IWorkbookData): Promise<void> {
        this.injector.get(IUniverInstanceService).disposeUnit(this.unitId);
        this.workbook = this.univer.createUnit(
            UniverInstanceType.UNIVER_SHEET,
            snapshot,
        ) as unknown as WorkbookHandle;
        this.unitId = this.workbook.getUnitId();
        this.subUnitId = this.workbook.getActiveSheet().getSheetId();
    }

    /** Make another sheet of this workbook the active one. */
    activateSheet(sheetId: string): void {
        const sheet = this.workbook.getSheets().find((s) => s.getSheetId() === sheetId);
        if (!sheet) throw new Error(`no sheet ${sheetId}`);
        this.workbook.setActiveSheet(sheet);
    }

    /**
     * A facade-shaped stand-in for the app's FWorkbook, for the debug
     * handle: its sheet methods call the same commands with the same
     * params the facade mixin (FWorksheetConditionalFormattingMixin)
     * uses, and it resolves the live workbook on every call — so the
     * handle under test sees workbook replacements and sheet switches
     * exactly as the app's handle does.
     */
    fakeWorkbook(): FWorkbook {
        const harness = this;
        const sheet = {
            getSheetId: () => harness.activeSubUnitId,
            getConditionalFormattingRules: () => harness.listRules(),
            addConditionalFormattingRule(rule: IConditionFormattingRule): void {
                harness.injector.get(ICommandService).syncExecuteCommand(AddCfCommand.id, {
                    unitId: harness.unitId,
                    subUnitId: harness.activeSubUnitId,
                    rule,
                });
            },
            setConditionalFormattingRule(cfId: string, rule: IConditionFormattingRule): void {
                harness.injector.get(ICommandService).syncExecuteCommand(SetCfCommand.id, {
                    unitId: harness.unitId,
                    subUnitId: harness.activeSubUnitId,
                    cfId,
                    rule,
                });
            },
            deleteConditionalFormattingRule(cfId: string): void {
                harness.injector.get(ICommandService).syncExecuteCommand(DeleteCfCommand.id, {
                    unitId: harness.unitId,
                    subUnitId: harness.activeSubUnitId,
                    cfId,
                });
            },
        };
        return {
            getId: () => harness.unitId,
            getActiveSheet: () => sheet,
        } as unknown as FWorkbook;
    }

    /** The module's debug handle, wired to this harness's live workbook. */
    debugHandle(): ConditionalFormattingDebug {
        return createConditionalFormattingDebug(this.univer, () => this.fakeWorkbook());
    }

    /** A debug handle whose workbook lookup is replaced (for guard tests). */
    debugHandleWith(getWorkbook: () => FWorkbook | null): ConditionalFormattingDebug {
        return createConditionalFormattingDebug(this.univer, getWorkbook);
    }
}

/**
 * A headless stand-in for the app's Univer for the register tests: the
 * REAL MenuManagerService and the REAL command service, with only the
 * injector dispatch faked — the module's only seam into Univer is
 * __getInjector(), so nothing about the code under test is stubbed.
 * The sheets-ui Reset rows are seeded the way sheets-ui registers them
 * (order 0 under each color-popup key), via appendRootMenu, because the
 * UI plugin itself needs a DOM and cannot run headlessly.
 */
function menuTestBed(injector: Injector): { menu: MenuManagerService; univer: Univer } {
    const menu = new MenuManagerService(injector, injector.get(IConfigService));
    const univer = {
        __getInjector: () => ({
            get: (token: unknown) => {
                if (token === ICommandService) return injector.get(ICommandService);
                if (token === IMenuManagerService) return menu;
                throw new Error('menuTestBed: unexpected token');
            },
        }),
    } as unknown as Univer;
    return { menu, univer };
}

/** Seed the Reset row (order 0) under both color-popup keys, as sheets-ui does. */
function seedResetRows(menu: MenuManagerService): void {
    const seed = (key: string, resetId: string): void => {
        menu.appendRootMenu({
            [key]: {
                [resetId]: {
                    order: 0,
                    menuItemFactory: () => ({
                        id: resetId,
                        title: 'Reset',
                        type: MenuItemType.BUTTON,
                    }),
                },
            },
        });
    };
    seed(SetBackgroundColorCommand.id, ResetBackgroundColorCommand.id);
    seed(SetRangeTextColorCommand.id, ResetTextColorCommand.id);
}

/** The (key, order) pairs of a popup's menu rows, in display order. */
function menuRows(menu: MenuManagerService, key: string): Array<{ key: string; order: number }> {
    return menu
        .getMenuByPositionKey(key)
        .map((schema) => ({ key: schema.key, order: schema.order }));
}

/** The two rules the persistence tests seed: a stopIfTrue number rule on A1:A5 and a custom-formula rule on B1 only. */
async function seedPersistenceRules(harness: CfHarness): Promise<void> {
    const stopRule = numberRule(CFNumberOperator.greaterThan, 5);
    stopRule.stopIfTrue = true;
    await harness.addRule(stopRule);
    await harness.addRule(
        formulaRule('=B1>5', [{ startRow: 0, endRow: 0, startColumn: 1, endColumn: 1 }]),
    );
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

describe('openConditionalFormattingPanel', () => {
    it('opens the rules panel (view-rule value 2) and returns the result', async () => {
        const executeCommand = vi.fn(async () => true);
        const api = { executeCommand } as unknown as FUniver;
        await expect(openConditionalFormattingPanel(api)).resolves.toBe(true);
        // The magic 2 is CF_MENU_OPERATION.viewRule: 1 would create a
        // fresh rule, 3-8 would open the editor prefilled for one rule
        // type, 9/10 would clear rules. Only 2 opens the Manage view.
        expect(executeCommand).toHaveBeenCalledWith(OpenConditionalFormattingOperator.id, {
            value: 2,
        });
        expect(OpenConditionalFormattingOperator.id).toBe(
            'sheet.operation.open.conditional.formatting.panel',
        );
    });

    it('passes a failed open through as false', async () => {
        const api = { executeCommand: vi.fn(async () => false) } as unknown as FUniver;
        await expect(openConditionalFormattingPanel(api)).resolves.toBe(false);
    });
});

describe('registerConditionalFormattingColorEntries', () => {
    it('places the row immediately after Reset in both color popups', async () => {
        const harness = new CfHarness();
        try {
            const { menu, univer } = menuTestBed(harness.injector);
            seedResetRows(menu);
            await expect(
                registerConditionalFormattingColorEntries(univer, () => {}),
            ).resolves.toBe(true);
            for (const key of [SetBackgroundColorCommand.id, SetRangeTextColorCommand.id]) {
                const rows = menuRows(menu, key);
                // Reset (order 0) first, the CF row (order 1) right after
                // it — the relative order is the requirement, not the
                // absolute numbers, but both are pinned here.
                expect(rows).toHaveLength(2);
                expect(rows[0]).toEqual({
                    key:
                        key === SetBackgroundColorCommand.id
                            ? ResetBackgroundColorCommand.id
                            : ResetTextColorCommand.id,
                    order: 0,
                });
                expect(rows[1]).toEqual({ key: OPEN_CF_PANEL_COMMAND_ID, order: 1 });
            }
            // The merged row really is the panel command, with its title.
            const fillRows = menu.getMenuByPositionKey(SetBackgroundColorCommand.id);
            expect(fillRows[1].item?.id).toBe(OPEN_CF_PANEL_COMMAND_ID);
            expect(fillRows[1].item?.commandId).toBe(OPEN_CF_PANEL_COMMAND_ID);
            expect(fillRows[1].item?.title).toBe('Conditional formatting…');
        } finally {
            harness.dispose();
        }
    });

    it('the registered command returns true and invokes the openPanel callback', async () => {
        const harness = new CfHarness();
        try {
            const { menu, univer } = menuTestBed(harness.injector);
            seedResetRows(menu);
            let calls = 0;
            await registerConditionalFormattingColorEntries(univer, () => {
                calls++;
            });
            const executed = await harness.injector
                .get(ICommandService)
                .executeCommand(OPEN_CF_PANEL_COMMAND_ID);
            expect(executed).toBe(true);
            expect(calls).toBe(1);
        } finally {
            harness.dispose();
        }
    });

    it('waits for a key that appears mid-poll instead of failing at once', async () => {
        const harness = new CfHarness();
        try {
            const { menu, univer } = menuTestBed(harness.injector);
            // Only the fill-color key exists at call time; the font-color
            // key (whose onReady runs later in the app) appears ~120ms in.
            menu.appendRootMenu({
                [SetBackgroundColorCommand.id]: {
                    [ResetBackgroundColorCommand.id]: {
                        order: 0,
                        menuItemFactory: () => ({
                            id: ResetBackgroundColorCommand.id,
                            title: 'Reset',
                            type: MenuItemType.BUTTON,
                        }),
                    },
                },
            });
            setTimeout(() => seedResetRows(menu), 120);
            const started = Date.now();
            await expect(
                registerConditionalFormattingColorEntries(univer, () => {}),
            ).resolves.toBe(true);
            // It waited for the late key (past one 50ms poll) but returned
            // well inside the 5s bound.
            expect(Date.now() - started).toBeGreaterThan(50);
            expect(Date.now() - started).toBeLessThan(5000);
        } finally {
            harness.dispose();
        }
    });

    it('before the first workbook: keys absent, returns false (no hang) and logs', async () => {
        // No workbook is created at all here — the sheets-ui toolbar menu
        // only exists after the first workbook's onReady, so both keys
        // are missing, exactly as in the app before createWorkbook.
        const { univer, injector } = bareUniver();
        try {
            const { univer: fakeUniver } = menuTestBed(injector);
            const error = vi.spyOn(console, 'error').mockImplementation(() => {});
            vi.useFakeTimers();
            try {
                const pending = registerConditionalFormattingColorEntries(fakeUniver, () => {});
                await vi.advanceTimersByTimeAsync(6000);
                // False, not a throw: the failure surface is the return
                // value plus this one console.error (see the module).
                await expect(pending).resolves.toBe(false);
                expect(error).toHaveBeenCalledTimes(1);
                expect(error).toHaveBeenCalledWith(
                    'Conditional formatting entry did not land in the color popups.',
                );
            } finally {
                vi.useRealTimers();
                error.mockRestore();
            }
        } finally {
            univer.dispose();
        }
    });

    it('returns false when only one popup key ever appears', async () => {
        const harness = new CfHarness();
        try {
            const { menu, univer } = menuTestBed(harness.injector);
            menu.appendRootMenu({
                [SetBackgroundColorCommand.id]: {
                    [ResetBackgroundColorCommand.id]: {
                        order: 0,
                        menuItemFactory: () => ({
                            id: ResetBackgroundColorCommand.id,
                            title: 'Reset',
                            type: MenuItemType.BUTTON,
                        }),
                    },
                },
            });
            const error = vi.spyOn(console, 'error').mockImplementation(() => {});
            vi.useFakeTimers();
            try {
                const pending = registerConditionalFormattingColorEntries(univer, () => {});
                await vi.advanceTimersByTimeAsync(6000);
                await expect(pending).resolves.toBe(false);
                expect(error).toHaveBeenCalledTimes(1);
            } finally {
                vi.useRealTimers();
                error.mockRestore();
            }
        } finally {
            harness.dispose();
        }
    });

    it('a second registration throws (duplicate command id) and does not duplicate the row', async () => {
        const harness = new CfHarness();
        try {
            const { menu, univer } = menuTestBed(harness.injector);
            seedResetRows(menu);
            await registerConditionalFormattingColorEntries(univer, () => {});
            // The command registry throws on a duplicate id — registration
            // is once-per-Univer by construction, and the throw happens
            // before any second merge, so the row cannot be duplicated.
            await expect(
                registerConditionalFormattingColorEntries(univer, () => {}),
            ).rejects.toThrow(
                `[CommandRegistry]: command "${OPEN_CF_PANEL_COMMAND_ID}" has been registered before.`,
            );
            expect(menuRows(menu, SetBackgroundColorCommand.id)).toEqual([
                { key: ResetBackgroundColorCommand.id, order: 0 },
                { key: OPEN_CF_PANEL_COMMAND_ID, order: 1 },
            ]);
        } finally {
            harness.dispose();
        }
    });

    it('menu entries survive a workbook replacement (Reset/Open)', async () => {
        const harness = new CfHarness();
        try {
            const { menu, univer } = menuTestBed(harness.injector);
            seedResetRows(menu);
            await registerConditionalFormattingColorEntries(univer, () => {});
            // The menu lives on the Univer injector, not on the workbook,
            // so swapping the unit (as Reset/Open do) must not drop it.
            // A page reload would re-run registration from scratch, so
            // the harness does not cover this — this in-session swap does.
            await harness.replaceWithSnapshot(buildBlankWorkbookSnapshot());
            expect(menuRows(menu, SetBackgroundColorCommand.id)).toEqual([
                { key: ResetBackgroundColorCommand.id, order: 0 },
                { key: OPEN_CF_PANEL_COMMAND_ID, order: 1 },
            ]);
            expect(menuRows(menu, SetRangeTextColorCommand.id)).toEqual([
                { key: ResetTextColorCommand.id, order: 0 },
                { key: OPEN_CF_PANEL_COMMAND_ID, order: 1 },
            ]);
        } finally {
            harness.dispose();
        }
    });
});

describe('createConditionalFormattingDebug', () => {
    it('addCfRule returns the engine-assigned id (not the passed empty id)', async () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            const debug = harness.debugHandle();
            const rule = numberRule(CFNumberOperator.greaterThan, 5);
            const returned = debug.addCfRule(rule);
            // Regression test for a real bug: the old code returned
            // rule.cfId, i.e. '', while the stored rule carried a generated
            // id — the engine copies the rule (cfId: rule.cfId || generated)
            // and never mutates the caller's object.
            expect(returned).not.toBe('');
            expect(returned).toBe(harness.listRules()[0].cfId);
            expect(rule.cfId).toBe('');
            await harness.expectMatch(0, 0, 1);
        } finally {
            harness.dispose();
        }
    });

    it('addCfRule keeps an explicit id', () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            const debug = harness.debugHandle();
            const rule = numberRule(CFNumberOperator.greaterThan, 5);
            rule.cfId = 'my-rule';
            expect(debug.addCfRule(rule)).toBe('my-rule');
            expect(harness.listRules()).toHaveLength(1);
            expect(harness.listRules()[0].cfId).toBe('my-rule');
        } finally {
            harness.dispose();
        }
    });

    it('listCfRules starts empty; getCellCf distinguishes [] from null', async () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            const debug = harness.debugHandle();
            expect(debug.listCfRules()).toEqual([]);
            // [] = evaluated, no rule applies (no rules exist at all yet).
            expect(debug.getCellCf('A1')).toEqual([]);
            expect(debug.getCellCf('Z9')).toEqual([]);
            // null = cannot evaluate: a bad address.
            expect(debug.getCellCf('not-a-cell')).toBeNull();
            expect(debug.getCellCf('')).toBeNull();
        } finally {
            harness.dispose();
        }
    });

    it('getCellCf returns null with no Univer, workbook, or active sheet', () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            const noUniver = createConditionalFormattingDebug(null, () => harness.fakeWorkbook());
            expect(noUniver.getCellCf('A1')).toBeNull();
            const noWorkbook = harness.debugHandleWith(() => null);
            expect(noWorkbook.listCfRules()).toEqual([]);
            expect(noWorkbook.getCellCf('A1')).toBeNull();
            const noSheet = harness.debugHandleWith(
                () => ({ getActiveSheet: () => null }) as unknown as FWorkbook,
            );
            expect(noSheet.listCfRules()).toEqual([]);
            expect(noSheet.getCellCf('A1')).toBeNull();
        } finally {
            harness.dispose();
        }
    });

    it('null-sheet helpers are silent no-ops', () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            // The workbook exists but has no active sheet: list is empty,
            // getCellCf cannot evaluate, and add/set/delete do nothing
            // instead of throwing. (The Univer is null here too, but the
            // null-sheet guards fire before any injector access.)
            const debug = createConditionalFormattingDebug(
                null,
                () => ({ getActiveSheet: () => null }) as unknown as FWorkbook,
            );
            expect(debug.listCfRules()).toEqual([]);
            expect(debug.getCellCf('A1')).toBeNull();
            expect(debug.addCfRule(numberRule(CFNumberOperator.greaterThan, 5))).toBe('');
            expect(() => {
                debug.setCfRule('x', numberRule(CFNumberOperator.greaterThan, 5));
                debug.deleteCfRule('x');
            }).not.toThrow();
        } finally {
            harness.dispose();
        }
    });

    it('getCellCf reports matched entries with priority, in list order', async () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            const debug = harness.debugHandle();
            debug.addCfRule(numberRule(CFNumberOperator.greaterThan, 5, RED));
            debug.addCfRule(numberRule(CFNumberOperator.greaterThan, 8, GREEN));
            await harness.expectMatch(0, 0, 2);
            const found = debug.getCellCf('A1');
            expect(found).toHaveLength(2);
            // Priorities follow the list (newest first): the green rule
            // was added last, so it is first with priority 0.
            expect(found?.map((entry) => entry.cfId)).toEqual(
                harness.listRules().map((rule) => rule.cfId),
            );
            expect(found?.map((entry) => entry.priority)).toEqual([0, 1]);
            expect(found?.[0].matched).toBe(true);
            expect(found?.[0].result).toEqual({ bg: { rgb: GREEN } });
            // A cell outside the rule's range has no verdict entries at
            // all ([]). A2 IS in the range (COLUMN_A covers rows 1-5), so
            // it returns one unmatched entry instead.
            expect(debug.getCellCf('B1')).toEqual([]);
            expect(debug.getCellCf('A2')).toHaveLength(2);
            expect(debug.getCellCf('A2')?.every((entry) => !entry.matched)).toBe(true);
        } finally {
            harness.dispose();
        }
    });

    it('unknown-id set/delete are silent no-ops', () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            const debug = harness.debugHandle();
            debug.addCfRule(numberRule(CFNumberOperator.greaterThan, 5));
            expect(() => {
                debug.deleteCfRule('no-such-id');
                debug.setCfRule('no-such-id', numberRule(CFNumberOperator.greaterThan, 99));
            }).not.toThrow();
            expect(harness.listRules()).toHaveLength(1);
        } finally {
            harness.dispose();
        }
    });

    it('set/delete through the handle edit and remove the rule', async () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            const debug = harness.debugHandle();
            const cfId = debug.addCfRule(numberRule(CFNumberOperator.greaterThan, 5));
            await harness.expectMatch(0, 0, 1);
            const stored = debug.listCfRules()[0];
            debug.setCfRule(cfId, {
                ...stored,
                rule: { ...stored.rule, value: 15 } as IConditionalFormattingRuleConfig,
            });
            await harness.expectMatch(0, 0, 0);
            debug.deleteCfRule(cfId);
            expect(debug.listCfRules()).toEqual([]);
            // The view model's per-cell cache clears on a debounced
            // mark-dirty (~100ms in 1.5.2), so the deleted rule's verdict
            // can linger for a tick after the list is already empty.
            await new Promise((resolve) => setTimeout(resolve, 300));
            expect(debug.getCellCf('A1')).toEqual([]);
        } finally {
            harness.dispose();
        }
    });

    it('resolves the fresh workbook after a replacement (same handle)', async () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            const debug = harness.debugHandle();
            debug.addCfRule(numberRule(CFNumberOperator.greaterThan, 5));
            await harness.expectMatch(0, 0, 1);
            await harness.replaceWithSnapshot(buildBlankWorkbookSnapshot());
            // The old workbook is gone: the same handle sees the new,
            // rule-less workbook, and adds to it.
            expect(debug.listCfRules()).toEqual([]);
            expect(debug.getCellCf('A1')).toEqual([]);
            const cfId = debug.addCfRule(numberRule(CFNumberOperator.greaterThan, 5));
            expect(cfId).not.toBe('');
            expect(debug.listCfRules()).toHaveLength(1);
        } finally {
            harness.dispose();
        }
    });

    it('rules are per-sheet: sheet 2 rules do not leak onto sheet 1', async () => {
        const harness = new CfHarness({ values: { A1: 3 }, snapshot: twoSheetSnapshot() });
        try {
            const debug = harness.debugHandle();
            debug.addCfRule(numberRule(CFNumberOperator.greaterThan, 5, RED));
            await harness.waitForEvaluated(0, 0);
            // A1 = 3 does not match, but the rule covers it, so getCellCf
            // returns one unmatched entry — not [] ([] is for cells
            // outside every rule's range, e.g. B1).
            expect(debug.getCellCf('A1')).toHaveLength(1);
            expect(debug.getCellCf('A1')?.[0].matched).toBe(false);
            expect(debug.getCellCf('B1')).toEqual([]);
            harness.activateSheet('sheet-2');
            expect(debug.listCfRules()).toEqual([]);
            const greenId = debug.addCfRule(numberRule(CFNumberOperator.greaterThan, 5, GREEN));
            await harness.expectMatch(0, 0, 1);
            expect(debug.getCellCf('A1')?.[0].cfId).toBe(greenId);
            expect(debug.getCellCf('A1')?.[0].result).toEqual({ bg: { rgb: GREEN } });
            harness.activateSheet('sheet-1');
            expect(debug.listCfRules()).toHaveLength(1);
            expect(debug.listCfRules()[0].rule).toMatchObject({ subType: CFSubRuleType.number });
            expect(debug.getCellCf('A1')).toHaveLength(1);
            expect(debug.getCellCf('A1')?.[0].matched).toBe(false);
        } finally {
            harness.dispose();
        }
    });
});

describe('rule matching: dates', () => {
    it.each([
        CFTimePeriodOperator.yesterday,
        CFTimePeriodOperator.tomorrow,
        CFTimePeriodOperator.last7Days,
        CFTimePeriodOperator.thisWeek,
        CFTimePeriodOperator.lastWeek,
        CFTimePeriodOperator.nextWeek,
        CFTimePeriodOperator.thisMonth,
        CFTimePeriodOperator.lastMonth,
        CFTimePeriodOperator.nextMonth,
    ])('date %s matches its period and nothing outside it', async (operator) => {
        const serial = todaySerial();
        const { offsets, expected } = timePeriodProbes(operator);
        const values: Record<string, number> = {};
        offsets.forEach((offset, index) => {
            values[`A${index + 1}`] = serial + offset;
        });
        const harness = new CfHarness({ values });
        try {
            await harness.addRule(
                dateRule(operator, [
                    { startRow: 0, endRow: offsets.length - 1, startColumn: 0, endColumn: 0 },
                ]),
            );
            // Assert the in-period cells first: that settles the engine's
            // pre-computation, so the out-of-period zeros after it are
            // real verdicts, not "not evaluated yet".
            for (let i = 0; i < offsets.length; i++) {
                if (expected[i]) await harness.expectMatch(i, 0, 1);
            }
            for (let i = 0; i < offsets.length; i++) {
                if (!expected[i]) await harness.expectMatch(i, 0, 0);
            }
        } finally {
            harness.dispose();
        }
    });

    it('date today: fractional serials, text cells, and plain numbers', async () => {
        const serial = todaySerial();
        const harness = new CfHarness({
            values: {
                A1: serial + 0.999, // today, 23:59 — still today
                A2: serial - 0.001, // yesterday, 23:59 — not today
                A3: 'hello',
                A4: 5, // a number, but not a date serial anywhere near today
            },
        });
        try {
            await harness.addRule(
                dateRule(CFTimePeriodOperator.today, [
                    { startRow: 0, endRow: 3, startColumn: 0, endColumn: 0 },
                ]),
            );
            await harness.expectMatch(0, 0, 1);
            await harness.expectMatch(1, 0, 0);
            await harness.expectMatch(2, 0, 0);
            await harness.expectMatch(3, 0, 0);
        } finally {
            harness.dispose();
        }
    });
});

describe('rule matching: text', () => {
    it.each([
        [CFTextOperator.beginsWith, 'App', [true, false]],
        [CFTextOperator.beginsWith, 'app', [false, false]],
        [CFTextOperator.endsWith, 'PLE', [false, true]],
        [CFTextOperator.endsWith, 'ple', [true, false]],
        [CFTextOperator.equal, 'Apple', [true, false]],
        [CFTextOperator.equal, 'apple', [false, false]],
        [CFTextOperator.notEqual, 'Apple', [false, true]],
        [CFTextOperator.notEqual, 'apple', [true, true]],
    ])('text %s %s against "Apple" / "APPLE" is case-sensitive', async (operator, needle, expected) => {
        const harness = new CfHarness({ values: { A1: 'Apple', A2: 'APPLE' } });
        try {
            await harness.addRule(textRule(operator, needle));
            // Rows with no expected match still need a real verdict: wait
            // for the calculate unit to produce entries first, so a 0 is
            // not just "not evaluated yet".
            await harness.waitForEvaluated(0, 0);
            for (let i = 0; i < 2; i++) {
                await harness.expectMatch(i, 0, expected[i] ? 1 : 0);
            }
        } finally {
            harness.dispose();
        }
    });

    it('text operators coerce numbers to strings; empty needle matches everything', async () => {
        const harness = new CfHarness({ values: { A1: 42, A2: 'apple' } });
        try {
            await harness.addRule(textRule(CFTextOperator.containsText, '4'));
            await harness.expectMatch(0, 0, 1);
            await harness.expectMatch(1, 0, 0);
            const equalHarness = new CfHarness({ values: { A1: 42 } });
            try {
                await equalHarness.addRule(textRule(CFTextOperator.equal, '42'));
                await equalHarness.expectMatch(0, 0, 1);
            } finally {
                equalHarness.dispose();
            }
        } finally {
            harness.dispose();
        }
        const emptyHarness = new CfHarness({ values: { A1: 'apple' } });
        try {
            // '' is a substring of every string — including the '' that a
            // blank or numeric cell coerces to — so it matches everywhere.
            await emptyHarness.addRule(textRule(CFTextOperator.containsText, ''));
            await emptyHarness.expectMatch(0, 0, 1);
            await emptyHarness.expectMatch(1, 0, 1);
        } finally {
            emptyHarness.dispose();
        }
    });

    it('notContainsText matches a blank cell (blank contains nothing)', async () => {
        const harness = new CfHarness({ values: { A1: 'apple' } });
        try {
            await harness.addRule(textRule(CFTextOperator.notContainsText, 'zzz'));
            await harness.expectMatch(0, 0, 1);
            await harness.expectMatch(1, 0, 1);
        } finally {
            harness.dispose();
        }
    });
});

describe('rule matching: numbers against non-numbers', () => {
    it.each([
        [CFNumberOperator.greaterThan, [true, true, true, false]],
        [CFNumberOperator.greaterThanOrEqual, [true, true, true, false]],
        [CFNumberOperator.lessThan, [false, false, false, true]],
        [CFNumberOperator.lessThanOrEqual, [false, false, false, true]],
        [CFNumberOperator.equal, [false, false, false, false]],
        [CFNumberOperator.notEqual, [true, true, true, true]],
    ])(
        'number %s vs "hello" / "3" / 10 / blank',
        async (operator, expected) => {
            // The 1.5.2 calculate unit short-circuits non-number cells:
            // they count as greater/not-equal (and never as less/equal),
            // while a blank cell coerces to 0. Text that looks numeric
            // ('3') is still a string cell, so it follows the text path.
            const harness = new CfHarness({ values: { A1: 'hello', A2: '3', A3: 10 } });
            try {
                await harness.addRule(numberRule(operator, 5));
                await harness.waitForEvaluated(0, 0);
                for (let i = 0; i < 4; i++) {
                    await harness.expectMatch(i, 0, expected[i] ? 1 : 0);
                }
            } finally {
                harness.dispose();
            }
        },
    );

    it('between normalises reversed bounds; equal bounds match only that value', async () => {
        const harness = new CfHarness({ values: { A1: 5, A2: 3, A3: 7 } });
        try {
            // Reversed [7, 3] behaves like [3, 7] (min/max in the source).
            await harness.addRule(betweenRule(7, 3));
            await harness.expectMatch(0, 0, 1);
            await harness.expectMatch(1, 0, 1);
            await harness.expectMatch(2, 0, 1);
            const equalHarness = new CfHarness({ values: { A1: 5, A2: 3, A3: 7 } });
            try {
                await equalHarness.addRule(betweenRule(5, 5));
                await equalHarness.expectMatch(0, 0, 1);
                await equalHarness.expectMatch(1, 0, 0);
                await equalHarness.expectMatch(2, 0, 0);
            } finally {
                equalHarness.dispose();
            }
            const notBetweenHarness = new CfHarness({ values: { A1: 1, A2: 5, A3: 9 } });
            try {
                await notBetweenHarness.addRule(betweenRule(7, 3, true));
                await notBetweenHarness.expectMatch(0, 0, 1);
                await notBetweenHarness.expectMatch(1, 0, 0);
                await notBetweenHarness.expectMatch(2, 0, 1);
            } finally {
                notBetweenHarness.dispose();
            }
        } finally {
            harness.dispose();
        }
    });

    it('between/notBetween ignore text and blank cells', async () => {
        const harness = new CfHarness({ values: { A1: 'hello', A2: 10 } });
        try {
            await harness.addRule(betweenRule(3, 7));
            await harness.waitForEvaluated(0, 0);
            await harness.expectMatch(0, 0, 0);
            await harness.expectMatch(1, 0, 0);
            await harness.expectMatch(2, 0, 0);
        } finally {
            harness.dispose();
        }
    });
});

describe('rule matching: custom formulas', () => {
    it('relative references shift across the range; absolute ones do not', async () => {
        const harness = new CfHarness({ values: { A1: 10, A2: 3, B1: 10, B2: 1 } });
        try {
            // '=B1>5' anchored at A1 shifts to '=B2>5' at A2.
            await harness.addRule(formulaRule('=B1>5', [{ startRow: 0, endRow: 1, startColumn: 0, endColumn: 0 }]));
            await harness.expectMatch(0, 0, 1);
            await harness.expectMatch(1, 0, 0);
        } finally {
            harness.dispose();
        }
        const absoluteHarness = new CfHarness({ values: { A1: 10, A2: 3, B1: 10 } });
        try {
            await absoluteHarness.addRule(
                formulaRule('=$B$1>5', [{ startRow: 0, endRow: 1, startColumn: 0, endColumn: 0 }]),
            );
            await absoluteHarness.expectMatch(0, 0, 1);
            await absoluteHarness.expectMatch(1, 0, 1);
        } finally {
            absoluteHarness.dispose();
        }
    });

    it('a formula without the "=" prefix still evaluates', async () => {
        const harness = new CfHarness({ values: { A1: 10, A2: 3 } });
        try {
            await harness.addRule(formulaRule('A1>5'));
            await harness.expectMatch(0, 0, 1);
            await harness.expectMatch(1, 0, 0);
        } finally {
            harness.dispose();
        }
    });

    it.each([
        ['invalid syntax', '=A1>>'],
        ['text result', '="x"'],
        ['number result', '=A1'],
        ['empty formula', ''],
    ])('%s never matches', async (_name, formula) => {
        const harness = new CfHarness({ values: { A1: 10, A2: 3 } });
        try {
            await harness.addRule(formulaRule(formula));
            // No cell ever matches, so polling for a match cannot settle
            // anything: wait for verdict entries, then give the async
            // formula service a moment to finish and reject the formula.
            await harness.waitForEvaluated(0, 0);
            await new Promise((resolve) => setTimeout(resolve, 400));
            expect(harness.matched(0, 0)).toHaveLength(0);
            expect(harness.matched(1, 0)).toHaveLength(0);
        } finally {
            harness.dispose();
        }
    });
});

describe('rule matching: average and rank', () => {
    it.each([
        [CFNumberOperator.greaterThan, [false, false, true]],
        [CFNumberOperator.lessThan, [true, false, false]],
        [CFNumberOperator.equal, [false, true, false]],
    ])('average %s against 10 / 20 / 30 (mean 20)', async (operator, expected) => {
        const harness = new CfHarness({ values: { A1: 10, A2: 20, A3: 30 } });
        try {
            await harness.addRule(
                averageRule(
                    operator as Exclude<
                        CFNumberOperator,
                        CFNumberOperator.between | CFNumberOperator.notBetween
                    >,
                ),
            );
            for (let i = 0; i < 3; i++) {
                if (expected[i]) await harness.expectMatch(i, 0, 1);
            }
            for (let i = 0; i < 3; i++) {
                if (!expected[i]) await harness.expectMatch(i, 0, 0);
            }
        } finally {
            harness.dispose();
        }
    });

    it('average ignores text and blank cells in the mean; notEqual matches them', async () => {
        // Mean of the numbers (10, 30) is 20; the text cell is skipped.
        const harness = new CfHarness({ values: { A1: 10, A2: 'x', A3: 30 } });
        try {
            await harness.addRule(averageRule(CFNumberOperator.greaterThan));
            await harness.expectMatch(2, 0, 1);
            await harness.expectMatch(0, 0, 0);
            await harness.expectMatch(1, 0, 0);
            await harness.expectMatch(3, 0, 0);
        } finally {
            harness.dispose();
        }
        const notEqualHarness = new CfHarness({ values: { A1: 10, A2: 'x', A3: 30 } });
        try {
            // A non-number cell is "not equal" to the mean by definition.
            await notEqualHarness.addRule(averageRule(CFNumberOperator.notEqual));
            await notEqualHarness.expectMatch(0, 0, 1);
            await notEqualHarness.expectMatch(1, 0, 1);
            await notEqualHarness.expectMatch(2, 0, 1);
        } finally {
            notEqualHarness.dispose();
        }
    });

    it('average over a single cell never exceeds its own mean', async () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            await harness.addRule({
                ...averageRule(CFNumberOperator.greaterThan),
                ranges: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }],
            });
            await harness.waitForEvaluated(0, 0);
            expect(harness.matched(0, 0)).toHaveLength(0);
        } finally {
            harness.dispose();
        }
    });

    it.each([
        ['top 2 of 3', rankRule(2), { A1: 10, A2: 20, A3: 30 }, [false, true, true]],
        ['bottom 1 of 3', rankRule(1, true), { A1: 10, A2: 20, A3: 30 }, [true, false, false]],
        ['top 50% of 4', rankRule(50, false, true), { A1: 10, A2: 20, A3: 30, A4: 40 }, [false, false, true, true]],
        ['bottom 50% of 4', rankRule(50, true, true), { A1: 10, A2: 20, A3: 30, A4: 40 }, [true, true, false, false]],
        ['ties share the top rank', rankRule(1), { A1: 10, A2: 30, A3: 30 }, [false, true, true]],
        ['text and blanks are not ranked', rankRule(1), { A1: 10, A2: 'x', A3: 30 }, [false, false, true]],
    ])('rank %s', async (_name, rule, values, expected) => {
        const harness = new CfHarness({ values });
        try {
            await harness.addRule(rule);
            const rows = Object.keys(values).length;
            for (let i = 0; i < rows; i++) {
                if (expected[i]) await harness.expectMatch(i, 0, 1);
            }
            for (let i = 0; i < rows; i++) {
                if (!expected[i]) await harness.expectMatch(i, 0, 0);
            }
        } finally {
            harness.dispose();
        }
    });
});

describe('rule matching: duplicates and uniques', () => {
    it('duplicate detection is case-sensitive', async () => {
        const harness = new CfHarness({ values: { A1: 'x', A2: 'X', A3: 'x' } });
        try {
            await harness.addRule(duplicateRule(CFSubRuleType.duplicateValues));
            await harness.expectMatch(0, 0, 1);
            await harness.expectMatch(2, 0, 1);
            await harness.expectMatch(1, 0, 0);
        } finally {
            harness.dispose();
        }
    });

    it('unique matches only the value that appears once (and the first two match nothing)', async () => {
        const harness = new CfHarness({ values: { A1: 'x', A2: 'x', A3: 'y' } });
        try {
            await harness.addRule(duplicateRule(CFSubRuleType.uniqueValues));
            await harness.expectMatch(2, 0, 1);
            await harness.expectMatch(0, 0, 0);
            await harness.expectMatch(1, 0, 0);
        } finally {
            harness.dispose();
        }
    });

    it('blank cells are never duplicates (or uniques)', async () => {
        const harness = new CfHarness({ values: { A1: 'x', A3: 'x' } });
        try {
            await harness.addRule({
                ...duplicateRule(CFSubRuleType.duplicateValues),
                ranges: [{ startRow: 0, endRow: 3, startColumn: 0, endColumn: 0 }],
            });
            await harness.expectMatch(0, 0, 1);
            await harness.expectMatch(2, 0, 1);
            await harness.expectMatch(1, 0, 0);
            await harness.expectMatch(3, 0, 0);
        } finally {
            harness.dispose();
        }
    });
});

describe('color scale, data bars, and icon sets', () => {
    it('color scale interpolates the fill between min and max', async () => {
        const harness = new CfHarness({ values: { A1: 10, A2: 20, A3: 30 } });
        try {
            await harness.addRule({
                cfId: '',
                stopIfTrue: false,
                ranges: [{ startRow: 0, endRow: 2, startColumn: 0, endColumn: 0 }],
                rule: {
                    type: CFRuleType.colorScale,
                    config: [
                        { index: 0, color: '#ff0000', value: { type: CFValueType.min } },
                        { index: 1, color: '#00ff00', value: { type: CFValueType.max } },
                    ],
                },
            });
            await harness.waitForEvaluated(0, 0);
            const min = harness.allEntries(0, 0)[0];
            const mid = harness.allEntries(1, 0)[0];
            const max = harness.allEntries(2, 0)[0];
            expect(min.matched).toBe(true);
            expect(min.result).toBe('rgb(255,0,0)');
            expect(max.matched).toBe(true);
            expect(max.result).toBe('rgb(0,255,0)');
            expect(mid.matched).toBe(true);
            expect(typeof mid.result).toBe('string');
            expect(harness.composedStyle(0, 0)?.bg?.rgb).toBe('rgb(255,0,0)');
            expect(harness.composedStyle(2, 0)?.bg?.rgb).toBe('rgb(0,255,0)');
        } finally {
            harness.dispose();
        }
    });

    it('data bars report a fill fraction; the min cell has a zero-length bar', async () => {
        const harness = new CfHarness({ values: { A1: 10, A2: 20, A3: 30 } });
        try {
            await harness.addRule({
                cfId: '',
                stopIfTrue: false,
                ranges: [{ startRow: 0, endRow: 2, startColumn: 0, endColumn: 0 }],
                rule: {
                    type: CFRuleType.dataBar,
                    isShowValue: true,
                    config: {
                        min: { type: CFValueType.min },
                        max: { type: CFValueType.max },
                        isGradient: true,
                        positiveColor: '#638ec6',
                        nativeColor: '#ff0000',
                    },
                },
            });
            await harness.waitForEvaluated(2, 0);
            const mid = harness.allEntries(1, 0)[0];
            const max = harness.allEntries(2, 0)[0];
            expect(mid.matched).toBe(true);
            expect(mid.result).toMatchObject({ value: 50, color: '#638ec6', isGradient: true });
            expect(max.matched).toBe(true);
            expect(max.result).toMatchObject({ value: 100 });
            // The min cell's bar has zero length, so the engine reports
            // it as not matched (no result at all).
            expect(harness.allEntries(0, 0)[0].matched).toBe(false);
            expect(harness.allEntries(0, 0)[0].result).toBeUndefined();
            // The style composer only merges highlight-cell styles, so a
            // data bar (which renders through its own path) composes to
            // null — pinned, not assumed.
            expect(harness.composedStyle(2, 0)).toBeNull();
        } finally {
            harness.dispose();
        }
    });

    it('icon sets report the band icon per cell', async () => {
        const harness = new CfHarness({ values: { A1: 10, A2: 20, A3: 30 } });
        try {
            await harness.addRule({
                cfId: '',
                stopIfTrue: false,
                ranges: [{ startRow: 0, endRow: 2, startColumn: 0, endColumn: 0 }],
                rule: {
                    type: CFRuleType.iconSet,
                    isShowValue: true,
                    config: [
                        {
                            operator: CFNumberOperator.greaterThanOrEqual,
                            value: { type: CFValueType.percent, value: 67 },
                            iconType: IIconSetType.threeArrows,
                            iconId: 'arrow-up',
                        },
                        {
                            operator: CFNumberOperator.greaterThanOrEqual,
                            value: { type: CFValueType.percent, value: 33 },
                            iconType: IIconSetType.threeArrows,
                            iconId: 'arrow-right',
                        },
                    ],
                },
            });
            await harness.waitForEvaluated(0, 0);
            expect(harness.allEntries(0, 0)[0]).toMatchObject({
                matched: true,
                result: { iconId: 'arrow-right', iconType: '3Arrows', isShowValue: true },
            });
            expect(harness.allEntries(2, 0)[0]).toMatchObject({
                matched: true,
                result: { iconId: 'arrow-up', iconType: '3Arrows', isShowValue: true },
            });
            expect(harness.composedStyle(2, 0)).toBeNull();
        } finally {
            harness.dispose();
        }
    });

    it('a data-bar rule added through the debug handle gets a generated id', () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            const debug = harness.debugHandle();
            const returned = debug.addCfRule({
                cfId: '',
                stopIfTrue: false,
                ranges: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }],
                rule: {
                    type: CFRuleType.dataBar,
                    isShowValue: true,
                    config: {
                        min: { type: CFValueType.min },
                        max: { type: CFValueType.max },
                        isGradient: false,
                        positiveColor: '#638ec6',
                        nativeColor: '#ff0000',
                    },
                },
            });
            expect(returned).not.toBe('');
            expect(debug.listCfRules()).toHaveLength(1);
            expect(debug.listCfRules()[0].rule.type).toBe(CFRuleType.dataBar);
        } finally {
            harness.dispose();
        }
    });
});

describe('rule ranges and direct fills', () => {
    it('a rule with non-contiguous ranges applies to each range only', async () => {
        const harness = new CfHarness({ values: { A1: 10, B1: 10, C1: 10 } });
        try {
            await harness.addRule(
                numberRule(CFNumberOperator.greaterThan, 5, RED, [
                    { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
                    { startRow: 0, endRow: 0, startColumn: 2, endColumn: 2 },
                ]),
            );
            await harness.expectMatch(0, 0, 1);
            await harness.expectMatch(0, 2, 1);
            await harness.expectMatch(0, 1, 0);
        } finally {
            harness.dispose();
        }
    });

    it('a matching CF fill wins over a direct fill; the direct fill stays underneath', async () => {
        const snapshot = buildBlankWorkbookSnapshot();
        snapshot.styles = { 'style-1': { bg: { rgb: '#00ff00' } } };
        const sheet = Object.values(snapshot.sheets)[0];
        sheet.cellData = { 0: { 0: { v: 10, t: CellValueType.NUMBER, s: 'style-1' } } };
        const harness = new CfHarness({ snapshot });
        try {
            await harness.addRule(
                numberRule(CFNumberOperator.greaterThan, 5, RED, [
                    { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
                ]),
            );
            await harness.expectMatch(0, 0, 1);
            // The composer — what the sheet view consults — returns the
            // CF fill, not the direct one.
            expect(harness.composedStyle(0, 0)?.bg?.rgb).toBe(RED);
            // And the cell's own style record is untouched: removing the
            // rule brings the direct fill back.
            const saved = harness.saveSnapshot();
            const firstSheetId = Object.keys(saved.sheets)[0];
            const cell = saved.sheets[firstSheetId]?.cellData?.[0]?.[0] as
                | { s?: string }
                | undefined;
            expect(cell?.s).toBe('style-1');
            expect(saved.styles['style-1']).toMatchObject({ bg: { rgb: '#00ff00' } });
            const cfId = harness.listRules()[0].cfId;
            await harness.deleteRule(cfId);
            await harness.expectMatch(0, 0, 0);
            expect(harness.composedStyle(0, 0)).toBeNull();
        } finally {
            harness.dispose();
        }
    });
});

describe('styles', () => {
    it('bold, italic, underline, strikethrough, and font color apply on match', async () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            await harness.addRule({
                cfId: '',
                stopIfTrue: false,
                ranges: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }],
                rule: {
                    type: CFRuleType.highlightCell,
                    subType: CFSubRuleType.number,
                    operator: CFNumberOperator.greaterThan,
                    value: 5,
                    style: {
                        bg: { rgb: RED },
                        bl: 1,
                        it: 1,
                        ul: { s: 1 },
                        st: { s: 1 },
                        cl: { rgb: BLUE },
                    },
                },
            });
            await harness.expectMatch(0, 0, 1);
            expect(harness.composedStyle(0, 0)).toEqual({
                bg: { rgb: RED },
                bl: 1,
                it: 1,
                ul: { s: 1 },
                st: { s: 1 },
                cl: { rgb: BLUE },
            });
            // The font color is present in the verdict itself, not only
            // in the composed style.
            expect(harness.debugHandle().getCellCf('A1')?.[0].result).toMatchObject({
                cl: { rgb: BLUE },
            });
        } finally {
            harness.dispose();
        }
    });

    it('without stopIfTrue, fill from one rule merges with font color from another', async () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            await harness.addRule(numberRule(CFNumberOperator.greaterThan, 5, RED, [
                { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
            ]));
            await harness.addRule({
                cfId: '',
                stopIfTrue: false,
                ranges: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }],
                rule: {
                    type: CFRuleType.highlightCell,
                    subType: CFSubRuleType.number,
                    operator: CFNumberOperator.greaterThan,
                    value: 8,
                    style: { cl: { rgb: BLUE } },
                },
            });
            await harness.waitForMatch(0, 0, 2);
            expect(harness.composedStyle(0, 0)).toEqual({
                bg: { rgb: RED },
                cl: { rgb: BLUE },
            });
        } finally {
            harness.dispose();
        }
    });

    it('composeStyle is null only when no rule covers the cell', async () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            expect(harness.composedStyle(0, 0)).toBeNull();
            await harness.addRule(numberRule(CFNumberOperator.greaterThan, 15));
            await harness.waitForEvaluated(0, 0);
            // A rule covers A1 but does not match: the composer still
            // returns a result — an EMPTY style object, not null. (Its
            // merge step folds the unmatched rule's empty result in, so
            // { style: {} } comes back.) Null means "no verdict entries
            // at all", i.e. no rule covers the cell.
            expect(harness.composedStyle(0, 0)).toEqual({});
            expect(harness.composedStyle(0, 1)).toBeNull();
        } finally {
            harness.dispose();
        }
    });
});

describe('precedence and stopIfTrue', () => {
    it('stopIfTrue on the lower-priority rule does not suppress the upper one', async () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            // stopIfTrue stops rules BELOW its own priority, not above:
            // the lower (first-added) rule stops here, but the upper
            // (later-added) rule still applies on top of it.
            const lower = numberRule(CFNumberOperator.greaterThan, 5, RED, [
                { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
            ]);
            lower.stopIfTrue = true;
            await harness.addRule(lower);
            await harness.addRule(
                numberRule(CFNumberOperator.greaterThan, 8, GREEN, [
                    { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
                ]),
            );
            await harness.waitForMatch(0, 0, 2);
            expect(harness.composedStyle(0, 0)?.bg?.rgb).toBe(GREEN);
        } finally {
            harness.dispose();
        }
    });

    it('when the upper rule does not match, the lower rule applies', async () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            const lower = numberRule(CFNumberOperator.greaterThan, 5, RED, [
                { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
            ]);
            lower.stopIfTrue = true;
            await harness.addRule(lower);
            await harness.addRule(
                numberRule(CFNumberOperator.greaterThan, 15, GREEN, [
                    { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
                ]),
            );
            await harness.expectMatch(0, 0, 1);
            expect(harness.composedStyle(0, 0)?.bg?.rgb).toBe(RED);
        } finally {
            harness.dispose();
        }
    });

    it('three matching rules: newest first in the list, newest wins the fill', async () => {
        const harness = new CfHarness({ values: { A1: 10 } });
        try {
            await harness.addRule(numberRule(CFNumberOperator.greaterThan, 5, RED));
            await harness.addRule(numberRule(CFNumberOperator.greaterThan, 8, GREEN));
            await harness.addRule(numberRule(CFNumberOperator.greaterThan, 3, BLUE));
            await harness.waitForMatch(0, 0, 3);
            // The list is in priority order (newest first), which is the
            // reverse of insertion order — priority is not insertion order.
            expect(
                harness.listRules().map((rule) => (rule.rule as { value: number }).value),
            ).toEqual([3, 8, 5]);
            expect(harness.composedStyle(0, 0)?.bg?.rgb).toBe(BLUE);
        } finally {
            harness.dispose();
        }
    });
});

describe('live re-evaluation', () => {
    it('a custom-formula rule evaluates against the current dependency value', async () => {
        // NOTE — live re-evaluation on a dependency edit is NOT covered
        // here: in this headless bed the formula engine does not
        // recalculate on SetRangeValuesCommand at all (a plain =B1*2 cell
        // keeps its stale value after B1 is edited — probed directly), so
        // a formula rule evaluated once keeps its first verdict. Whether
        // the served app re-evaluates on edit is covered by the Playwright
        // harness instead (tests/verify-cf.mjs, step 7).
        const low = new CfHarness({ values: { A1: 10, B1: 3 } });
        try {
            await low.addRule(
                formulaRule('=B1>5', [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }]),
            );
            await low.waitForEvaluated(0, 0);
            await new Promise((resolve) => setTimeout(resolve, 400));
            expect(low.matched(0, 0)).toHaveLength(0);
        } finally {
            low.dispose();
        }
        const high = new CfHarness({ values: { A1: 10, B1: 9 } });
        try {
            await high.addRule(
                formulaRule('=B1>5', [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }]),
            );
            await high.expectMatch(0, 0, 1);
        } finally {
            high.dispose();
        }
    });

    it('a number rule reads a formula cell through its cached value', async () => {
        // Same headless limit as above: recalculation on edit is not
        // observable here, so this pins that a rule on a formula cell
        // evaluates against the cell's (cached) value.
        const buildSnapshotWithFormula = (b1: number, a1Cached: number): IWorkbookData => {
            const snapshot = buildBlankWorkbookSnapshot();
            const sheet = Object.values(snapshot.sheets)[0];
            sheet.cellData = {
                0: {
                    0: { v: a1Cached, f: '=B1*2', t: CellValueType.NUMBER },
                    1: { v: b1, t: CellValueType.NUMBER },
                },
            };
            return snapshot;
        };
        const high = new CfHarness({ snapshot: buildSnapshotWithFormula(3, 6) });
        try {
            await high.addRule(
                numberRule(CFNumberOperator.greaterThan, 5, RED, [
                    { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
                ]),
            );
            // A1 = B1*2 = 6 > 5.
            await high.expectMatch(0, 0, 1);
        } finally {
            high.dispose();
        }
        const low = new CfHarness({ snapshot: buildSnapshotWithFormula(2, 4) });
        try {
            await low.addRule(
                numberRule(CFNumberOperator.greaterThan, 5, RED, [
                    { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
                ]),
            );
            // A1 = B1*2 = 4, not > 5.
            await low.waitForEvaluated(0, 0);
            expect(low.matched(0, 0)).toHaveLength(0);
        } finally {
            low.dispose();
        }
    });

    it('editing a rule range moves the matches', async () => {
        const harness = new CfHarness({ values: { A1: 10, B1: 9 } });
        try {
            const debug = harness.debugHandle();
            debug.addCfRule(
                formulaRule('=B1>5', [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }]),
            );
            await harness.expectMatch(0, 0, 1);
            const stored = debug.listCfRules()[0];
            debug.setCfRule(stored.cfId, {
                ...stored,
                ranges: [{ startRow: 0, endRow: 0, startColumn: 1, endColumn: 1 }],
            });
            // The formula re-anchors to the new range's top-left (B1), so
            // it now evaluates B1>5 at B1 itself.
            await harness.waitForMatch(0, 0, 0);
            await harness.waitForMatch(0, 1, 1);
            expect(harness.matched(0, 0)).toHaveLength(0);
            expect(harness.matched(0, 1)).toHaveLength(1);
        } finally {
            harness.dispose();
        }
    });
});

describe('persistence', () => {
    it('stopIfTrue, multiple rules, priority order, and custom formulas survive save/load', async () => {
        const harness = new CfHarness({ values: { A1: 10, B1: 3 } });
        let saved: IWorkbookData;
        try {
            await seedPersistenceRules(harness);
            await harness.expectMatch(0, 0, 1);
            saved = harness.saveSnapshot();
        } finally {
            harness.dispose();
        }
        const restored = new CfHarness({ snapshot: saved });
        try {
            const rules = restored.listRules();
            expect(rules).toHaveLength(2);
            // Priority order is preserved: the formula rule (added last)
            // is still first.
            expect((rules[0].rule as IHighlightCell).subType).toBe(CFSubRuleType.formula);
            expect((rules[1].rule as IHighlightCell).subType).toBe(CFSubRuleType.number);
            expect(rules[1].stopIfTrue).toBe(true);
            expect(rules[0].ranges).toEqual([
                { startRow: 0, endRow: 0, startColumn: 1, endColumn: 1 },
            ]);
            expect((rules[0].rule as { value: string }).value).toBe('=B1>5');
            await restored.expectMatch(0, 0, 1);
            // The restored formula rule still evaluates live.
            await restored.setValue(0, 1, 9);
            await restored.expectMatch(0, 1, 1);
        } finally {
            restored.dispose();
        }
    });

    it('rules survive an in-session workbook replacement from the saved snapshot', async () => {
        const harness = new CfHarness({ values: { A1: 10, B1: 3 } });
        try {
            await seedPersistenceRules(harness);
            await harness.expectMatch(0, 0, 1);
            const saved = harness.saveSnapshot();
            // Same Univer, no reload: dispose the unit and recreate it
            // from the snapshot the app autosaved — the IndexedDB path
            // without a page refresh.
            await harness.replaceWithSnapshot(saved);
            expect(harness.listRules()).toHaveLength(2);
            await harness.expectMatch(0, 0, 1);
        } finally {
            harness.dispose();
        }
    });

    it('.xlsx export drops the rules (SheetJS has no CF support)', async () => {
        const harness = new CfHarness({ values: { A1: 10, B1: 3 } });
        try {
            await seedPersistenceRules(harness);
            await harness.expectMatch(0, 0, 1);
            const saved = harness.saveSnapshot();
            // Sanity: the snapshot really does carry the rules, so the
            // export assertion below is not vacuous.
            const resources = (
                saved as unknown as { resources?: Array<{ name: string; data: string }> }
            ).resources;
            const cfEntry = resources?.find(
                (entry) => entry.name === 'SHEET_CONDITIONAL_FORMATTING_PLUGIN',
            );
            expect(cfEntry).toBeDefined();
            const storedRules = Object.values(
                JSON.parse(cfEntry?.data ?? '{}') as Record<string, unknown[]>,
            ).flat();
            expect(storedRules).toHaveLength(2);
            const exported = snapshotToXlsxWorkbook(saved, null);
            const sheet = exported.Sheets[exported.SheetNames[0]] as Record<string, unknown>;
            expect(sheet['!conditionalFormatting']).toBeUndefined();
        } finally {
            harness.dispose();
        }
    });
});

/**
 * Operator mapping for the three CF entry surfaces (Data menu panel,
 * Insert > Data Bar, Insert > Icon Set). Values are the plugin enum:
 * 2 = view rules, 7 = data-bar editor, 8 = icon-set editor.
 */
describe('conditionalFormattingOperator', () => {
    it('maps each view to its plugin operator value', () => {
        expect(conditionalFormattingOperator('panel')).toBe(2);
        expect(conditionalFormattingOperator('data-bar')).toBe(7);
        expect(conditionalFormattingOperator('icon-set')).toBe(8);
    });

    it('gives the three views distinct operators', () => {
        const values = (['panel', 'data-bar', 'icon-set'] as const).map(
            conditionalFormattingOperator,
        );
        expect(new Set(values).size).toBe(3);
    });
});
