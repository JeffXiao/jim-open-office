/**
 * Unit tests for snapshotHasData (src/app.ts) — the dirty check behind
 * the Reset and Open save prompts. Reset and Open are destructive (they
 * replace the workbook), so the prompt must appear exactly when the sheet
 * holds work worth saving, and never on a blank sheet.
 *
 * The snapshots are built from the real blank workbook and mutated, so
 * the tests pin the shape the app actually checks.
 */
import { describe, expect, it } from 'vitest';
import {
    DATA_BAR_PRESETS,
    ICON_SET_PRESET_LABELS,
    TOOLBAR_HIDDEN_MENU_CONFIG,
    curatedToolbarItem,
    curatedToolbarLayout,
    dataBarPresetOptions,
    numberFormatValues,
    snapshotHasData,
} from '../../src/app';
import { buildBlankWorkbookSnapshot } from '../../src/blank-workbook';
import { CONFIG } from '../../src/config';
import type { IWorkbookData } from '@univerjs/core';

/** A fresh blank snapshot with one cell replaced by the given cell. */
function snapshotWithCell(row: string, col: string, cell: Record<string, unknown>): IWorkbookData {
    const snapshot = buildBlankWorkbookSnapshot();
    const sheet = snapshot.sheets[CONFIG.SHEET_ID];
    if (sheet !== undefined) {
        sheet.cellData = { [row]: { [col]: cell } };
    }
    return snapshot;
}

describe('snapshotHasData', () => {
    it('is false for the blank workbook', () => {
        expect(snapshotHasData(buildBlankWorkbookSnapshot())).toBe(false);
    });

    it('is true for a cell holding a number', () => {
        expect(snapshotHasData(snapshotWithCell('0', '0', { v: 42 }))).toBe(true);
    });

    it('is true for a cell holding a string', () => {
        expect(snapshotHasData(snapshotWithCell('3', '1', { v: 'hello' }))).toBe(true);
    });

    it('is true for a cell holding zero — zero is still data', () => {
        expect(snapshotHasData(snapshotWithCell('0', '0', { v: 0 }))).toBe(true);
    });

    it('is true for a cell holding only a formula, with no cached value yet', () => {
        expect(snapshotHasData(snapshotWithCell('0', '0', { f: '=SUM(A1:A3)' }))).toBe(true);
    });

    it('is true for a formula cell that also has a cached value', () => {
        expect(snapshotHasData(snapshotWithCell('0', '0', { v: 6, f: '=SUM(A1:A3)' }))).toBe(true);
    });

    it('is false for a cell holding only an empty string', () => {
        expect(snapshotHasData(snapshotWithCell('0', '0', { v: '' }))).toBe(false);
    });

    it('is false for a cell holding only null', () => {
        expect(snapshotHasData(snapshotWithCell('0', '0', { v: null }))).toBe(false);
    });

    it('is false for a cell holding only a style and no value or formula', () => {
        expect(snapshotHasData(snapshotWithCell('0', '0', { s: 'some-style-id' }))).toBe(false);
    });

    it('is false for a cell holding only an empty formula', () => {
        expect(snapshotHasData(snapshotWithCell('0', '0', { f: '' }))).toBe(false);
    });

    it('is true when the data is on a second sheet, not the first', () => {
        const snapshot = buildBlankWorkbookSnapshot();
        snapshot.sheets['second-sheet'] = {
            ...snapshot.sheets[CONFIG.SHEET_ID],
            id: 'second-sheet',
            name: 'Sheet2',
            cellData: { '5': { '2': { v: 1 } } },
        };
        expect(snapshotHasData(snapshot)).toBe(true);
    });

    it('is false when every sheet is empty, even with several sheets', () => {
        const snapshot = buildBlankWorkbookSnapshot();
        snapshot.sheets['second-sheet'] = {
            ...snapshot.sheets[CONFIG.SHEET_ID],
            id: 'second-sheet',
            name: 'Sheet2',
            cellData: {},
        };
        expect(snapshotHasData(snapshot)).toBe(false);
    });
});

/**
 * Toolbar curation + number-format values (Jeff, 2026-12-14: more
 * unit tests). These cover the pure helpers behind the simple-ribbon
 * layout: which icons merge into the toolbar row, what happens when
 * Univer renames a schema key or a factory throws before the first
 * workbook, which defaults hide to make room, and the numfmt cell cap.
 */
describe('curatedToolbarLayout', () => {
    const factory = (id: string) => () => ({ id });
    const cfSchema = {
        'ribbon.data.rules': {
            'sheet.operation.open.conditional.formatting.panel': {
                menuItemFactory: factory('cf'),
            },
        },
        'ribbon.insert.cell': {
            'sheet.command.add-data-bar-conditional-rule': { menuItemFactory: factory('db') },
            'sheet.command.add-icon-set-conditional-rule': { menuItemFactory: factory('is') },
        },
    };
    const sheetsSchema = {
        'ribbon.view': {
            'ribbon.view.display': {
                'sheet.toolbar.sheet-frozen': { menuItemFactory: factory('freeze') },
            },
        },
    };

    it('merges the four curated icons at orders 20-23 under distinct keys', () => {
        const layout = curatedToolbarLayout(cfSchema, sheetsSchema);
        expect(Object.keys(layout).sort()).toEqual([
            'open-sheet.toolbar.sheet.command.add-data-bar-conditional-rule',
            'open-sheet.toolbar.sheet.command.add-icon-set-conditional-rule',
            'open-sheet.toolbar.sheet.operation.open.conditional.formatting.panel',
            'open-sheet.toolbar.sheet.toolbar.sheet-frozen',
        ]);
        expect(
            Object.values(layout)
                .map((entry) => entry.order)
                .sort((a, b) => a - b),
        ).toEqual([20, 21, 22, 23]);
    });

    it('never keys an entry by the item id itself (collapse-measurement clash)', () => {
        const layout = curatedToolbarLayout(cfSchema, sheetsSchema);
        for (const key of Object.keys(layout)) {
            expect(key.startsWith('open-sheet.toolbar.')).toBe(true);
        }
    });

    it('calls through to the plugin factory with the accessor', () => {
        const layout = curatedToolbarLayout(cfSchema, sheetsSchema);
        const entry = layout['open-sheet.toolbar.sheet.toolbar.sheet-frozen'];
        // The factory result is rewritten with a unique id + commandId
        // (wide-window dropdown fix); everything else passes through.
        expect(entry?.menuItemFactory('accessor')).toEqual({
            id: 'open-sheet.toolbar.sheet.toolbar.sheet-frozen',
            commandId: 'sheet.toolbar.sheet-frozen',
        });
    });

    it('skips items whose schema entry is missing or factory-less', () => {
        expect(curatedToolbarLayout({}, {})).toEqual({});
        const partial = curatedToolbarLayout(
            { 'ribbon.data.rules': { 'sheet.operation.open.conditional.formatting.panel': {} } },
            sheetsSchema,
        );
        expect(Object.keys(partial)).toEqual(['open-sheet.toolbar.sheet.toolbar.sheet-frozen']);
    });

    it('returns a disabled placeholder when a factory throws (pre-workbook render)', () => {
        const throwing = {
            'ribbon.data.rules': {
                'sheet.operation.open.conditional.formatting.panel': {
                    menuItemFactory: () => {
                        throw new Error('service not registered yet');
                    },
                },
            },
        };
        const layout = curatedToolbarLayout(throwing, {});
        const entry =
            layout['open-sheet.toolbar.sheet.operation.open.conditional.formatting.panel'];
        expect(entry?.menuItemFactory(null)).toEqual({
            id: 'open-sheet.toolbar.sheet.operation.open.conditional.formatting.panel',
            commandId: 'sheet.operation.open.conditional.formatting.panel',
            title: 'sheet.operation.open.conditional.formatting.panel',
            disabled: true,
        });
    });

    it('hides only menu-reachable low-frequency defaults and curated originals', () => {
        expect(Object.keys(TOOLBAR_HIDDEN_MENU_CONFIG).sort()).toEqual([
            'sheet.command.add-data-bar-conditional-rule',
            'sheet.command.add-icon-set-conditional-rule',
            'sheet.command.set-range-font-decrease',
            'sheet.command.set-range-font-increase',
            'sheet.command.set-shrink-to-fit',
            'sheet.command.set-text-rotation',
            'sheet.command.set-text-wrap',
            'sheet.command.set-vertical-text-align',
            'sheet.operation.open.conditional.formatting.panel',
            'sheet.toolbar.sheet-frozen',
            'ui.command.clear-formatting',
        ]);
        for (const config of Object.values(TOOLBAR_HIDDEN_MENU_CONFIG)) {
            expect(config).toEqual({ hidden: true });
        }
    });
});

/**
 * Wide-window dropdown fix (Jeff, 2026-12-14): Univer keys its single
 * open-toolbar-dropdown state by item id, and the simple ribbon shows
 * the original Insert/Data/View copies next to the curated ones once
 * the window is wide enough that nothing collapses. Curated copies
 * must therefore carry a unique id while still executing the original
 * command, and their preset rows must say what they apply.
 */
describe('curatedToolbarItem', () => {
    const dataBarItem = () => ({
        id: 'sheet.command.add-data-bar-conditional-rule',
        type: 2,
        icon: 'DataBarIcon',
        tooltip: 'sheets-conditional-formatting-ui.ruleType.dataBar',
        params: { positiveColor: '#ffbe38' },
        selectionsCommandId: 'sheet.command.add-data-bar-conditional-rule',
        selections: [
            {
                label: 'sheets-conditional-formatting-ui.ruleType.dataBar',
                value: 'dataBar',
                params: {
                    min: { type: 'min' },
                    max: { type: 'max' },
                    nativeColor: '#abd91a',
                    positiveColor: '#ffbe38',
                    isGradient: false,
                    isShowValue: true,
                },
            },
            {
                id: 'sheet.operation.open.conditional.formatting.panel',
                label: 'sheets-conditional-formatting-ui.menu.createConditionalFormatting',
                value: 7,
                params: { value: 7 },
            },
            {
                id: 'sheet.command.clear-conditional-formatting',
                label: 'sheets-conditional-formatting-ui.menu.clearRangeRules',
                value: 'dataBar',
                params: { types: ['dataBar'] },
            },
        ],
    });

    it('gives the curated copy a unique id and preserves the command', () => {
        const item = curatedToolbarItem(
            'sheet.command.add-data-bar-conditional-rule',
            dataBarItem(),
        ) as Record<string, unknown>;
        expect(item.id).toBe(
            'open-sheet.toolbar.sheet.command.add-data-bar-conditional-rule',
        );
        expect(item.commandId).toBe('sheet.command.add-data-bar-conditional-rule');
        expect(item.selectionsCommandId).toBe(
            'sheet.command.add-data-bar-conditional-rule',
        );
        expect(item.icon).toBe('DataBarIcon');
        expect(item.params).toEqual({ positiveColor: '#ffbe38' });
    });

    it('keeps an existing commandId instead of overwriting it', () => {
        const item = curatedToolbarItem('sheet.toolbar.sheet-frozen', {
            id: 'sheet.toolbar.sheet-frozen',
            commandId: 'sheet.command.set-frozen',
            type: 3,
        }) as Record<string, unknown>;
        expect(item.id).toBe('open-sheet.toolbar.sheet.toolbar.sheet-frozen');
        expect(item.commandId).toBe('sheet.command.set-frozen');
    });

    it('expands the single Data Bar row into named colour presets', () => {
        const item = curatedToolbarItem(
            'sheet.command.add-data-bar-conditional-rule',
            dataBarItem(),
        ) as { selections: { label: string; value: unknown; params: Record<string, unknown> }[] };
        expect(item.selections.map((option) => option.label)).toEqual([
            'Orange data bar',
            'Blue data bar',
            'Green data bar',
            'Purple data bar',
            'sheets-conditional-formatting-ui.menu.createConditionalFormatting',
            'sheets-conditional-formatting-ui.menu.clearRangeRules',
        ]);
        // Every preset keeps Univer's min/max/gradient semantics and
        // only recolours; values are distinct so no checkmark clash.
        for (const [index, preset] of DATA_BAR_PRESETS.entries()) {
            const option = item.selections[index];
            expect(option?.value).toBe(preset.value);
            expect(option?.params).toMatchObject({
                min: { type: 'min' },
                max: { type: 'max' },
                isGradient: false,
                isShowValue: true,
                positiveColor: preset.positiveColor,
                nativeColor: preset.nativeColor,
            });
        }
        const values = item.selections.map((option) => option.value);
        expect(new Set(values).size).toBe(values.length);
    });

    it('renames icon-set category rows to the style they apply', () => {
        const item = curatedToolbarItem('sheet.command.add-icon-set-conditional-rule', {
            id: 'sheet.command.add-icon-set-conditional-rule',
            type: 2,
            selections: [
                { label: 'sheets-conditional-formatting-ui.iconSet.rank', value: 'stars', params: { config: [] } },
                { label: 'sheets-conditional-formatting-ui.iconSet.shape', value: 'lights', params: { config: [] } },
                { label: 'sheets-conditional-formatting-ui.iconSet.direction', value: 'arrows', params: { config: [] } },
                { id: 'create', label: 'create-label', value: 8, params: { value: 8 } },
            ],
        }) as { selections: { label: string }[] };
        expect(item.selections.map((option) => option.label)).toEqual([
            'Stars (rank)',
            'Traffic lights (shape)',
            'Arrows (direction)',
            'create-label',
        ]);
        expect(Object.values(ICON_SET_PRESET_LABELS)).toEqual([
            'Stars (rank)',
            'Traffic lights (shape)',
            'Arrows (direction)',
        ]);
    });

    it('never mutates the factory item or its options', () => {
        const original = dataBarItem();
        const snapshot = JSON.parse(JSON.stringify(original)) as unknown;
        curatedToolbarItem('sheet.command.add-data-bar-conditional-rule', original);
        expect(original).toEqual(snapshot);
    });

    it('passes unrecognised shapes through with only the id rewrite', () => {
        expect(curatedToolbarItem('x', null)).toBeNull();
        expect(curatedToolbarItem('x', 'nope')).toBe('nope');
        const observableSelections = { subscribe: () => undefined };
        const item = curatedToolbarItem(
            'sheet.operation.open.conditional.formatting.panel',
            { id: 'sheet.operation.open.conditional.formatting.panel', selections: observableSelections },
        ) as Record<string, unknown>;
        expect(item.id).toBe(
            'open-sheet.toolbar.sheet.operation.open.conditional.formatting.panel',
        );
        expect(item.selections).toBe(observableSelections);
    });
});

describe('dataBarPresetOptions', () => {
    it('leaves options unchanged when there is no preset row', () => {
        const options = [{ id: 'create', label: 'Create', value: 7, params: { value: 7 } }];
        expect(dataBarPresetOptions(options)).toBe(options);
    });

    it('leaves options unchanged when preset params are malformed', () => {
        const options = [{ label: 'Data Bar', value: 'dataBar', params: 'bad' }];
        expect(dataBarPresetOptions(options)).toBe(options);
        const noParams = [{ label: 'Data Bar', value: 'dataBar' }];
        expect(dataBarPresetOptions(noParams)).toBe(noParams);
    });

    it('keeps rows before and after the preset row in place', () => {
        const before = { id: 'before', label: 'Before', value: 1, params: {} };
        const after = { id: 'after', label: 'After', value: 2, params: {} };
        const result = dataBarPresetOptions([
            before,
            { label: 'Data Bar', value: 'dataBar', params: { positiveColor: '#000000' } },
            after,
        ]);
        expect(result[0]).toBe(before);
        expect(result[result.length - 1]).toBe(after);
        expect(result).toHaveLength(DATA_BAR_PRESETS.length + 2);
    });

    it('preset colours are static hex literals with distinct values', () => {
        for (const preset of DATA_BAR_PRESETS) {
            expect(preset.positiveColor).toMatch(/^#[0-9a-f]{6}$/);
            expect(preset.nativeColor).toMatch(/^#[0-9a-f]{6}$/);
            expect(preset.label).toContain('data bar');
        }
        expect(new Set(DATA_BAR_PRESETS.map((preset) => preset.value)).size).toBe(
            DATA_BAR_PRESETS.length,
        );
    });
});

describe('numberFormatValues', () => {
    it('builds one value per cell in a single range', () => {
        expect(numberFormatValues([{ row: 1, col: 2, height: 2, width: 2 }], '0.00', 100)).toEqual(
            [
                { row: 1, col: 2, pattern: '0.00' },
                { row: 1, col: 3, pattern: '0.00' },
                { row: 2, col: 2, pattern: '0.00' },
                { row: 2, col: 3, pattern: '0.00' },
            ],
        );
    });

    it('concatenates multiple ranges and keeps the null (General) pattern', () => {
        const values = numberFormatValues(
            [
                { row: 0, col: 0, height: 1, width: 1 },
                { row: 5, col: 5, height: 1, width: 2 },
            ],
            null,
            100,
        );
        expect(values).toEqual([
            { row: 0, col: 0, pattern: null },
            { row: 5, col: 5, pattern: null },
            { row: 5, col: 6, pattern: null },
        ]);
    });

    it('returns an empty list for no ranges or degenerate ranges', () => {
        expect(numberFormatValues([], '0.00', 100)).toEqual([]);
        expect(numberFormatValues([{ row: 0, col: 0, height: 0, width: 5 }], '0.00', 100)).toEqual(
            [],
        );
        expect(numberFormatValues([{ row: 0, col: 0, height: 5, width: 0 }], '0.00', 100)).toEqual(
            [],
        );
    });

    it('allows exactly the cap and refuses one cell over', () => {
        const atCap = [{ row: 0, col: 0, height: 10, width: 10 }];
        expect(numberFormatValues(atCap, '0.00', 100)).toHaveLength(100);
        const overCap = [
            { row: 0, col: 0, height: 10, width: 10 },
            { row: 20, col: 0, height: 1, width: 1 },
        ];
        expect(numberFormatValues(overCap, '0.00', 100)).toBeNull();
    });

    it('refuses a whole-sheet-sized selection under the app cap', () => {
        const wholeSheet = [{ row: 0, col: 0, height: 1048576, width: 16384 }];
        expect(
            numberFormatValues(wholeSheet, '0.00', CONFIG.NUMBER_FORMAT_MAX_CELLS),
        ).toBeNull();
        expect(CONFIG.NUMBER_FORMAT_MAX_CELLS).toBeGreaterThan(0);
        expect(CONFIG.STATUS_NUMBER_FORMAT_TOO_LARGE.length).toBeGreaterThan(0);
    });
});
