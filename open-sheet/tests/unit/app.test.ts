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
    TOOLBAR_HIDDEN_MENU_CONFIG,
    curatedToolbarLayout,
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
        expect(entry?.menuItemFactory('accessor')).toEqual({ id: 'freeze' });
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
            id: 'sheet.operation.open.conditional.formatting.panel',
            title: 'sheet.operation.open.conditional.formatting.panel',
            disabled: true,
        });
    });

    it('hides only menu-reachable low-frequency defaults', () => {
        expect(Object.keys(TOOLBAR_HIDDEN_MENU_CONFIG).sort()).toEqual([
            'sheet.command.set-range-font-decrease',
            'sheet.command.set-range-font-increase',
            'sheet.command.set-shrink-to-fit',
            'sheet.command.set-text-rotation',
            'sheet.command.set-text-wrap',
            'sheet.command.set-vertical-text-align',
            'ui.command.clear-formatting',
        ]);
        for (const config of Object.values(TOOLBAR_HIDDEN_MENU_CONFIG)) {
            expect(config).toEqual({ hidden: true });
        }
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
