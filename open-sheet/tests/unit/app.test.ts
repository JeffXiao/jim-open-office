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
import { renameRibbonStartTab, snapshotHasData } from '../../src/app';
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

describe('renameRibbonStartTab', () => {
    /** A locale shaped like the real preset: keyed by package, ribbon under ui. */
    function presetLike(): Record<string, any> {
        return {
            sheets: { title: 'Sheet1' },
            ui: {
                clearFormatting: 'Clear formatting',
                ribbon: {
                    start: 'Start',
                    startDesc: 'Initiate the worksheet.',
                    insert: 'Insert',
                    formulas: 'Formulas',
                    data: 'Data',
                    view: 'View',
                    groups: { font: 'Font', clipboard: 'Clipboard' },
                },
            },
        };
    }

    it('renames the Start tab to Home', () => {
        const renamed = renameRibbonStartTab(presetLike());
        expect(renamed.ui.ribbon.start).toBe('Home');
    });

    it('keeps every other ribbon tab label and every other ui label', () => {
        const renamed = renameRibbonStartTab(presetLike());
        const ribbon = renamed.ui.ribbon as Record<string, unknown>;
        expect(ribbon.insert).toBe('Insert');
        expect(ribbon.formulas).toBe('Formulas');
        expect(ribbon.data).toBe('Data');
        expect(ribbon.view).toBe('View');
        expect(ribbon.startDesc).toBe('Initiate the worksheet.');
        expect(ribbon.groups).toEqual({ font: 'Font', clipboard: 'Clipboard' });
        expect(renamed.ui.clearFormatting).toBe('Clear formatting');
        expect(renamed.sheets).toEqual({ title: 'Sheet1' });
    });

    it('does not mutate the input locale, its ui, or its ribbon object', () => {
        const locale = presetLike();
        const renamed = renameRibbonStartTab(locale);
        // The preset's own objects must be untouched — only the copies change.
        expect(locale.ui.ribbon.start).toBe('Start');
        expect(renamed).not.toBe(locale);
        expect(renamed.ui).not.toBe(locale.ui);
        expect(renamed.ui.ribbon).not.toBe(locale.ui.ribbon);
    });

    it('returns the locale unchanged when there is no ui object', () => {
        const locale = { sheets: { title: 'Sheet1' } };
        expect(renameRibbonStartTab(locale)).toBe(locale);
    });

    it('returns the locale unchanged when ui has no ribbon object', () => {
        const locale = { ui: { clearFormatting: 'Clear formatting' } };
        expect(renameRibbonStartTab(locale)).toBe(locale);
    });

    it('returns the locale unchanged when ribbon is not an object', () => {
        const locale = { ui: { ribbon: 'Start' } };
        expect(renameRibbonStartTab(locale)).toBe(locale);
    });
});
