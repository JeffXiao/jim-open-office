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
import { snapshotHasData } from '../../src/app';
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
