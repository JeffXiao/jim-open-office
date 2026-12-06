/**
 * Unit tests for the pure helpers in src/live-resize.ts — the width
 * math, the anchor-column search, and the "which columns does a drag
 * resize" rule. The DOM / Univer wiring (scene, mutations, undo) is
 * covered by the Playwright harness tests/verify-live-resize.mjs,
 * because it needs a running sheet.
 */
import { describe, expect, it } from 'vitest';
import { RANGE_TYPE } from '@univerjs/core';
import {
    clampLiveColumnWidth,
    findAnchorColumn,
    liveColumnWidth,
    resolveResizeColumns,
} from '../../src/live-resize';

describe('clampLiveColumnWidth', () => {
    it('passes an ordinary width through unchanged', () => {
        expect(clampLiveColumnWidth(88)).toBe(88);
        expect(clampLiveColumnWidth(188.5)).toBe(188.5);
    });

    it('clamps a negative drag to zero (a column never goes negative)', () => {
        expect(clampLiveColumnWidth(-10)).toBe(0);
        expect(clampLiveColumnWidth(-0.5)).toBe(0);
    });

    it('stops an ordinary drag at the floor instead of a sliver', () => {
        // A width between zero and the floor (1..11) is an ordinary
        // drag that got too narrow — it resists collapsing and stops
        // at the 12px floor instead of disappearing.
        expect(clampLiveColumnWidth(8)).toBe(12);
        expect(clampLiveColumnWidth(11)).toBe(12);
        expect(clampLiveColumnWidth(5)).toBe(12);
        expect(clampLiveColumnWidth(1)).toBe(12);
        expect(clampLiveColumnWidth(4)).toBe(12);
        // Exactly at the floor it stays put.
        expect(clampLiveColumnWidth(12)).toBe(12);
    });

    it('snaps to zero only when dragged to or past the column edge', () => {
        // The border has to reach the column's left edge (width 0)
        // before the column hides — this is the only way a drag
        // collapses a column. Anything above zero stops at the
        // floor instead, even 1px.
        expect(clampLiveColumnWidth(0)).toBe(0);
        expect(clampLiveColumnWidth(-1)).toBe(0);
    });

    it('caps an absurd width at the live maximum', () => {
        expect(clampLiveColumnWidth(2000)).toBe(2000);
        expect(clampLiveColumnWidth(99999)).toBe(2000);
    });

    it('turns a non-finite width into zero instead of a NaN column', () => {
        expect(clampLiveColumnWidth(Number.NaN)).toBe(0);
        expect(clampLiveColumnWidth(Number.POSITIVE_INFINITY)).toBe(0);
    });
});

describe('liveColumnWidth', () => {
    it('tracks the pointer 1:1 from the start width', () => {
        // Column A is 88 wide; dragging its border 100 scene units
        // right should make it 188 wide.
        expect(liveColumnWidth(88, 100)).toBe(188);
        expect(liveColumnWidth(88, -30)).toBe(58);
    });

    it('never goes below zero when dragged far left', () => {
        expect(liveColumnWidth(88, -200)).toBe(0);
    });

    it('resists collapsing on a moderate left drag (stops at the floor)', () => {
        // Dragging an 88px column left by 80 leaves a raw width of 8
        // — an ordinary drag that would nearly wipe the column out.
        // It stops at the 12px floor instead, so the column stays
        // visible and does not merge into the next one.
        expect(liveColumnWidth(88, -80)).toBe(12);
        expect(liveColumnWidth(88, -76)).toBe(12);
        expect(liveColumnWidth(88, -83)).toBe(12);
    });

    it('collapses only when dragged to or past the column edge', () => {
        // Dragging left by 84 leaves a raw width of 4 — the border
        // is still short of the column's left edge, so the column
        // stops at the floor instead of hiding. Only a drag of the
        // full width (raw 0) or more hides it.
        expect(liveColumnWidth(88, -84)).toBe(12);
        expect(liveColumnWidth(88, -87)).toBe(12);
        expect(liveColumnWidth(88, -88)).toBe(0);
        expect(liveColumnWidth(88, -90)).toBe(0);
    });

    it('a narrow column also needs a full-width drag to collapse', () => {
        // Jeff's video case: a ~40px column in a dense sheet. A
        // 36px drag (raw 4) used to collapse it under the old 4px
        // snap; now it stops at the floor, and only dragging the
        // whole 40px to the edge hides it.
        expect(liveColumnWidth(40, -36)).toBe(12);
        expect(liveColumnWidth(40, -28)).toBe(12);
        expect(liveColumnWidth(40, -40)).toBe(0);
        expect(liveColumnWidth(40, -45)).toBe(0);
    });

    it('is exact at the minimal drag offset (Univer counts from 2)', () => {
        expect(liveColumnWidth(88, 2)).toBe(90);
        expect(liveColumnWidth(88, 1.5)).toBe(89.5);
    });
});

describe('findAnchorColumn', () => {
    // Borders for three 88-wide columns after a 46-wide row header:
    // A ends at 134, B at 222, C at 310.
    const borders = [134, 222, 310];

    it('finds the border the pointer is nearest to', () => {
        expect(findAnchorColumn(borders, 134)).toBe(0);
        expect(findAnchorColumn(borders, 136)).toBe(0);
        expect(findAnchorColumn(borders, 220)).toBe(1);
        expect(findAnchorColumn(borders, 309)).toBe(2);
    });

    it('picks the nearer border at the midpoint between two', () => {
        // Midpoint of A/B (134) and B/C (222) is 178; a pointer just
        // left of it belongs to A, just right to B.
        expect(findAnchorColumn(borders, 177)).toBe(0);
        expect(findAnchorColumn(borders, 179)).toBe(1);
    });

    it('returns the first column when the pointer is left of every border', () => {
        expect(findAnchorColumn(borders, 0)).toBe(0);
    });

    it('returns the last column when the pointer is past every border', () => {
        expect(findAnchorColumn(borders, 9999)).toBe(2);
    });

    it('returns 0 for an empty border list (no columns to resize)', () => {
        expect(findAnchorColumn([], 100)).toBe(0);
    });
});

describe('resolveResizeColumns', () => {
    it('resizes just the anchor column for a plain cell selection', () => {
        expect(
            resolveResizeColumns(
                1,
                [{ rangeType: RANGE_TYPE.NORMAL, startColumn: 1, endColumn: 1 }],
                5,
            ),
        ).toEqual([1]);
    });

    it('resizes just the anchor column when nothing is selected', () => {
        expect(resolveResizeColumns(2, [], 5)).toEqual([2]);
    });

    it('resizes every column in a selected column range containing the anchor', () => {
        expect(
            resolveResizeColumns(
                1,
                [{ rangeType: RANGE_TYPE.COLUMN, startColumn: 0, endColumn: 2 }],
                5,
            ),
        ).toEqual([0, 1, 2]);
    });

    it('resizes just the anchor when it sits outside the selected columns', () => {
        expect(
            resolveResizeColumns(
                4,
                [{ rangeType: RANGE_TYPE.COLUMN, startColumn: 0, endColumn: 2 }],
                5,
            ),
        ).toEqual([4]);
    });

    it('resizes every column when the whole sheet is selected', () => {
        expect(
            resolveResizeColumns(
                2,
                [{ rangeType: RANGE_TYPE.ALL, startColumn: 0, endColumn: 4 }],
                5,
            ),
        ).toEqual([0, 1, 2, 3, 4]);
    });

    it('unions several selected column ranges and sorts them', () => {
        expect(
            resolveResizeColumns(
                3,
                [
                    { rangeType: RANGE_TYPE.COLUMN, startColumn: 3, endColumn: 4 },
                    { rangeType: RANGE_TYPE.COLUMN, startColumn: 0, endColumn: 1 },
                ],
                5,
            ),
        ).toEqual([0, 1, 3, 4]);
    });
});
