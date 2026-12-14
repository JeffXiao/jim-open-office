/**
 * Unit tests for the pure parts of src/menu-bar.ts: the menu model as
 * data, the trigger-index ring, and the script-positioning clamp.
 *
 * The DOM behaviour (preview on focus, hover switching, keyboard entry,
 * activation) is covered by tests/verify-menu-bar.mjs against the served
 * build instead — popovers, focus, and Univer commands need a real
 * browser, not fakes. Importing menu-bar.ts here is safe: it touches the
 * DOM only inside createMenuBar(), never at import time.
 */
import { describe, expect, it } from 'vitest';
import {
    MENU_BAR_MODEL,
    clampMenuPosition,
    findMenuItem,
    menuItems,
    nextTriggerIndex,
} from '../../src/menu-bar';
import type { MenuDefinition } from '../../src/menu-bar';

describe('MENU_BAR_MODEL structure', () => {
    it('has the eight Google Sheets menus in order', () => {
        expect(MENU_BAR_MODEL.map((menu) => menu.label)).toEqual([
            'File',
            'Edit',
            'View',
            'Insert',
            'Format',
            'Data',
            'Tools',
            'Help',
        ]);
        expect(MENU_BAR_MODEL.map((menu) => menu.id)).toEqual([
            'file',
            'edit',
            'view',
            'insert',
            'format',
            'data',
            'tools',
            'help',
        ]);
    });

    it('every menu has at least one item (no empty dropdowns)', () => {
        for (const menu of MENU_BAR_MODEL) {
            expect(menu.entries.some((entry) => entry.type === 'item')).toBe(true);
        }
    });

    it('item ids are unique across the whole bar', () => {
        const ids = menuItems().map((item) => item.id);
        expect(new Set(ids).size).toBe(ids.length);
    });

    it('separators never start, end, or double up inside a menu', () => {
        for (const menu of MENU_BAR_MODEL) {
            const types = menu.entries.map((entry) => entry.type);
            expect(types[0]).toBe('item');
            expect(types[types.length - 1]).toBe('item');
            for (let index = 1; index < types.length; index++) {
                expect(types[index] === 'separator' && types[index - 1] === 'separator').toBe(false);
            }
        }
    });

    it('labels are non-empty and item ids are prefixed by their menu id', () => {
        for (const menu of MENU_BAR_MODEL) {
            for (const entry of menu.entries) {
                if (entry.type !== 'item') {
                    continue;
                }
                expect(entry.label.trim()).not.toBe('');
                expect(entry.id.startsWith(`${menu.id}-`)).toBe(true);
            }
        }
    });
});

describe('MENU_BAR_MODEL contents', () => {
    const labelsOf = (menuId: string): string[] => {
        const menu = MENU_BAR_MODEL.find((candidate) => candidate.id === menuId);
        return (menu?.entries ?? []).map((entry) =>
            entry.type === 'separator' ? '—' : entry.label,
        );
    };

    it('File groups New, Open, and Download', () => {
        expect(labelsOf('file')).toEqual(['New', 'Open…', '—', 'Download (.xlsx)']);
    });

    it('Edit groups undo/redo, clipboard, and Delete values', () => {
        expect(labelsOf('edit')).toEqual([
            'Undo',
            'Redo',
            '—',
            'Cut',
            'Copy',
            'Paste',
            '—',
            'Delete values',
        ]);
    });

    it('View groups freeze commands and gridlines', () => {
        expect(labelsOf('view')).toEqual([
            'Freeze first row',
            'Freeze first column',
            'Unfreeze',
            '—',
            'Toggle gridlines',
        ]);
    });

    it('Insert groups row/column insertion and New sheet', () => {
        expect(labelsOf('insert')).toEqual([
            'Row above',
            'Row below',
            'Column left',
            'Column right',
            '—',
            'New sheet',
        ]);
    });

    it('Format groups the text styles and Clear formatting', () => {
        expect(labelsOf('format')).toEqual([
            'Bold',
            'Italic',
            'Underline',
            'Strikethrough',
            '—',
            'Clear formatting',
        ]);
    });

    it('Data has Conditional formatting (Split text to columns is omitted: no dialog exists)', () => {
        expect(labelsOf('data')).toEqual(['Conditional formatting']);
        expect(menuItems().some((item) => item.label.includes('Split'))).toBe(false);
    });

    it('Tools has Solver and Help has About', () => {
        expect(labelsOf('tools')).toEqual(['Solver']);
        expect(labelsOf('help')).toEqual(['About Open Sheet']);
    });

    it('the functions that had toolbar icons keep exactly those icons', () => {
        // Jeff's rule for this change: existing icons unchanged. New is
        // the old Reset button, Open/Download/Solver keep theirs, and no
        // other item invents an icon.
        const withIcons = menuItems()
            .filter((item) => item.icon !== undefined)
            .map((item) => [item.id, item.icon]);
        expect(withIcons).toEqual([
            ['file-new', 'reset'],
            ['file-open', 'open'],
            ['file-download', 'download'],
            ['tools-solver', 'solver'],
        ]);
    });

    it('shell actions are exactly the app-handled functions', () => {
        const shell = menuItems()
            .filter((item) => item.action.kind === 'shell')
            .map((item) => (item.action.kind === 'shell' ? item.action.action : ''));
        expect(shell).toEqual([
            'new',
            'open',
            'download',
            'conditional-formatting',
            'solver',
            'about',
        ]);
    });

    it('every command item names a Univer command id', () => {
        for (const item of menuItems()) {
            if (item.action.kind !== 'command') {
                continue;
            }
            expect(item.action.commandId).toMatch(/^(univer|sheet)\.(command|operation)\.[a-z0-9.-]+$/);
        }
    });

    it('insert row/column commands carry an explicit count of one', () => {
        // These handlers read params.value and throw on undefined params,
        // so the count must ride along in the model.
        for (const id of [
            'insert-row-above',
            'insert-row-below',
            'insert-column-left',
            'insert-column-right',
        ]) {
            const item = findMenuItem(id);
            expect(item?.action).toEqual({
                kind: 'command',
                commandId: expect.stringContaining('sheet.command.insert-'),
                params: { value: 1 },
            });
        }
    });

    it('no other command item carries params', () => {
        for (const item of menuItems()) {
            if (item.action.kind !== 'command' || item.id.startsWith('insert-')) {
                continue;
            }
            expect(item.action.params).toBeUndefined();
        }
    });
});

describe('menuItems / findMenuItem', () => {
    it('menuItems flattens in menu order, skipping separators', () => {
        const ids = menuItems().map((item) => item.id);
        expect(ids[0]).toBe('file-new');
        expect(ids[ids.length - 1]).toBe('help-about');
        expect(ids).toHaveLength(3 + 6 + 4 + 5 + 5 + 1 + 1 + 1);
    });

    it('findMenuItem finds by id and misses cleanly', () => {
        expect(findMenuItem('tools-solver')?.label).toBe('Solver');
        expect(findMenuItem('no-such-item')).toBeUndefined();
        expect(findMenuItem('')).toBeUndefined();
    });

    it('both accept a caller-supplied model', () => {
        const model: MenuDefinition[] = [
            {
                id: 'fake',
                label: 'Fake',
                entries: [
                    { type: 'separator' },
                    {
                        type: 'item',
                        id: 'fake-one',
                        label: 'One',
                        action: { kind: 'shell', action: 'about' },
                    },
                ],
            },
        ];
        expect(menuItems(model).map((item) => item.id)).toEqual(['fake-one']);
        expect(findMenuItem('fake-one', model)?.label).toBe('One');
        expect(findMenuItem('tools-solver', model)).toBeUndefined();
        expect(menuItems([])).toEqual([]);
    });
});

describe('nextTriggerIndex', () => {
    it('steps right and left without wrapping in the middle', () => {
        expect(nextTriggerIndex(0, 1, 8)).toBe(1);
        expect(nextTriggerIndex(3, 1, 8)).toBe(4);
        expect(nextTriggerIndex(3, -1, 8)).toBe(2);
    });

    it('wraps at both ends (the menubar is a ring)', () => {
        expect(nextTriggerIndex(7, 1, 8)).toBe(0);
        expect(nextTriggerIndex(0, -1, 8)).toBe(7);
    });

    it('a single trigger stays put either way', () => {
        expect(nextTriggerIndex(0, 1, 1)).toBe(0);
        expect(nextTriggerIndex(0, -1, 1)).toBe(0);
    });

    it('an empty bar is a safe no-op, not NaN', () => {
        expect(nextTriggerIndex(0, 1, 0)).toBe(0);
        expect(nextTriggerIndex(0, -1, 0)).toBe(0);
    });
});

describe('clampMenuPosition', () => {
    const viewport = { width: 1280, height: 800 };
    const menu = { width: 220, height: 200 };
    const trigger = { left: 100, top: 50, bottom: 78, width: 60, height: 28 };

    it('places the menu below its trigger, left edges aligned', () => {
        expect(clampMenuPosition(trigger, menu, viewport, 8)).toEqual({ left: 100, top: 78 });
    });

    it('clamps to the right edge when the trigger is near it', () => {
        const nearRight = { ...trigger, left: 1200 };
        expect(clampMenuPosition(nearRight, menu, viewport, 8).left).toBe(1280 - 220 - 8);
    });

    it('clamps to the left margin when the trigger is off-screen left', () => {
        const offLeft = { ...trigger, left: -40 };
        expect(clampMenuPosition(offLeft, menu, viewport, 8).left).toBe(8);
    });

    it('flips above the trigger when below would overflow and above fits', () => {
        const low = { ...trigger, top: 700, bottom: 728 };
        expect(clampMenuPosition(low, menu, viewport, 8).top).toBe(700 - 200);
    });

    it('stays below (clamped) when neither side fits the menu height', () => {
        const tall = { width: 220, height: 900 };
        const middle = { ...trigger, top: 380, bottom: 408 };
        // Above would start negative, below overflows: pin to the margin
        // so the top items stay reachable.
        expect(clampMenuPosition(middle, tall, viewport, 8).top).toBe(8);
    });

    it('a menu wider than the viewport pins to the left margin', () => {
        const wide = { width: 2000, height: 200 };
        expect(clampMenuPosition(trigger, wide, viewport, 8).left).toBe(8);
    });

    it('a zero margin is honoured', () => {
        const nearRight = { ...trigger, left: 1270 };
        expect(clampMenuPosition(nearRight, menu, viewport, 0).left).toBe(1280 - 220);
    });
});
