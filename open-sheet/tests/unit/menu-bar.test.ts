/**
 * Unit tests for the pure parts of src/menu-bar.ts: the menu model as
 * data (menus, submenus, swatches, zoom levels, function categories),
 * the trigger-index ring, and the script-positioning clamps.
 *
 * The DOM behaviour (preview on focus, hover switching, submenu entry,
 * activation, every item's real effect) is covered by
 * tests/verify-menu-bar.mjs against the served build instead —
 * popovers, focus, and Univer commands need a real browser, not fakes.
 * Importing menu-bar.ts here is safe: it touches the DOM only inside
 * createMenuBar(), never at import time.
 */
import { describe, expect, it } from 'vitest';
import {
    MENU_BAR_MODEL,
    MENU_COLORS,
    MENU_COLOR_COLUMNS,
    MENU_FONTS,
    MENU_FONT_SIZES,
    MENU_FUNCTION_CATEGORIES,
    MENU_ZOOM_LEVELS,
    clampMenuPosition,
    clampSubmenuPosition,
    findMenuItem,
    menuItems,
    nextTriggerIndex,
} from '../../src/menu-bar';
import type { MenuDefinition, MenuEntry } from '../../src/menu-bar';

/** Top-level entry labels of a menu, separators as '—', submenus with '›'. */
function labelsOf(menuId: string): string[] {
    const menu = MENU_BAR_MODEL.find((candidate) => candidate.id === menuId);
    return (menu?.entries ?? []).map((entry) =>
        entry.type === 'separator' ? '—' : entry.type === 'item' ? entry.label : `${entry.label} ›`,
    );
}

/** Every entry at any depth, with the menu id it belongs to. */
function allEntries(): { menuId: string; entry: MenuEntry }[] {
    const found: { menuId: string; entry: MenuEntry }[] = [];
    const walk = (menuId: string, entries: readonly MenuEntry[]): void => {
        for (const entry of entries) {
            found.push({ menuId, entry });
            if (entry.type === 'submenu') {
                walk(menuId, entry.entries);
            }
        }
    };
    for (const menu of MENU_BAR_MODEL) {
        walk(menu.id, menu.entries);
    }
    return found;
}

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

    it('every menu and submenu has at least one choosable item', () => {
        for (const menu of MENU_BAR_MODEL) {
            expect(menu.entries.length).toBeGreaterThan(0);
        }
        for (const { entry } of allEntries()) {
            if (entry.type === 'submenu') {
                expect(entry.entries.some((child) => child.type !== 'separator')).toBe(true);
            }
            if (entry.type === 'color-submenu') {
                expect(entry.colors.length).toBeGreaterThan(0);
            }
        }
    });

    it('item ids are unique across the whole bar, submenus and swatches included', () => {
        const ids = menuItems().map((item) => item.id);
        expect(new Set(ids).size).toBe(ids.length);
    });

    it('submenu ids are unique and never collide with item ids', () => {
        const submenuIds = allEntries()
            .filter(({ entry }) => entry.type === 'submenu' || entry.type === 'color-submenu')
            .map(({ entry }) => (entry.type === 'separator' ? '' : entry.id));
        expect(new Set(submenuIds).size).toBe(submenuIds.length);
        const itemIds = new Set(menuItems().map((item) => item.id));
        for (const id of submenuIds) {
            expect(itemIds.has(id)).toBe(false);
        }
    });

    it('separators never start, end, or double up at any level', () => {
        const check = (entries: readonly MenuEntry[]): void => {
            const types = entries.map((entry) => entry.type);
            expect(types[0]).not.toBe('separator');
            expect(types[types.length - 1]).not.toBe('separator');
            for (let index = 1; index < types.length; index++) {
                expect(types[index] === 'separator' && types[index - 1] === 'separator').toBe(false);
            }
            for (const entry of entries) {
                if (entry.type === 'submenu') {
                    check(entry.entries);
                }
            }
        };
        for (const menu of MENU_BAR_MODEL) {
            check(menu.entries);
        }
    });

    it('labels are non-empty and ids are prefixed by their menu id', () => {
        for (const { menuId, entry } of allEntries()) {
            if (entry.type === 'separator') {
                continue;
            }
            expect(entry.label.trim()).not.toBe('');
            expect(entry.id.startsWith(`${menuId}-`)).toBe(true);
        }
        for (const item of menuItems()) {
            expect(item.label.trim()).not.toBe('');
        }
    });
});

describe('MENU_BAR_MODEL contents', () => {
    it('File groups New, Open, and Download', () => {
        expect(labelsOf('file')).toEqual(['New', 'Open…', '—', 'Download (.xlsx)']);
    });

    it('Edit groups undo/redo, clipboard with Paste special, format painter, Delete values', () => {
        expect(labelsOf('edit')).toEqual([
            'Undo',
            'Redo',
            '—',
            'Cut',
            'Copy',
            'Paste',
            'Paste special ›',
            '—',
            'Format painter',
            'Delete values',
        ]);
    });

    it('Paste special offers values, format, formula, and besides border', () => {
        const pasteSpecial = allEntries().find(({ entry }) => entry.type === 'submenu' && entry.id === 'edit-paste-special');
        expect(pasteSpecial?.entry.type).toBe('submenu');
        if (pasteSpecial?.entry.type === 'submenu') {
            expect(pasteSpecial.entry.entries.map((entry) => (entry.type === 'item' ? entry.label : ''))).toEqual([
                'Values only',
                'Format only',
                'Formula only',
                'Besides border',
            ]);
        }
    });

    it('View groups freeze, gridlines, Zoom, and Fullscreen', () => {
        expect(labelsOf('view')).toEqual([
            'Freeze first row',
            'Freeze first column',
            'Unfreeze',
            '—',
            'Toggle gridlines',
            'Zoom ›',
            '—',
            'Fullscreen',
        ]);
    });

    it('Insert groups rows/columns, New sheet, Function, Data Bar, and Icon Set', () => {
        expect(labelsOf('insert')).toEqual([
            'Row above',
            'Row below',
            'Column left',
            'Column right',
            '—',
            'New sheet',
            '—',
            'Function ›',
            '—',
            'Data Bar',
            'Icon Set',
        ]);
    });

    it('Format carries the whole old Home tab, grouped', () => {
        expect(labelsOf('format')).toEqual([
            'Bold',
            'Italic',
            'Underline',
            'Strikethrough',
            '—',
            'Font ›',
            'Font size ›',
            'Increase font size',
            'Decrease font size',
            '—',
            'Text color ›',
            'Fill color ›',
            '—',
            'Borders ›',
            'Horizontal align ›',
            'Vertical align ›',
            'Text wrap ›',
            'Text rotation ›',
            'Merge cells ›',
            'Shrink to fit',
            '—',
            'Number format ›',
            'Increase decimal places',
            'Decrease decimal places',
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
        // Jeff's rule: existing icons unchanged. New is the old Reset
        // button, Open/Download/Solver keep theirs, and no other item
        // invents an icon.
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
            'data-bar',
            'icon-set',
            'conditional-formatting',
            'solver',
            'about',
        ]);
    });

    it('every command item names a Univer command or operation id', () => {
        for (const item of menuItems()) {
            if (item.action.kind !== 'command') {
                continue;
            }
            expect(item.action.commandId).toMatch(
                /^(univer|sheet|ui|base-ui|formula-ui)\.(command|operation)\.[a-z0-9.-]+$/,
            );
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

    it('zoom items carry their percentage as the command value', () => {
        for (const level of MENU_ZOOM_LEVELS) {
            expect(findMenuItem(`view-zoom-${level}`)?.action).toEqual({
                kind: 'command',
                commandId: 'sheet.command.set-zoom-ratio-from-toolbar',
                params: { value: level },
            });
        }
        expect(MENU_ZOOM_LEVELS).toEqual([50, 75, 90, 100, 125, 150, 200]);
    });

    it('font and font-size items carry the family/size as the command value', () => {
        expect(findMenuItem('format-font-georgia')?.action).toEqual({
            kind: 'command',
            commandId: 'sheet.command.set-range-font-family',
            params: { value: 'Georgia' },
        });
        expect(findMenuItem('format-font-size-14')?.action).toEqual({
            kind: 'command',
            commandId: 'sheet.command.set-range-fontsize',
            params: { value: 14 },
        });
        expect(MENU_FONTS).toContain('Arial');
        expect(MENU_FONT_SIZES).toContain(11);
        // Ascending, no duplicates — the submenu reads top to bottom.
        expect([...MENU_FONT_SIZES].sort((a, b) => a - b)).toEqual([...MENU_FONT_SIZES]);
        expect(new Set(MENU_FONTS).size).toBe(MENU_FONTS.length);
    });

    it('alignment, wrap, and rotation values match Univer enums', () => {
        const valueOf = (id: string): unknown => {
            const action = findMenuItem(id)?.action;
            return action?.kind === 'command' ? action.params?.value : undefined;
        };
        // HorizontalAlign Left/Center/Right, VerticalAlign Top/Middle/Bottom.
        expect([valueOf('format-align-left'), valueOf('format-align-center'), valueOf('format-align-right')]).toEqual([1, 2, 3]);
        expect([valueOf('format-align-top'), valueOf('format-align-middle'), valueOf('format-align-bottom')]).toEqual([1, 2, 3]);
        // WrapStrategy Overflow/Wrap/Clip.
        expect([valueOf('format-wrap-overflow'), valueOf('format-wrap-wrap'), valueOf('format-wrap-clip')]).toEqual([1, 3, 2]);
        // Rotation angles, with 'v' for vertical text.
        expect(valueOf('format-rotation-none')).toBe(0);
        expect(valueOf('format-rotation-angle-up')).toBe(-45);
        expect(valueOf('format-rotation-vertical')).toBe('v');
    });

    it('border items carry Univer BorderType values', () => {
        const valueOf = (id: string): unknown => {
            const action = findMenuItem(id)?.action;
            return action?.kind === 'command' ? action.params?.value : undefined;
        };
        expect(valueOf('format-border-all')).toBe('all');
        expect(valueOf('format-border-outside')).toBe('outside');
        expect(valueOf('format-border-inside')).toBe('inside');
        expect(valueOf('format-border-none')).toBe('none');
    });

    it('number-format items carry real patterns, General clearing to null', () => {
        const patternOf = (id: string): unknown => {
            const action = findMenuItem(id)?.action;
            return action?.kind === 'number-format' ? action.pattern : undefined;
        };
        expect(patternOf('format-number-general')).toBeNull();
        expect(patternOf('format-number-number')).toBe('0.00');
        expect(patternOf('format-number-percent')).toBe('0.00%');
        expect(patternOf('format-number-currency')).toBe('"$"#,##0.00');
        expect(patternOf('format-number-date')).toBe('yyyy-mm-dd');
        expect(patternOf('format-number-time')).toBe('h:mm:ss');
    });
});

describe('colour swatches', () => {
    it('the palette fills whole grid rows with named hex colours', () => {
        expect(MENU_COLORS.length % MENU_COLOR_COLUMNS).toBe(0);
        expect(MENU_COLOR_COLUMNS).toBe(6);
        for (const color of MENU_COLORS) {
            expect(color.name.trim()).not.toBe('');
            expect(color.value).toMatch(/^#[0-9a-f]{6}$/);
        }
        expect(new Set(MENU_COLORS.map((color) => color.name)).size).toBe(MENU_COLORS.length);
        expect(new Set(MENU_COLORS.map((color) => color.value)).size).toBe(MENU_COLORS.length);
    });

    it('text and fill colour submenus share the palette with their own commands', () => {
        const colorMenus = allEntries()
            .map(({ entry }) => entry)
            .filter((entry) => entry.type === 'color-submenu');
        expect(colorMenus.map((entry) => (entry.type === 'color-submenu' ? entry.id : ''))).toEqual([
            'format-text-color',
            'format-fill-color',
        ]);
        expect(findMenuItem('format-text-color-red')?.action).toEqual({
            kind: 'command',
            commandId: 'sheet.command.set-range-text-color',
            params: { value: '#cc0000' },
        });
        expect(findMenuItem('format-fill-color-blue')?.action).toEqual({
            kind: 'command',
            commandId: 'sheet.command.set-background-color',
            params: { value: '#3d85c6' },
        });
        expect(findMenuItem('format-text-color-reset')?.action).toEqual({
            kind: 'command',
            commandId: 'sheet.command.reset-range-text-color',
        });
        expect(findMenuItem('format-fill-color-reset')?.action).toEqual({
            kind: 'command',
            commandId: 'sheet.command.reset-background-color',
        });
    });
});

describe('function categories', () => {
    it('match the old Formulas tab categories', () => {
        expect(MENU_FUNCTION_CATEGORIES.map((category) => category.label)).toEqual([
            'Financial',
            'Logical',
            'Text',
            'Date & Time',
            'Lookup & Reference',
            'Math & Trig',
            'Statistical',
        ]);
    });

    it('every function is an uppercase name with an insert item', () => {
        for (const category of MENU_FUNCTION_CATEGORIES) {
            expect(category.functions.length).toBeGreaterThan(0);
            for (const name of category.functions) {
                expect(name).toMatch(/^[A-Z][A-Z0-9.]*$/);
                expect(findMenuItem(`insert-function-${name.toLowerCase()}`)?.action).toEqual({
                    kind: 'command',
                    commandId: 'formula-ui.operation.insert-function',
                    params: { value: name },
                });
            }
        }
    });

    it('no function appears in two categories (ids would collide)', () => {
        const names = MENU_FUNCTION_CATEGORIES.flatMap((category) => [...category.functions]);
        expect(new Set(names).size).toBe(names.length);
    });
});

describe('menuItems / findMenuItem', () => {
    it('menuItems flattens in menu order, submenus and swatches included', () => {
        const ids = menuItems().map((item) => item.id);
        expect(ids[0]).toBe('file-new');
        expect(ids[ids.length - 1]).toBe('help-about');
        // A nested item and a swatch are both reachable by id.
        expect(ids).toContain('insert-function-sum');
        expect(ids).toContain('format-fill-color-dark-red');
        expect(ids).toContain('format-fill-color-reset');
    });

    it('findMenuItem finds by id and misses cleanly', () => {
        expect(findMenuItem('tools-solver')?.label).toBe('Solver');
        expect(findMenuItem('no-such-item')).toBeUndefined();
        expect(findMenuItem('')).toBeUndefined();
        // Submenu triggers are not items.
        expect(findMenuItem('format-font')).toBeUndefined();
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
                    {
                        type: 'submenu',
                        id: 'fake-sub',
                        label: 'Sub',
                        entries: [
                            {
                                type: 'item',
                                id: 'fake-two',
                                label: 'Two',
                                action: { kind: 'shell', action: 'about' },
                            },
                        ],
                    },
                ],
            },
        ];
        expect(menuItems(model).map((item) => item.id)).toEqual(['fake-one', 'fake-two']);
        expect(findMenuItem('fake-two', model)?.label).toBe('Two');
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

describe('clampSubmenuPosition', () => {
    const viewport = { width: 1280, height: 800 };
    const menu = { width: 200, height: 240 };
    // A submenu trigger row inside a dropdown at x 100..320.
    const trigger = { left: 104, right: 316, top: 200, bottom: 230, width: 212, height: 30 };

    it('places the submenu beside its trigger, tops aligned, slight overlap', () => {
        expect(clampSubmenuPosition(trigger, menu, viewport, 8)).toEqual({ left: 312, top: 196 });
    });

    it('flips to the trigger left when the right side would overflow', () => {
        const nearRight = { ...trigger, left: 1000, right: 1212 };
        // Right would end at 1408 > 1272; left side fits.
        expect(clampSubmenuPosition(nearRight, menu, viewport, 8).left).toBe(1000 - 200 + 4);
    });

    it('clamps right when neither side fits', () => {
        const wide = { width: 1200, height: 240 };
        expect(clampSubmenuPosition(trigger, wide, viewport, 8).left).toBe(1280 - 1200 - 8);
    });

    it('clamps the top so a tall submenu stays in the viewport', () => {
        const low = { ...trigger, top: 700, bottom: 730 };
        expect(clampSubmenuPosition(low, menu, viewport, 8).top).toBe(800 - 240 - 8);
    });

    it('pins to the top margin when the submenu is taller than the viewport', () => {
        const tall = { width: 200, height: 900 };
        expect(clampSubmenuPosition(trigger, tall, viewport, 8).top).toBe(8);
    });

    it('never goes above the top margin for a trigger at the very top', () => {
        const high = { ...trigger, top: 4, bottom: 34 };
        expect(clampSubmenuPosition(high, menu, viewport, 8).top).toBe(8);
    });
});

/**
 * Model-integrity tests (Jeff, 2026-12-14: "create more unit tests and
 * make sure it works correctly"). The model is data the DOM builder
 * trusts blindly, so these pin the invariants a typo would break
 * silently: unique ids/labels, known action shapes, sane params,
 * bounded option lists, and no empty or over-deep submenus.
 */
describe('menu model integrity', () => {
    const items = menuItems(MENU_BAR_MODEL);

    it('has unique menu ids and labels, in Google Sheets order', () => {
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
        expect(new Set(MENU_BAR_MODEL.map((menu) => menu.label)).size).toBe(MENU_BAR_MODEL.length);
    });

    it('gives every item a unique id across the whole bar', () => {
        const ids = items.map((item) => item.id);
        expect(new Set(ids).size).toBe(ids.length);
    });

    it('gives every submenu a unique id that no item reuses', () => {
        const submenuIds = allEntries()
            .filter(({ entry }) => entry.type !== 'item' && entry.type !== 'separator')
            .map(({ entry }) => (entry as { id: string }).id);
        expect(new Set(submenuIds).size).toBe(submenuIds.length);
        for (const id of submenuIds) {
            expect(items.some((item) => item.id === id)).toBe(false);
        }
    });

    it('never repeats a label inside one menu or submenu', () => {
        const checkLabels = (entries: readonly MenuEntry[], where: string) => {
            const labels = entries
                .filter((entry) => entry.type !== 'separator')
                .map((entry) => (entry as { label: string }).label);
            expect(new Set(labels).size, where).toBe(labels.length);
            for (const entry of entries) {
                if (entry.type === 'submenu') {
                    checkLabels(entry.entries, `${where} > ${entry.label}`);
                }
            }
        };
        for (const menu of MENU_BAR_MODEL) {
            checkLabels(menu.entries, menu.label);
        }
    });

    it('keeps every submenu non-empty and at most two levels deep', () => {
        const walk = (entries: readonly MenuEntry[], depth: number) => {
            for (const entry of entries) {
                if (entry.type === 'submenu') {
                    expect(entry.entries.length).toBeGreaterThan(0);
                    expect(depth).toBeLessThan(2);
                    walk(entry.entries, depth + 1);
                }
            }
        };
        for (const menu of MENU_BAR_MODEL) {
            walk(menu.entries, 0);
        }
    });

    it('never starts or ends a menu with a separator, nor doubles one', () => {
        const checkSeparators = (entries: readonly MenuEntry[]) => {
            expect(entries[0]?.type).not.toBe('separator');
            expect(entries[entries.length - 1]?.type).not.toBe('separator');
            entries.forEach((entry, index) => {
                if (entry.type === 'separator') {
                    expect(entries[index + 1]?.type).not.toBe('separator');
                }
                if (entry.type === 'submenu') {
                    checkSeparators(entry.entries);
                }
            });
        };
        for (const menu of MENU_BAR_MODEL) {
            checkSeparators(menu.entries);
        }
    });

    it('resolves every item to a known action shape', () => {
        const shellActions = new Set([
            'new',
            'open',
            'download',
            'conditional-formatting',
            'data-bar',
            'icon-set',
            'solver',
            'about',
        ]);
        for (const item of items) {
            if (item.action.kind === 'shell') {
                expect(shellActions.has(item.action.action), item.id).toBe(true);
            } else if (item.action.kind === 'command') {
                expect(item.action.commandId, item.id).toMatch(
                    /^[a-z][a-z0-9-]*(\.[a-z][a-z0-9-]*)+$/,
                );
            } else {
                expect(item.action.kind).toBe('number-format');
                expect(
                    item.action.pattern === null || item.action.pattern.length > 0,
                    item.id,
                ).toBe(true);
            }
        }
    });

    it('uses only the original sprite icons, each at most once', () => {
        const icons = items.flatMap((item) => (item.icon === undefined ? [] : [item.icon]));
        expect(new Set(icons).size).toBe(icons.length);
        for (const icon of icons) {
            expect(['reset', 'open', 'download', 'solver']).toContain(icon);
        }
    });

    it('gives every command param a plain scalar value', () => {
        for (const item of items) {
            if (item.action.kind !== 'command' || item.action.params === undefined) {
                continue;
            }
            for (const [key, value] of Object.entries(item.action.params)) {
                expect(['string', 'number'], `${item.id}.${key}`).toContain(typeof value);
                if (typeof value === 'number') {
                    expect(Number.isFinite(value), `${item.id}.${key}`).toBe(true);
                }
                if (typeof value === 'string') {
                    expect(value.length, `${item.id}.${key}`).toBeGreaterThan(0);
                }
            }
        }
    });

    it('inserts exactly one row/column/sheet unit at a time', () => {
        for (const id of [
            'insert-row-above',
            'insert-row-below',
            'insert-column-left',
            'insert-column-right',
        ]) {
            const item = items.find((candidate) => candidate.id === id);
            expect(item?.action).toMatchObject({ kind: 'command', params: { value: 1 } });
        }
    });

    it('keeps alignment/wrap/rotation/border params inside Univer enums', () => {
        const paramsOf = (commandId: string) =>
            items
                .filter(
                    (item) => item.action.kind === 'command' && item.action.commandId === commandId,
                )
                .map((item) =>
                    item.action.kind === 'command' ? item.action.params?.value : undefined,
                );
        expect(new Set(paramsOf('sheet.command.set-horizontal-text-align'))).toEqual(
            new Set([1, 2, 3]),
        );
        expect(new Set(paramsOf('sheet.command.set-vertical-text-align'))).toEqual(
            new Set([1, 2, 3]),
        );
        expect(new Set(paramsOf('sheet.command.set-text-wrap'))).toEqual(new Set([1, 2, 3]));
        expect(new Set(paramsOf('sheet.command.set-text-rotation'))).toEqual(
            new Set([0, -45, 45, 'v', -90, 90]),
        );
        expect(new Set(paramsOf('sheet.command.set-border-position'))).toEqual(
            new Set(['all', 'outside', 'inside', 'top', 'bottom', 'left', 'right', 'none']),
        );
    });

    it('keeps zoom levels sorted, unique, and within sane bounds', () => {
        expect([...MENU_ZOOM_LEVELS]).toEqual([...MENU_ZOOM_LEVELS].sort((a, b) => a - b));
        expect(new Set(MENU_ZOOM_LEVELS).size).toBe(MENU_ZOOM_LEVELS.length);
        for (const level of MENU_ZOOM_LEVELS) {
            expect(level).toBeGreaterThanOrEqual(25);
            expect(level).toBeLessThanOrEqual(400);
        }
        expect(MENU_ZOOM_LEVELS).toContain(100);
    });

    it('keeps font sizes sorted, unique, and within sane bounds', () => {
        expect([...MENU_FONT_SIZES]).toEqual([...MENU_FONT_SIZES].sort((a, b) => a - b));
        expect(new Set(MENU_FONT_SIZES).size).toBe(MENU_FONT_SIZES.length);
        for (const size of MENU_FONT_SIZES) {
            expect(size).toBeGreaterThanOrEqual(6);
            expect(size).toBeLessThanOrEqual(96);
        }
        expect(MENU_FONT_SIZES).toContain(11);
    });

    it('lists distinct fonts, each wired to the family command', () => {
        expect(new Set(MENU_FONTS).size).toBe(MENU_FONTS.length);
        for (const font of MENU_FONTS) {
            const item = items.find((candidate) => candidate.label === font);
            expect(item?.action).toEqual({
                kind: 'command',
                commandId: 'sheet.command.set-range-font-family',
                params: { value: font },
            });
        }
    });

    it('gives every swatch a valid hex, a unique name, and a full grid', () => {
        expect(MENU_COLORS.length % MENU_COLOR_COLUMNS).toBe(0);
        expect(new Set(MENU_COLORS.map((color) => color.name)).size).toBe(MENU_COLORS.length);
        expect(new Set(MENU_COLORS.map((color) => color.value)).size).toBe(MENU_COLORS.length);
        for (const color of MENU_COLORS) {
            expect(color.value, color.name).toMatch(/^#[0-9a-f]{6}$/);
            expect(color.name.length).toBeGreaterThan(0);
        }
    });

    it('wires text/fill swatches and resets to opposite commands', () => {
        const byId = (id: string) => items.find((item) => item.id === id);
        expect(byId('format-text-color-reset')?.action).toEqual({
            kind: 'command',
            commandId: 'sheet.command.reset-range-text-color',
        });
        expect(byId('format-fill-color-reset')?.action).toEqual({
            kind: 'command',
            commandId: 'sheet.command.reset-background-color',
        });
        for (const color of MENU_COLORS) {
            const text = items.find(
                (item) =>
                    item.action.kind === 'command' &&
                    item.action.commandId === 'sheet.command.set-range-text-color' &&
                    item.action.params?.value === color.value,
            );
            const fill = items.find(
                (item) =>
                    item.action.kind === 'command' &&
                    item.action.commandId === 'sheet.command.set-background-color' &&
                    item.action.params?.value === color.value,
            );
            expect(text, `text ${color.name}`).toBeDefined();
            expect(fill, `fill ${color.name}`).toBeDefined();
        }
    });

    it('gives every function category distinct functions, none repeated bar-wide', () => {
        const all: string[] = [];
        for (const category of MENU_FUNCTION_CATEGORIES) {
            expect(category.functions.length, category.label).toBeGreaterThan(0);
            expect(new Set(category.functions).size).toBe(category.functions.length);
            all.push(...category.functions);
        }
        expect(new Set(all).size).toBe(all.length);
        for (const name of all) {
            expect(name).toMatch(/^[A-Z][A-Z0-9.]*$/);
            const item = items.find((candidate) => candidate.label === name);
            expect(item?.action).toEqual({
                kind: 'command',
                commandId: 'formula-ui.operation.insert-function',
                params: { value: name },
            });
        }
    });

    it('keeps number-format patterns non-empty with balanced quotes', () => {
        const patterns = items.flatMap((item) =>
            item.action.kind === 'number-format' && item.action.pattern !== null
                ? [item.action.pattern]
                : [],
        );
        expect(patterns.length).toBeGreaterThanOrEqual(7);
        for (const pattern of patterns) {
            expect(pattern.length).toBeGreaterThan(0);
            expect((pattern.match(/"/g) ?? []).length % 2).toBe(0);
        }
        // Exactly one General (null pattern) entry.
        expect(
            items.filter(
                (item) => item.action.kind === 'number-format' && item.action.pattern === null,
            ),
        ).toHaveLength(1);
    });

    it('finds nothing for unknown ids and everything for known ids', () => {
        expect(findMenuItem('no-such-item')).toBeUndefined();
        expect(findMenuItem('')).toBeUndefined();
        for (const item of items) {
            expect(findMenuItem(item.id)?.id).toBe(item.id);
        }
    });

    it('flattens empty and separator-only menus to no items', () => {
        const empty: MenuDefinition = { id: 'x', label: 'X', entries: [] };
        const separators: MenuDefinition = {
            id: 'y',
            label: 'Y',
            entries: [{ type: 'separator' }],
        };
        expect(menuItems([empty])).toEqual([]);
        expect(menuItems([separators])).toEqual([]);
    });

    it('flattens three-deep submenus in order', () => {
        const deep: MenuDefinition = {
            id: 'deep',
            label: 'Deep',
            entries: [
                {
                    type: 'submenu',
                    id: 'deep-a',
                    label: 'A',
                    entries: [
                        {
                            type: 'submenu',
                            id: 'deep-b',
                            label: 'B',
                            entries: [
                                {
                                    type: 'item',
                                    id: 'deep-c',
                                    label: 'C',
                                    action: { kind: 'shell', action: 'about' },
                                },
                            ],
                        },
                    ],
                },
            ],
        };
        expect(menuItems([deep]).map((item) => item.id)).toEqual(['deep-c']);
    });
});

describe('position clamps, boundaries', () => {
    it('clampMenuPosition handles a menu wider than the viewport', () => {
        const pos = clampMenuPosition(
            { left: 100, top: 20, bottom: 50, width: 60, height: 30 },
            { width: 500, height: 100 },
            { width: 320, height: 600 },
            8,
        );
        expect(pos.left).toBe(8);
    });

    it('clampMenuPosition handles a zero-size menu and trigger at origin', () => {
        const pos = clampMenuPosition(
            { left: 0, top: 0, bottom: 0, width: 0, height: 0 },
            { width: 0, height: 0 },
            { width: 800, height: 600 },
            8,
        );
        expect(pos.left).toBe(8);
        expect(pos.top).toBe(8);
    });

    it('clampSubmenuPosition flips left only when the right side overflows', () => {
        const fits = clampSubmenuPosition(
            { left: 100, right: 300, top: 100, bottom: 128, width: 200, height: 28 },
            { width: 200, height: 100 },
            { width: 1280, height: 800 },
            8,
        );
        // Right edge minus the 4px overlap.
        expect(fits.left).toBe(296);
        const flips = clampSubmenuPosition(
            { left: 1000, right: 1200, top: 100, bottom: 128, width: 200, height: 28 },
            { width: 200, height: 100 },
            { width: 1280, height: 800 },
            8,
        );
        expect(flips.left).toBe(804);
    });

    it('clampSubmenuPosition clamps a submenu taller than the viewport', () => {
        const pos = clampSubmenuPosition(
            { left: 100, right: 300, top: 400, bottom: 428, width: 200, height: 28 },
            { width: 200, height: 900 },
            { width: 1280, height: 800 },
            8,
        );
        expect(pos.top).toBe(8);
    });

    it('nextTriggerIndex wraps both ways and handles a single trigger', () => {
        expect(nextTriggerIndex(0, 1, 8)).toBe(1);
        expect(nextTriggerIndex(7, 1, 8)).toBe(0);
        expect(nextTriggerIndex(0, -1, 8)).toBe(7);
        expect(nextTriggerIndex(0, 1, 1)).toBe(0);
        expect(nextTriggerIndex(0, -1, 1)).toBe(0);
    });
});
