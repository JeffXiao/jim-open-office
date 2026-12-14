/**
 * The Google Sheets-style menu bar (File / Edit / View / Insert / Format /
 * Data / Tools / Help) in the app header.
 *
 * Why this module exists: Jeff asked for the Google Sheets arrangement —
 * title and account on the first header row, a menu bar on the second,
 * then one slim icon toolbar row (Univer's 'simple' ribbon), the formula
 * bar, and the grid. There is no ribbon tab strip (Home / Insert /
 * Formulas / Data / View): every function those tabs held lives here in
 * the menu bar, with submenus where Google Sheets has them, and the
 * frequent ones are also one click away on the toolbar row (see
 * curateSimpleToolbar in src/app.ts). The existing header icons keep
 * their meaning (New = the old Reset, Open, Download, Solver).
 *
 * Behaviour follows the Modern Web Guidance `app-menus` + `menu` guides:
 * - role="menubar" on the trigger container, triggers as direct children
 *   with role="menuitem", aria-haspopup="menu", aria-expanded; one tab
 *   stop (roving tabindex), ArrowLeft/Right move between triggers and
 *   preview the menu, ArrowDown enters at the first item, Home/End enter
 *   at the first/last, hover switches only while a menu is already open,
 *   Escape/Tab/outside-click close, and switching windows does not reopen
 *   the last menu (the blur/focus guard below).
 * - Each dropdown and submenu is a popover="auto" opened by an invoker
 *   (commandfor + command="toggle-popover"), with a nested
 *   focusgroup="menu nomemory" and the guide's keyboard fallback when
 *   native focusgroup is absent (Safari/Firefox at time of writing).
 *   Where invoker commands are absent, script toggles the popover instead.
 * - Submenus preview when their trigger is focused (immediately from the
 *   keyboard, after a short hover delay from the pointer), ArrowRight
 *   enters them, ArrowLeft/Escape close back to the trigger, and a
 *   safe-triangle bridge keeps diagonal pointer movement toward the
 *   submenu from closing it on the way (the menu guide's pattern).
 * - Positioning is CSS anchor positioning where supported (dropdowns
 *   below their trigger, submenus beside theirs, both flipping at the
 *   viewport edge); where it is not, script places them with the same
 *   geometry, clamped to the viewport — never the popover's default
 *   centred placement.
 *
 * The menu model (menus, items, submenus, swatches, command ids) is
 * plain data in MENU_BAR_MODEL so it can be unit-tested without a DOM.
 * Items run a shell action (the app's own handlers), execute a Univer
 * command by id through the executor the App passes in, or apply a
 * number-format pattern (the App builds the per-cell values Univer's
 * command needs). Every item is harness-verified against the served
 * build (tests/verify-menu-bar.mjs) — an item that cannot be made to
 * work does not ship.
 *
 * Deliberately absent:
 * - Data > "Split text to columns": Univer 1.5.2 ships only the command
 *   (sheet.command.split-text-to-columns), which needs a range and a
 *   delimiter as parameters — there is no dialog operation to open, so a
 *   menu item could only guess a delimiter and silently rewrite cells.
 * - Custom colour picking in the Text/Fill colour submenus: they carry a
 *   preset swatch grid (Jeff's practical scope); Univer's full colour
 *   pickers stay one click away on the toolbar row.
 */

/** Actions the shell/App handle itself, rather than Univer commands. */
export type MenuShellAction =
    | 'new'
    | 'open'
    | 'download'
    | 'solver'
    | 'conditional-formatting'
    | 'data-bar'
    | 'icon-set'
    | 'about';

/** What choosing a menu item does. */
export type MenuItemAction =
    | { kind: 'shell'; action: MenuShellAction }
    | { kind: 'command'; commandId: string; params?: Record<string, unknown> }
    /**
     * Apply a number-format pattern to the selection (null = General).
     * Not a plain command: Univer's numfmt command takes explicit
     * per-cell values, so the App builds them from the selection.
     */
    | { kind: 'number-format'; pattern: string | null };

/** A plain command row in a dropdown. */
export type MenuItem = {
    type: 'item';
    /** Stable id, rendered as data-menu-item-id (the harness clicks by it). */
    id: string;
    label: string;
    /** Sprite symbol name, only where the function already had an icon. */
    icon?: string;
    action: MenuItemAction;
};

/** One preset colour in a colour submenu's swatch grid. */
export type MenuSwatch = {
    /** Accessible name, e.g. 'Dark red' (the swatch itself is colour-only). */
    name: string;
    /** CSS colour applied to the selection, e.g. '#cc0000'. */
    value: string;
};

/** One row in a dropdown: an item, a submenu, a colour submenu, or a separator. */
export type MenuEntry =
    | MenuItem
    | {
          type: 'submenu';
          /** Stable id, rendered as data-menu-submenu-id. */
          id: string;
          label: string;
          entries: readonly MenuEntry[];
      }
    | {
          type: 'color-submenu';
          id: string;
          label: string;
          /** Command run with { value: colour } when a swatch is chosen. */
          commandId: string;
          /** Command run by the Reset row under the grid. */
          resetCommandId: string;
          colors: readonly MenuSwatch[];
      }
    | { type: 'separator' };

/** One top-level menu (File, Edit, …) and its dropdown entries. */
export type MenuDefinition = {
    id: string;
    label: string;
    entries: readonly MenuEntry[];
};

/**
 * The preset palette for the Text/Fill colour submenus: four rows of six
 * (greys, light, standard, dark), close to Google Sheets' standard
 * colours. Presets only — the toolbar's colour buttons keep Univer's
 * full pickers for anything custom.
 */
export const MENU_COLORS: readonly MenuSwatch[] = [
    { name: 'Black', value: '#000000' },
    { name: 'Charcoal', value: '#434343' },
    { name: 'Gray', value: '#666666' },
    { name: 'Silver', value: '#999999' },
    { name: 'Light gray', value: '#cccccc' },
    { name: 'White', value: '#ffffff' },
    { name: 'Light red', value: '#e06666' },
    { name: 'Light orange', value: '#f6b26b' },
    { name: 'Light yellow', value: '#ffd966' },
    { name: 'Light green', value: '#93c47d' },
    { name: 'Light blue', value: '#6fa8dc' },
    { name: 'Light purple', value: '#8e7cc3' },
    { name: 'Red', value: '#cc0000' },
    { name: 'Orange', value: '#e69138' },
    { name: 'Yellow', value: '#f1c232' },
    { name: 'Green', value: '#6aa84f' },
    { name: 'Blue', value: '#3d85c6' },
    { name: 'Purple', value: '#674ea7' },
    { name: 'Dark red', value: '#990000' },
    { name: 'Dark orange', value: '#b45f06' },
    { name: 'Dark yellow', value: '#bf9000' },
    { name: 'Dark green', value: '#38761d' },
    { name: 'Dark blue', value: '#0b5394' },
    { name: 'Dark purple', value: '#351c75' },
];

/** Swatches per grid row (the keyboard grid navigation steps by this). */
export const MENU_COLOR_COLUMNS = 6;

/** Common font families for Format > Font (the toolbar keeps Univer's full list). */
export const MENU_FONTS: readonly string[] = [
    'Arial',
    'Calibri',
    'Cambria',
    'Comic Sans MS',
    'Courier New',
    'Georgia',
    'Helvetica',
    'Impact',
    'Times New Roman',
    'Trebuchet MS',
    'Verdana',
];

/** Common font sizes for Format > Font size. */
export const MENU_FONT_SIZES: readonly number[] = [
    8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72,
];

/** Zoom levels for View > Zoom, in percent. */
export const MENU_ZOOM_LEVELS: readonly number[] = [50, 75, 90, 100, 125, 150, 200];

/**
 * Insert > Function categories and their common functions — the old
 * Formulas tab's categories, trimmed to the functions people reach for.
 * Choosing one runs Univer's insert-function operation, which starts
 * "=NAME(" in the cell editor exactly as the Formulas tab did. Every
 * name here is harness-verified to start its function; a name the
 * engine does not know would be removed, not shipped.
 */
export const MENU_FUNCTION_CATEGORIES: readonly {
    label: string;
    functions: readonly string[];
}[] = [
    { label: 'Financial', functions: ['PMT', 'FV', 'PV', 'NPV', 'IRR', 'RATE'] },
    { label: 'Logical', functions: ['IF', 'AND', 'OR', 'NOT', 'IFERROR', 'TRUE', 'FALSE'] },
    {
        label: 'Text',
        functions: ['CONCATENATE', 'LEFT', 'RIGHT', 'MID', 'LEN', 'UPPER', 'LOWER', 'TRIM', 'TEXT'],
    },
    { label: 'Date & Time', functions: ['TODAY', 'NOW', 'DATE', 'YEAR', 'MONTH', 'DAY', 'WEEKDAY'] },
    {
        label: 'Lookup & Reference',
        functions: ['VLOOKUP', 'HLOOKUP', 'INDEX', 'MATCH', 'INDIRECT', 'OFFSET'],
    },
    {
        label: 'Math & Trig',
        functions: ['SUM', 'SUMIF', 'SUMIFS', 'ROUND', 'ABS', 'SQRT', 'POWER', 'MOD', 'INT', 'SIN', 'COS', 'PI'],
    },
    {
        label: 'Statistical',
        functions: ['AVERAGE', 'COUNT', 'COUNTA', 'COUNTIF', 'MAX', 'MIN', 'MEDIAN', 'STDEV'],
    },
];

/** Slug for generated item ids: 'Dark red' → 'dark-red', 'Date & Time' → 'date-time'. */
function slug(text: string): string {
    return text
        .toLowerCase()
        .replace(/[^a-z0-9]+/g, '-')
        .replace(/^-|-$/g, '');
}

/** A command item (the common case) without repeating the action shape. */
function commandItem(
    id: string,
    label: string,
    commandId: string,
    params?: Record<string, unknown>,
): MenuItem {
    return {
        type: 'item',
        id,
        label,
        action: params === undefined ? { kind: 'command', commandId } : { kind: 'command', commandId, params },
    };
}

/**
 * The whole menu bar as data. Command ids and parameter values are
 * Univer 1.5.2's, verified against its installed bundles and the served
 * build (the harness clicks every item and asserts its effect):
 * - insert-row/column-before/after read params.value as the count and
 *   throw on undefined params, so the count (one row/column, like Google
 *   Sheets' Insert menu) is explicit.
 * - Cut/Copy/Paste are univer.command.* — the multi-implementation ids
 *   the sheet clipboard handlers register under (their command *names*
 *   are sheet.command.cut/copy/paste, which are not registered ids and
 *   throw when executed).
 * - Alignment/wrap/rotation/border values are Univer's enums
 *   (HorizontalAlign, VerticalAlign, WrapStrategy, BorderType), matching
 *   what the old Home tab's dropdowns sent.
 * - Conditional formatting, Data Bar, and Icon Set go through the shell:
 *   the panel operation needs an operator value (2 = view rules,
 *   7 = data-bar editor, 8 = icon-set editor), magic numbers that live,
 *   documented, in src/conditional-formatting.ts — the menu reuses that
 *   handler (and its failure status) rather than duplicating them here.
 * - Fullscreen is Univer's own toggle operation (the old View tab's
 *   button), so the menu and any future toolbar button stay in sync.
 */
export const MENU_BAR_MODEL: readonly MenuDefinition[] = [
    {
        id: 'file',
        label: 'File',
        entries: [
            // New is the old Reset button (blank workbook, with the save
            // prompt when the sheet has data), icon included.
            { type: 'item', id: 'file-new', label: 'New', icon: 'reset', action: { kind: 'shell', action: 'new' } },
            { type: 'item', id: 'file-open', label: 'Open…', icon: 'open', action: { kind: 'shell', action: 'open' } },
            { type: 'separator' },
            {
                type: 'item',
                id: 'file-download',
                label: 'Download (.xlsx)',
                icon: 'download',
                action: { kind: 'shell', action: 'download' },
            },
        ],
    },
    {
        id: 'edit',
        label: 'Edit',
        entries: [
            commandItem('edit-undo', 'Undo', 'univer.command.undo'),
            commandItem('edit-redo', 'Redo', 'univer.command.redo'),
            { type: 'separator' },
            commandItem('edit-cut', 'Cut', 'univer.command.cut'),
            commandItem('edit-copy', 'Copy', 'univer.command.copy'),
            commandItem('edit-paste', 'Paste', 'univer.command.paste'),
            {
                type: 'submenu',
                id: 'edit-paste-special',
                label: 'Paste special',
                entries: [
                    commandItem('edit-paste-values', 'Values only', 'sheet.command.paste-value'),
                    commandItem('edit-paste-format', 'Format only', 'sheet.command.paste-format'),
                    commandItem('edit-paste-formula', 'Formula only', 'sheet.command.paste-formula'),
                    commandItem(
                        'edit-paste-besides-border',
                        'Besides border',
                        'sheet.command.paste-besides-border',
                    ),
                ],
            },
            { type: 'separator' },
            // The old Home tab's format painter: copy the selection's
            // formatting, then click the target cells to apply it.
            commandItem('edit-format-painter', 'Format painter', 'ui.operation.activate-format-painter'),
            commandItem('edit-delete-values', 'Delete values', 'sheet.command.clear-selection-content'),
        ],
    },
    {
        id: 'view',
        label: 'View',
        entries: [
            commandItem('view-freeze-first-row', 'Freeze first row', 'sheet.command.set-first-row-frozen'),
            commandItem(
                'view-freeze-first-column',
                'Freeze first column',
                'sheet.command.set-first-column-frozen',
            ),
            commandItem('view-unfreeze', 'Unfreeze', 'sheet.command.cancel-frozen'),
            { type: 'separator' },
            commandItem('view-toggle-gridlines', 'Toggle gridlines', 'sheet.command.toggle-gridlines'),
            {
                type: 'submenu',
                id: 'view-zoom',
                label: 'Zoom',
                entries: MENU_ZOOM_LEVELS.map((level) =>
                    commandItem(`view-zoom-${level}`, `${level}%`, 'sheet.command.set-zoom-ratio-from-toolbar', {
                        value: level,
                    }),
                ),
            },
            { type: 'separator' },
            commandItem('view-fullscreen', 'Fullscreen', 'base-ui.operation.toggle-fullscreen'),
        ],
    },
    {
        id: 'insert',
        label: 'Insert',
        entries: [
            commandItem('insert-row-above', 'Row above', 'sheet.command.insert-row-before', { value: 1 }),
            commandItem('insert-row-below', 'Row below', 'sheet.command.insert-row-after', { value: 1 }),
            commandItem('insert-column-left', 'Column left', 'sheet.command.insert-col-before', { value: 1 }),
            commandItem('insert-column-right', 'Column right', 'sheet.command.insert-col-after', { value: 1 }),
            { type: 'separator' },
            commandItem('insert-new-sheet', 'New sheet', 'sheet.command.insert-sheet'),
            { type: 'separator' },
            {
                type: 'submenu',
                id: 'insert-function',
                label: 'Function',
                entries: MENU_FUNCTION_CATEGORIES.map((category) => ({
                    type: 'submenu' as const,
                    // 'category-' keeps these clear of function item ids:
                    // the Text category would otherwise collide with the
                    // TEXT function (both insert-function-text).
                    id: `insert-function-category-${slug(category.label)}`,
                    label: category.label,
                    entries: category.functions.map((name) =>
                        commandItem(
                            `insert-function-${name.toLowerCase()}`,
                            name,
                            'formula-ui.operation.insert-function',
                            { value: name },
                        ),
                    ),
                })),
            },
            { type: 'separator' },
            // The old Insert tab's only content: data bars and icon sets.
            // These open the rule editor for that type (the toolbar row
            // also carries their quick-preset dropdowns).
            { type: 'item', id: 'insert-data-bar', label: 'Data Bar', action: { kind: 'shell', action: 'data-bar' } },
            { type: 'item', id: 'insert-icon-set', label: 'Icon Set', action: { kind: 'shell', action: 'icon-set' } },
        ],
    },
    {
        id: 'format',
        label: 'Format',
        entries: [
            commandItem('format-bold', 'Bold', 'sheet.command.set-range-bold'),
            commandItem('format-italic', 'Italic', 'sheet.command.set-range-italic'),
            commandItem('format-underline', 'Underline', 'sheet.command.set-range-underline'),
            commandItem('format-strikethrough', 'Strikethrough', 'sheet.command.set-range-stroke'),
            { type: 'separator' },
            {
                type: 'submenu',
                id: 'format-font',
                label: 'Font',
                entries: MENU_FONTS.map((family) =>
                    commandItem(`format-font-${slug(family)}`, family, 'sheet.command.set-range-font-family', {
                        value: family,
                    }),
                ),
            },
            {
                type: 'submenu',
                id: 'format-font-size',
                label: 'Font size',
                entries: MENU_FONT_SIZES.map((size) =>
                    commandItem(`format-font-size-${size}`, String(size), 'sheet.command.set-range-fontsize', {
                        value: size,
                    }),
                ),
            },
            commandItem('format-font-increase', 'Increase font size', 'sheet.command.set-range-font-increase'),
            commandItem('format-font-decrease', 'Decrease font size', 'sheet.command.set-range-font-decrease'),
            { type: 'separator' },
            {
                type: 'color-submenu',
                id: 'format-text-color',
                label: 'Text color',
                commandId: 'sheet.command.set-range-text-color',
                resetCommandId: 'sheet.command.reset-range-text-color',
                colors: MENU_COLORS,
            },
            {
                type: 'color-submenu',
                id: 'format-fill-color',
                label: 'Fill color',
                commandId: 'sheet.command.set-background-color',
                resetCommandId: 'sheet.command.reset-background-color',
                colors: MENU_COLORS,
            },
            { type: 'separator' },
            {
                type: 'submenu',
                id: 'format-borders',
                label: 'Borders',
                entries: [
                    commandItem('format-border-all', 'All borders', 'sheet.command.set-border-position', {
                        value: 'all',
                    }),
                    commandItem('format-border-outside', 'Outside borders', 'sheet.command.set-border-position', {
                        value: 'outside',
                    }),
                    commandItem('format-border-inside', 'Inside borders', 'sheet.command.set-border-position', {
                        value: 'inside',
                    }),
                    commandItem('format-border-top', 'Top border', 'sheet.command.set-border-position', {
                        value: 'top',
                    }),
                    commandItem('format-border-bottom', 'Bottom border', 'sheet.command.set-border-position', {
                        value: 'bottom',
                    }),
                    commandItem('format-border-left', 'Left border', 'sheet.command.set-border-position', {
                        value: 'left',
                    }),
                    commandItem('format-border-right', 'Right border', 'sheet.command.set-border-position', {
                        value: 'right',
                    }),
                    commandItem('format-border-none', 'No border', 'sheet.command.set-border-position', {
                        value: 'none',
                    }),
                ],
            },
            {
                type: 'submenu',
                id: 'format-align-horizontal',
                label: 'Horizontal align',
                entries: [
                    commandItem('format-align-left', 'Left', 'sheet.command.set-horizontal-text-align', { value: 1 }),
                    commandItem('format-align-center', 'Center', 'sheet.command.set-horizontal-text-align', {
                        value: 2,
                    }),
                    commandItem('format-align-right', 'Right', 'sheet.command.set-horizontal-text-align', { value: 3 }),
                ],
            },
            {
                type: 'submenu',
                id: 'format-align-vertical',
                label: 'Vertical align',
                entries: [
                    commandItem('format-align-top', 'Top', 'sheet.command.set-vertical-text-align', { value: 1 }),
                    commandItem('format-align-middle', 'Middle', 'sheet.command.set-vertical-text-align', {
                        value: 2,
                    }),
                    commandItem('format-align-bottom', 'Bottom', 'sheet.command.set-vertical-text-align', { value: 3 }),
                ],
            },
            {
                type: 'submenu',
                id: 'format-text-wrap',
                label: 'Text wrap',
                entries: [
                    commandItem('format-wrap-overflow', 'Overflow', 'sheet.command.set-text-wrap', { value: 1 }),
                    commandItem('format-wrap-wrap', 'Wrap', 'sheet.command.set-text-wrap', { value: 3 }),
                    commandItem('format-wrap-clip', 'Clip', 'sheet.command.set-text-wrap', { value: 2 }),
                ],
            },
            {
                type: 'submenu',
                id: 'format-text-rotation',
                label: 'Text rotation',
                entries: [
                    commandItem('format-rotation-none', 'None', 'sheet.command.set-text-rotation', { value: 0 }),
                    commandItem('format-rotation-angle-up', 'Angle up', 'sheet.command.set-text-rotation', {
                        value: -45,
                    }),
                    commandItem('format-rotation-angle-down', 'Angle down', 'sheet.command.set-text-rotation', {
                        value: 45,
                    }),
                    commandItem('format-rotation-vertical', 'Vertical', 'sheet.command.set-text-rotation', {
                        value: 'v',
                    }),
                    commandItem('format-rotation-up', 'Rotation up', 'sheet.command.set-text-rotation', {
                        value: -90,
                    }),
                    commandItem('format-rotation-down', 'Rotation down', 'sheet.command.set-text-rotation', {
                        value: 90,
                    }),
                ],
            },
            {
                type: 'submenu',
                id: 'format-merge-cells',
                label: 'Merge cells',
                entries: [
                    commandItem('format-merge-all', 'Merge all', 'sheet.command.add-worksheet-merge-all'),
                    commandItem(
                        'format-merge-horizontal',
                        'Merge horizontally',
                        'sheet.command.add-worksheet-merge-horizontal',
                    ),
                    commandItem(
                        'format-merge-vertical',
                        'Merge vertically',
                        'sheet.command.add-worksheet-merge-vertical',
                    ),
                    commandItem('format-unmerge', 'Unmerge', 'sheet.command.remove-worksheet-merge'),
                ],
            },
            commandItem('format-shrink-to-fit', 'Shrink to fit', 'sheet.command.set-shrink-to-fit'),
            { type: 'separator' },
            {
                type: 'submenu',
                id: 'format-number-format',
                label: 'Number format',
                entries: [
                    {
                        type: 'item',
                        id: 'format-number-general',
                        label: 'General',
                        action: { kind: 'number-format', pattern: null },
                    },
                    {
                        type: 'item',
                        id: 'format-number-number',
                        label: 'Number',
                        action: { kind: 'number-format', pattern: '0.00' },
                    },
                    {
                        type: 'item',
                        id: 'format-number-percent',
                        label: 'Percent',
                        action: { kind: 'number-format', pattern: '0.00%' },
                    },
                    {
                        type: 'item',
                        id: 'format-number-currency',
                        label: 'Currency',
                        action: { kind: 'number-format', pattern: '"$"#,##0.00' },
                    },
                    {
                        type: 'item',
                        id: 'format-number-date',
                        label: 'Date',
                        action: { kind: 'number-format', pattern: 'yyyy-mm-dd' },
                    },
                    {
                        type: 'item',
                        id: 'format-number-time',
                        label: 'Time',
                        action: { kind: 'number-format', pattern: 'h:mm:ss' },
                    },
                    {
                        type: 'item',
                        id: 'format-number-scientific',
                        label: 'Scientific',
                        action: { kind: 'number-format', pattern: '0.00E+00' },
                    },
                    {
                        type: 'item',
                        id: 'format-number-text',
                        label: 'Text',
                        action: { kind: 'number-format', pattern: '@' },
                    },
                ],
            },
            commandItem('format-decimal-increase', 'Increase decimal places', 'sheet.command.numfmt.add.decimal.command'),
            commandItem(
                'format-decimal-decrease',
                'Decrease decimal places',
                'sheet.command.numfmt.subtract.decimal.command',
            ),
            { type: 'separator' },
            commandItem('format-clear-formatting', 'Clear formatting', 'sheet.command.clear-selection-format'),
        ],
    },
    {
        id: 'data',
        label: 'Data',
        entries: [
            {
                type: 'item',
                id: 'data-conditional-formatting',
                label: 'Conditional formatting',
                action: { kind: 'shell', action: 'conditional-formatting' },
            },
        ],
    },
    {
        id: 'tools',
        label: 'Tools',
        entries: [
            // The old Solver toolbar button, icon included.
            { type: 'item', id: 'tools-solver', label: 'Solver', icon: 'solver', action: { kind: 'shell', action: 'solver' } },
        ],
    },
    {
        id: 'help',
        label: 'Help',
        entries: [
            { type: 'item', id: 'help-about', label: 'About Open Sheet', action: { kind: 'shell', action: 'about' } },
        ],
    },
];

/**
 * Every choosable item in the model, in menu order: plain items at any
 * submenu depth, plus each colour submenu's swatches and Reset row as
 * items (their ids are generated from the submenu id). Separators and
 * submenu triggers are not items — choosing them runs nothing.
 */
export function menuItems(model: readonly MenuDefinition[] = MENU_BAR_MODEL): MenuItem[] {
    const items: MenuItem[] = [];
    const collect = (entries: readonly MenuEntry[]): void => {
        for (const entry of entries) {
            if (entry.type === 'item') {
                items.push(entry);
            } else if (entry.type === 'submenu') {
                collect(entry.entries);
            } else if (entry.type === 'color-submenu') {
                for (const color of entry.colors) {
                    items.push({
                        type: 'item',
                        id: `${entry.id}-${slug(color.name)}`,
                        label: color.name,
                        action: { kind: 'command', commandId: entry.commandId, params: { value: color.value } },
                    });
                }
                items.push({
                    type: 'item',
                    id: `${entry.id}-reset`,
                    label: 'Reset',
                    action: { kind: 'command', commandId: entry.resetCommandId },
                });
            }
        }
    };
    for (const menu of model) {
        collect(menu.entries);
    }
    return items;
}

/** The item with this id, or undefined when the model has no such item. */
export function findMenuItem(id: string, model: readonly MenuDefinition[] = MENU_BAR_MODEL): MenuItem | undefined {
    return menuItems(model).find((item) => item.id === id);
}

/**
 * The trigger index ArrowLeft/ArrowRight lands on: one step in the given
 * direction, wrapping at either end (the menubar is a ring, like a native
 * one). Pure, so the wrap is unit-tested without a DOM.
 */
export function nextTriggerIndex(current: number, direction: 1 | -1, count: number): number {
    if (count <= 0) {
        return 0;
    }
    return (current + direction + count) % count;
}

/** A rectangle in viewport coordinates (the subset positioning needs). */
export type MenuRect = { left: number; top: number; bottom: number; width: number; height: number };

/**
 * Where a dropdown goes when CSS anchor positioning is unavailable:
 * below its trigger, left edges aligned, clamped so the menu stays
 * inside the viewport (with a small margin), flipping above the trigger
 * when it would overflow the bottom and fits above. A menu wider or
 * taller than the viewport pins to the margin instead of going negative.
 * Pure, so every clamp/flip branch is unit-tested.
 */
export function clampMenuPosition(
    trigger: MenuRect,
    menu: { width: number; height: number },
    viewport: { width: number; height: number },
    margin: number,
): { left: number; top: number } {
    const maxLeft = Math.max(margin, viewport.width - menu.width - margin);
    const left = Math.min(Math.max(trigger.left, margin), maxLeft);
    let top = trigger.bottom;
    if (top + menu.height > viewport.height - margin) {
        const above = trigger.top - menu.height;
        // Flip only when the menu actually fits above; otherwise staying
        // below (and overflowing) at least keeps its top items reachable.
        if (above >= margin) {
            top = above;
        }
    }
    const maxTop = Math.max(margin, viewport.height - menu.height - margin);
    top = Math.min(Math.max(top, margin), maxTop);
    return { left, top };
}

/**
 * Where a submenu goes when CSS anchor positioning is unavailable:
 * beside its trigger (right side, tops aligned, overlapping the parent
 * menu by a few px so there is no dead gap for the pointer), flipping
 * to the trigger's left when the right side would overflow and the left
 * fits, and clamped vertically inside the viewport. Pure, like
 * clampMenuPosition, so every branch is unit-tested.
 */
export function clampSubmenuPosition(
    trigger: MenuRect & { right: number },
    menu: { width: number; height: number },
    viewport: { width: number; height: number },
    margin: number,
): { left: number; top: number } {
    // Overlap the parent menu slightly: a gap between trigger and
    // submenu is a strip where the pointer is over neither, which
    // native menus never have.
    const overlap = 4;
    let left = trigger.right - overlap;
    if (left + menu.width > viewport.width - margin) {
        const flipped = trigger.left - menu.width + overlap;
        if (flipped >= margin) {
            left = flipped;
        }
    }
    const maxLeft = Math.max(margin, viewport.width - menu.width - margin);
    left = Math.min(Math.max(left, margin), maxLeft);
    // Align the submenu's first item with its trigger: the menu padding
    // (0.25rem) sits above the first item, so start one padding higher.
    const maxTop = Math.max(margin, viewport.height - menu.height - margin);
    const top = Math.min(Math.max(trigger.top - overlap, margin), maxTop);
    return { left, top };
}

/** What the menu bar calls when an item is chosen. */
export type MenuBarHandlers = {
    /** A shell action (New, Open, Download, Solver, conditional formatting, About). */
    onShellAction: (action: MenuShellAction) => void;
    /** A Univer command, executed by the App through ICommandService. */
    onCommand: (commandId: string, params?: Record<string, unknown>) => void;
    /** A number-format pattern for the selection (null = General). */
    onNumberFormat: (pattern: string | null) => void;
};

/** Gap kept between a script-positioned menu and the viewport edge, in px. */
const MENU_VIEWPORT_MARGIN_PX = 8;

/**
 * How long after a menu opens an outside-focus event is ignored, in ms.
 * Univer grabs focus for its editor during startup (and occasionally
 * after workbook replacement); a menu Jeff opens in that window must not
 * instantly close when focus lands in the grid. The grace only covers
 * the focusin path: Tab, Escape, and outside click still close the menu
 * immediately through their own handlers, so nothing stays open that
 * the user asked to close.
 */
const MENU_FOCUS_GRACE_MS = 1000;

/**
 * Pointer hover delay before a submenu previews, in ms. Keyboard focus
 * previews immediately; a pointer merely crossing a submenu trigger on
 * its way to another item must not flash the submenu open.
 */
const SUBMENU_HOVER_DELAY_MS = 150;

/**
 * How long the safe-triangle bridge lives after the pointer stops
 * moving, in ms (menu guide): long enough to cross diagonally, short
 * enough that resting on a sibling item still switches to it.
 */
const SUBMENU_BRIDGE_REST_MS = 300;

/**
 * Build the menu bar inside `container` (which becomes the menubar) and
 * wire its behaviour. The container must be empty; the bar is built once
 * at startup and never rebuilt — the model is static, so there is no
 * re-render path to keep in sync.
 */
export function createMenuBar(container: HTMLElement, spriteUrl: string, handlers: MenuBarHandlers): void {
    container.setAttribute('role', 'menubar');
    container.setAttribute('aria-label', 'Spreadsheet commands');

    // Feature detection, per the guides: invokers and anchor positioning
    // are Baseline-new / limited, focusgroup is limited. Popover itself is
    // Baseline and assumed (Jeff's Safari/Chrome both have it); the
    // fallbacks below cover the three newer pieces.
    const hasInvokers = 'commandForElement' in HTMLButtonElement.prototype;
    const hasFocusGroup = 'focusGroup' in HTMLElement.prototype;
    const hasAnchorPositioning =
        typeof CSS !== 'undefined' && CSS.supports('position-area: block-end');

    // Top-level triggers (the menubar ring) and every menu popover with
    // its trigger — top dropdowns and submenus alike share the maps, so
    // open/close/position logic is written once for both.
    const triggers: HTMLButtonElement[] = [];
    const menuForTrigger = new Map<HTMLButtonElement, HTMLElement>();
    const triggerForMenu = new Map<HTMLElement, HTMLButtonElement>();

    /** A menu is open exactly when its popover is in the top layer. */
    const isOpen = (menu: HTMLElement): boolean => menu.matches(':popover-open');
    /**
     * The focusable rows of a menu — items, submenu triggers, swatches —
     * in order. Only the menu's OWN rows: a submenu's rows live inside
     * the parent popover's DOM subtree, so they are filtered out by
     * their nearest popover ancestor. Separators are <hr>, skipped.
     */
    const itemsOf = (menu: HTMLElement): HTMLButtonElement[] =>
        Array.from(menu.querySelectorAll<HTMLButtonElement>('button')).filter(
            (item) => !item.disabled && item.closest('[popover]') === menu,
        );
    /** True for a top-level dropdown (its trigger sits in the menubar). */
    const isTopMenu = (menu: HTMLElement): boolean => {
        const trigger = triggerForMenu.get(menu);
        return trigger !== undefined && triggers.includes(trigger);
    };
    /** The top-level trigger at the root of a menu's submenu chain. */
    const topTriggerOf = (menu: HTMLElement): HTMLButtonElement | undefined => {
        let current: HTMLElement | undefined = menu;
        while (current !== undefined) {
            const trigger = triggerForMenu.get(current);
            if (trigger === undefined) {
                return undefined;
            }
            if (triggers.includes(trigger)) {
                return trigger;
            }
            current = trigger.closest<HTMLElement>('[popover]') ?? undefined;
        }
        return undefined;
    };

    // Menus to enter when they open, and at which edge — keyboard opens
    // only. A pointer open leaves focus on the trigger, like Google
    // Sheets. The edge travels with the open because the popover toggle
    // event (where focus moves) is queued, not synchronous.
    const enterOnOpen = new WeakMap<HTMLElement, 'first' | 'last'>();
    // The trigger last pressed by a pointer, so the toggle handler knows
    // the open came from the mouse and focus should stay ringless there.
    let pointerTrigger: HTMLButtonElement | null = null;
    // Set while script moves focus because the pointer hovered a row, so
    // the focus handler knows to delay the submenu preview (crossing a
    // trigger must not flash it open); keyboard focus previews at once.
    let pointerFocus = false;
    // The pending hover preview, cancelled if focus leaves the trigger.
    let hoverPreviewTimer: number | undefined;
    // The pending submenu close after pointer focus moved to a sibling
    // row: delayed so diagonal movement into the submenu (which crosses
    // siblings) does not close it mid-path; entering the submenu or
    // focusing its trigger cancels it. Keyboard focus closes at once.
    let siblingCloseTimer: number | undefined;
    // Set on window blur, cleared a tick after window focus: returning to
    // the window refocuses the last trigger, and that focus must not
    // preview (reopen) its menu.
    let suppressPreview = false;
    // When the most recent menu opened (for the focus grace above).
    // Stamped synchronously on every open path, not only in the toggle
    // handler: the toggle event is queued, and Univer's editor focus
    // grab can land between the click that opens the menu and that
    // queued event — with the stamp still stale, the grace would not
    // apply and the menu would close under the user's pointer.
    let lastOpenedAt = 0;
    const recentlyOpened = (): boolean => Date.now() - lastOpenedAt < MENU_FOCUS_GRACE_MS;

    /** Move the single tab stop to this trigger (roving tabindex). */
    const setTabStop = (trigger: HTMLButtonElement): void => {
        for (const candidate of triggers) {
            candidate.tabIndex = candidate === trigger ? 0 : -1;
        }
    };

    /**
     * Close a menu and put focus back on its trigger first. Focusing
     * before hiding matters twice: focus never sits inside hidden
     * content, and the trigger's focus handler sees focus arriving from
     * inside its own menu, so it does not preview the menu straight back
     * open. Pointer activations restore without a focus ring.
     */
    const closeAndRestore = (menu: HTMLElement, fromPointer: boolean): void => {
        const trigger = triggerForMenu.get(menu);
        if (trigger !== undefined) {
            trigger.focus({ preventScroll: true, focusVisible: !fromPointer });
        }
        if (isOpen(menu)) {
            menu.hidePopover();
        }
    };

    /** Close every open menu (dropdowns and submenus) except, optionally, one chain. */
    const closeOthers = (except?: HTMLElement): void => {
        // Hiding a parent popover hides its nested submenus with it, so
        // closing the top dropdowns is enough; submenu popovers are
        // closed explicitly too in case one outlived its parent.
        for (const menu of triggerForMenu.keys()) {
            if (menu !== except && isOpen(menu) && (except === undefined || !menu.contains(except))) {
                menu.hidePopover();
            }
        }
    };

    /**
     * Close the open submenus of a menu other than the one belonging to
     * `exceptTrigger` — focusing a sibling row dismisses the previewed
     * submenu, like a native menu.
     */
    const closeSiblingSubmenus = (parentMenu: HTMLElement, exceptTrigger?: HTMLButtonElement): void => {
        for (const [menu, trigger] of triggerForMenu) {
            if (trigger === exceptTrigger || !isOpen(menu)) {
                continue;
            }
            if (trigger.closest('[popover]') === parentMenu) {
                menu.hidePopover();
            }
        }
    };

    /** Show a trigger's menu as a preview (focus stays on the trigger). */
    const preview = (trigger: HTMLButtonElement): void => {
        const menu = menuForTrigger.get(trigger);
        if (menu === undefined || isOpen(menu)) {
            return;
        }
        if (triggers.includes(trigger)) {
            closeOthers(menu);
        } else {
            const parentMenu = trigger.closest<HTMLElement>('[popover]');
            if (parentMenu !== null) {
                closeSiblingSubmenus(parentMenu, trigger);
            }
        }
        lastOpenedAt = Date.now();
        menu.showPopover({ source: trigger });
    };

    /**
     * ArrowLeft/Right between top triggers (and from inside an open
     * menu): close what is open, move the tab stop, focus the adjacent
     * trigger — its focus handler previews its menu. Left/Right never
     * land inside a menu, matching native menubars; ArrowDown then
     * enters.
     */
    const moveToTrigger = (from: HTMLButtonElement, direction: 1 | -1): void => {
        const index = triggers.indexOf(from);
        const next = triggers[nextTriggerIndex(index, direction, triggers.length)];
        closeOthers();
        setTabStop(next);
        next.focus({ preventScroll: true });
    };

    /** Focus the first (or last) row of a trigger's menu, opening it first if needed. */
    const enterMenu = (trigger: HTMLButtonElement, edge: 'first' | 'last'): void => {
        const menu = menuForTrigger.get(trigger);
        if (menu === undefined) {
            return;
        }
        if (!isOpen(menu)) {
            // Open through the same path a click uses, marked so the
            // toggle handler moves focus inside once it is open. (Focus
            // cannot move in the click/command event: the menu is not
            // open yet at that point, and the toggle event is queued.)
            enterOnOpen.set(menu, edge);
            trigger.click();
            return;
        }
        const items = itemsOf(menu);
        const target = edge === 'first' ? items[0] : items[items.length - 1];
        target?.focus({ preventScroll: true });
    };

    /** Run a chosen item: close the whole chain, restore focus, then act. */
    const activate = (item: HTMLButtonElement, fromPointer: boolean): void => {
        const definition = findMenuItem(item.dataset.menuItemId ?? '');
        const menu = item.closest<HTMLElement>('[popover]');
        const topTrigger = menu === null ? undefined : topTriggerOf(menu);
        // Focus back on the top trigger before hiding anything, so focus
        // never sits inside hidden content and the trigger's focus
        // handler (seeing focus arrive from inside its menu) does not
        // preview the menu straight back open.
        topTrigger?.focus({ preventScroll: true, focusVisible: !fromPointer });
        closeOthers();
        if (definition === undefined) {
            return;
        }
        // Act only after the menus are closed and focus restored, so a
        // dialog (Solver, reset prompt) or the file picker never opens
        // underneath a still-open popover.
        if (definition.action.kind === 'shell') {
            handlers.onShellAction(definition.action.action);
        } else if (definition.action.kind === 'number-format') {
            handlers.onNumberFormat(definition.action.pattern);
        } else {
            handlers.onCommand(definition.action.commandId, definition.action.params);
        }
    };

    // ---- Safe-triangle bridge (menu guide) ----
    // While a submenu is previewed, diagonal pointer movement from its
    // trigger toward the submenu crosses sibling rows; without help,
    // hovering a sibling would focus it and close the submenu mid-path.
    // The bridge is a clip-path triangle on the submenu's ::before from
    // the pointer's recent position to the submenu's near corners:
    // pointer events over it land on the submenu, not the sibling, and
    // the pointerover guard below skips focusing a row the bridge
    // covers. It fades after the pointer rests, so deliberately moving
    // to a sibling still switches.
    let bridgeMenu: HTMLElement | null = null;
    let bridgeTimer: number | undefined;
    const clearBridge = (): void => {
        if (bridgeMenu !== null) {
            bridgeMenu.style.removeProperty('--pointer-x');
            bridgeMenu.style.removeProperty('--pointer-y');
            bridgeMenu.classList.remove('menu-bar-bridge');
            bridgeMenu = null;
        }
        window.clearTimeout(bridgeTimer);
    };
    const updateBridge = (menu: HTMLElement, clientX: number, clientY: number): void => {
        const rect = menu.getBoundingClientRect();
        // Coordinates relative to the submenu box; the pointer is still
        // in the parent menu, so x is normally negative — clip-path
        // accepts that, and the triangle reaches back over the parent.
        menu.style.setProperty('--pointer-x', `${clientX - rect.left}px`);
        menu.style.setProperty('--pointer-y', `${clientY - rect.top}px`);
        menu.classList.add('menu-bar-bridge');
        bridgeMenu = menu;
        window.clearTimeout(bridgeTimer);
        bridgeTimer = window.setTimeout(clearBridge, SUBMENU_BRIDGE_REST_MS);
    };

    // ---- Build the DOM from the model. ----

    /** The fixed leading icon slot, so labels align with or without an icon. */
    const iconSlot = (icon: string | undefined): HTMLSpanElement => {
        const slot = document.createElement('span');
        slot.className = 'menu-bar-item-icon';
        slot.setAttribute('aria-hidden', 'true');
        if (icon !== undefined) {
            const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
            svg.setAttribute('aria-hidden', 'true');
            const use = document.createElementNS('http://www.w3.org/2000/svg', 'use');
            // The same sprite symbols the old toolbar buttons used — the
            // icons themselves are unchanged, only relocated.
            use.setAttribute('href', `${spriteUrl}#${icon}`);
            svg.append(use);
            slot.append(svg);
        }
        return slot;
    };

    /** A label span (textContent, never innerHTML — see the module doc). */
    const labelSpan = (text: string): HTMLSpanElement => {
        const label = document.createElement('span');
        label.className = 'menu-bar-item-label';
        label.textContent = text;
        return label;
    };

    /**
     * Wire one popover menu to its trigger: aria-expanded, script
     * positioning fallback, keyboard entry, pointer-open focus. Shared
     * by top dropdowns and submenus; `submenu` picks the geometry.
     */
    const wireMenu = (trigger: HTMLButtonElement, popover: HTMLElement, submenu: boolean): void => {
        menuForTrigger.set(trigger, popover);
        triggerForMenu.set(popover, trigger);
        // aria-expanded is set only here, in the toggle handler, so it
        // covers preview and open states alike and can never drift.
        popover.addEventListener('toggle', (event) => {
            const open = (event as ToggleEvent).newState === 'open';
            trigger.setAttribute('aria-expanded', open ? 'true' : 'false');
            if (!open) {
                if (bridgeMenu === popover) {
                    clearBridge();
                }
                return;
            }
            lastOpenedAt = Date.now();
            if (!hasAnchorPositioning) {
                // Script positioning fallback: below the trigger for a
                // dropdown, beside it for a submenu, clamped to the
                // viewport. left/top are genuinely dynamic values with
                // no class equivalent, so setProperty is the sanctioned
                // exception to the CSS-classes rule.
                const triggerRect = trigger.getBoundingClientRect();
                const menuSize = { width: popover.offsetWidth, height: popover.offsetHeight };
                const viewport = { width: window.innerWidth, height: window.innerHeight };
                const position = submenu
                    ? clampSubmenuPosition(triggerRect, menuSize, viewport, MENU_VIEWPORT_MARGIN_PX)
                    : clampMenuPosition(triggerRect, menuSize, viewport, MENU_VIEWPORT_MARGIN_PX);
                popover.style.setProperty('left', `${position.left}px`);
                popover.style.setProperty('top', `${position.top}px`);
            }
            const enterEdge = enterOnOpen.get(popover);
            if (enterEdge !== undefined) {
                enterOnOpen.delete(popover);
                const items = itemsOf(popover);
                const target = enterEdge === 'first' ? items[0] : items[items.length - 1];
                target?.focus({ preventScroll: true });
            } else if (pointerTrigger === trigger) {
                // Pointer open: focus stays on the trigger, without a
                // ring (pointerdown prevented the natural focus move, so
                // arrow keys still work from here).
                pointerTrigger = null;
                trigger.focus({ preventScroll: true, focusVisible: false });
            }
        });

        if (!hasFocusGroup) {
            // Keyboard fallback for the menu itself: Up/Down/Home/End over
            // this menu's own rows, wrapping. Capture phase +
            // stopImmediatePropagation so neither the parent menu's
            // fallback nor the bar-level handler double-handles a key.
            // (Swatch grids are excluded: their own grid handler below
            // owns the arrows there.)
            popover.addEventListener(
                'keydown',
                (event) => {
                    if (!['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(event.key)) {
                        return;
                    }
                    const target = event.target as HTMLElement;
                    if (target.closest('.menu-bar-swatch-grid') !== null) {
                        return;
                    }
                    if (
                        event.key === 'ArrowUp' &&
                        target.closest('button')?.dataset.menuItemId?.endsWith('-reset') === true &&
                        popover.querySelector('.menu-bar-swatch-grid') !== null
                    ) {
                        // The bar handler returns focus to the grid's
                        // last row; linear Up would land on the last
                        // swatch instead.
                        return;
                    }
                    if (target.closest('[popover]') !== popover) {
                        return;
                    }
                    const items = itemsOf(popover);
                    const current = items.indexOf(document.activeElement as HTMLButtonElement);
                    if (current < 0) {
                        return;
                    }
                    const next =
                        event.key === 'Home'
                            ? 0
                            : event.key === 'End'
                              ? items.length - 1
                              : nextTriggerIndex(current, event.key === 'ArrowUp' ? -1 : 1, items.length);
                    event.preventDefault();
                    event.stopImmediatePropagation();
                    items[next]?.focus({ preventScroll: true });
                },
                true,
            );
        }
    };

    /**
     * Build the rows of one menu into its focusgroup, recursing into
     * submenus. A submenu trigger is immediately followed by its popover
     * inside the parent focusgroup (the menu guide's shape: arrow keys
     * step over the popover, and no implicit aria-details is added).
     */
    const buildEntries = (group: HTMLElement, entries: readonly MenuEntry[]): void => {
        for (const entry of entries) {
            if (entry.type === 'separator') {
                // A native separator: not focusable, skipped by arrow keys.
                group.append(document.createElement('hr'));
                continue;
            }
            if (entry.type === 'item') {
                const item = document.createElement('button');
                item.type = 'button';
                item.className = 'menu-bar-item';
                item.dataset.menuItemId = entry.id;
                if (!hasFocusGroup) {
                    item.setAttribute('role', 'menuitem');
                }
                item.append(iconSlot(entry.icon), labelSpan(entry.label));
                group.append(item);
                continue;
            }
            // Submenu (plain or colour): a trigger row plus its popover.
            const trigger = document.createElement('button');
            trigger.type = 'button';
            trigger.id = `menu-trigger-${entry.id}`;
            trigger.className = 'menu-bar-item menu-bar-submenu-trigger';
            trigger.dataset.menuSubmenuId = entry.id;
            trigger.setAttribute('aria-haspopup', 'menu');
            trigger.setAttribute('aria-expanded', 'false');
            trigger.setAttribute('commandfor', `menu-${entry.id}`);
            trigger.setAttribute('command', 'toggle-popover');
            if (!hasFocusGroup) {
                trigger.setAttribute('role', 'menuitem');
            }
            const indicator = document.createElement('span');
            indicator.className = 'menu-bar-submenu-indicator';
            indicator.setAttribute('aria-hidden', 'true');
            indicator.textContent = '›';
            trigger.append(iconSlot(undefined), labelSpan(entry.label), indicator);

            const popover = document.createElement('div');
            popover.id = `menu-${entry.id}`;
            popover.className = 'menu-bar-menu menu-bar-submenu';
            popover.setAttribute('popover', 'auto');
            const subgroup = document.createElement('div');
            subgroup.setAttribute('focusgroup', 'menu nomemory');
            subgroup.setAttribute('aria-labelledby', trigger.id);
            if (!hasFocusGroup) {
                subgroup.setAttribute('role', 'menu');
            }

            if (entry.type === 'submenu') {
                buildEntries(subgroup, entry.entries);
            } else {
                // Colour submenu: a swatch grid plus a Reset row. Each
                // swatch is a real button with the colour as its
                // background (a dynamic value, set as a custom property)
                // and the colour name as its accessible label; the grid
                // handler below gives it arrow-key navigation.
                const grid = document.createElement('div');
                grid.className = 'menu-bar-swatch-grid';
                for (const color of entry.colors) {
                    const swatch = document.createElement('button');
                    swatch.type = 'button';
                    swatch.className = 'menu-bar-swatch';
                    swatch.dataset.menuItemId = `${entry.id}-${slug(color.name)}`;
                    swatch.setAttribute('aria-label', color.name);
                    swatch.title = color.name;
                    swatch.style.setProperty('--swatch', color.value);
                    if (!hasFocusGroup) {
                        swatch.setAttribute('role', 'menuitem');
                    }
                    grid.append(swatch);
                }
                const reset = document.createElement('button');
                reset.type = 'button';
                reset.className = 'menu-bar-item';
                reset.dataset.menuItemId = `${entry.id}-reset`;
                if (!hasFocusGroup) {
                    reset.setAttribute('role', 'menuitem');
                }
                reset.append(iconSlot(undefined), labelSpan('Reset'));
                subgroup.append(grid, document.createElement('hr'), reset);
            }

            popover.append(subgroup);
            group.append(trigger, popover);
            wireMenu(trigger, popover, true);
        }
    };

    for (const [menuIndex, menu] of MENU_BAR_MODEL.entries()) {
        const trigger = document.createElement('button');
        trigger.type = 'button';
        trigger.id = `menu-trigger-${menu.id}`;
        trigger.className = 'menu-bar-trigger';
        trigger.dataset.menuId = menu.id;
        trigger.setAttribute('role', 'menuitem');
        trigger.setAttribute('aria-haspopup', 'menu');
        trigger.setAttribute('aria-expanded', 'false');
        // The invoker wiring: the browser toggles the popover on click,
        // Enter, and Space, and keeps the trigger inside the popover's
        // light-dismiss group (clicking the open trigger closes it).
        trigger.setAttribute('commandfor', `menu-${menu.id}`);
        trigger.setAttribute('command', 'toggle-popover');
        trigger.tabIndex = menuIndex === 0 ? 0 : -1;
        trigger.textContent = menu.label;

        const popover = document.createElement('div');
        popover.id = `menu-${menu.id}`;
        popover.className = 'menu-bar-menu';
        popover.setAttribute('popover', 'auto');

        // The focusgroup is nested inside the popover, not on it:
        // Chromium drops focusgroup keyboard behaviour on the popover
        // element itself (per the menu guide).
        const group = document.createElement('div');
        group.setAttribute('focusgroup', 'menu nomemory');
        group.setAttribute('aria-labelledby', trigger.id);
        if (!hasFocusGroup) {
            // The fallback owns the roles native focusgroup would infer.
            group.setAttribute('role', 'menu');
        }
        buildEntries(group, menu.entries);

        popover.append(group);
        // Trigger immediately followed by its popover: browsers then add
        // no implicit aria-details relationship.
        container.append(trigger, popover);
        triggers.push(trigger);
        wireMenu(trigger, popover, false);
    }

    // ---- Pointer behaviour (delegated on the bar). ----

    // Pointerdown must not move focus: a click on a trigger toggles its
    // menu with focus handled by the toggle handler, and a click on an
    // item activates without first painting a focus ring on it.
    container.addEventListener('pointerdown', (event) => {
        const button = (event.target as HTMLElement).closest('button');
        if (button === null) {
            return;
        }
        event.preventDefault();
        if (menuForTrigger.has(button as HTMLButtonElement)) {
            pointerTrigger = button as HTMLButtonElement;
        }
    });

    // Hover switches top menus only while one is already open; with
    // nothing open, pointing at a trigger does nothing (plain hover
    // styling). Inside an open menu, hover follows focus so the
    // highlighted row and the focused row are always the same one —
    // except while the safe-triangle bridge covers the row under the
    // pointer, when the pointer is on its way to the submenu.
    container.addEventListener('pointerover', (event) => {
        const target = event.target as HTMLElement;
        const topTrigger = target.closest<HTMLButtonElement>('button[data-menu-id]');
        if (topTrigger !== null) {
            const anyOpen = triggers.some((trigger) => {
                const menu = menuForTrigger.get(trigger);
                return menu !== undefined && isOpen(menu);
            });
            const ownMenu = menuForTrigger.get(topTrigger);
            if (anyOpen && ownMenu !== undefined && !isOpen(ownMenu)) {
                closeOthers(ownMenu);
                // Focusing previews it (the focus handler below), without
                // a ring: the pointer, not the keyboard, moved here.
                pointerFocus = true;
                topTrigger.focus({ preventScroll: true, focusVisible: false });
                pointerFocus = false;
            }
            return;
        }
        const row = target.closest<HTMLButtonElement>('button[data-menu-item-id], button[data-menu-submenu-id]');
        if (row === null || document.activeElement === row) {
            return;
        }
        if (bridgeMenu !== null) {
            // The bridge (a clip-path triangle on the submenu's
            // ::before) may be what is actually under the pointer; a
            // pseudo-element hit-tests as its originating element, so
            // the submenu popover itself being under the pointer means
            // the pointer is crossing the bridge, and the sibling row
            // geometrically beneath it must not steal focus. (Rows
            // inside the submenu hit-test as themselves, not as the
            // popover, so they still focus normally.)
            const underPointer = document.elementFromPoint(event.clientX, event.clientY);
            if (underPointer === bridgeMenu && !bridgeMenu.contains(row)) {
                return;
            }
        }
        pointerFocus = true;
        row.focus({ preventScroll: true, focusVisible: false });
        pointerFocus = false;
    });

    // Track the pointer inside a menu that has a previewed submenu, so
    // the bridge triangle always starts from a recent pointer position.
    container.addEventListener('pointermove', (event) => {
        const target = event.target as HTMLElement;
        if (bridgeMenu !== null && bridgeMenu.contains(target)) {
            // The pointer reached the submenu: the bridge has done its
            // job and must not linger over the parent menu.
            clearBridge();
            return;
        }
        const parentMenu = target.closest<HTMLElement>('[popover]');
        if (parentMenu === null) {
            return;
        }
        // The open submenu of this menu, if any (its trigger is a row here).
        for (const [menu, trigger] of triggerForMenu) {
            if (isOpen(menu) && trigger.closest('[popover]') === parentMenu) {
                if (!menu.contains(target)) {
                    updateBridge(menu, event.clientX, event.clientY);
                }
                return;
            }
        }
    });

    container.addEventListener('click', (event) => {
        const button = (event.target as HTMLElement).closest('button');
        if (button === null) {
            return;
        }
        if (button.dataset.menuItemId !== undefined) {
            // event.detail === 0 means the click came from the keyboard
            // (Enter/Space), which keeps the focus ring on restore.
            activate(button as HTMLButtonElement, event.detail !== 0);
            return;
        }
        const trigger = button as HTMLButtonElement;
        const menu = menuForTrigger.get(trigger);
        if (menu === undefined) {
            return;
        }
        if (!hasInvokers) {
            // Invoker fallback: script toggles, and preventDefault keeps a
            // browser that does support invokers from toggling twice.
            event.preventDefault();
            if (isOpen(menu)) {
                closeAndRestore(menu, event.detail !== 0);
            } else {
                if (event.detail === 0 && triggers.includes(trigger) && !enterOnOpen.has(menu)) {
                    // Keyboard open of a top menu enters it; a submenu
                    // trigger's Enter/Space toggles its preview, and
                    // ArrowRight is the way in (the menu guide).
                    enterOnOpen.set(menu, 'first');
                }
                preview(trigger);
            }
            return;
        }
        // With invokers, the browser toggles natively. A keyboard press on
        // a closed top trigger should enter the menu once it opens, so
        // mark it now (the menu is still closed at click time; the toggle
        // happens as the click's default action). Enter/Space on a
        // previewed (open) menu closes it natively and keeps focus on
        // the trigger — that path needs no script at all.
        if (!isOpen(menu)) {
            // The invoker is about to open it as this click's default
            // action; stamp the grace window now, synchronously.
            lastOpenedAt = Date.now();
        }
        if (event.detail === 0 && triggers.includes(trigger) && !isOpen(menu) && !enterOnOpen.has(menu)) {
            enterOnOpen.set(menu, 'first');
        }
    });

    // ---- Focus behaviour. ----

    // Focusing a top trigger previews its menu — except when focus is
    // returning from inside its own menu (Escape, activation), from a
    // dialog the menu opened (Solver, the reset/open prompts: closing
    // the dialog returns focus to the trigger, and previewing then
    // would pop the menu back open uninvited — and make the next
    // trigger click toggle it closed instead of opening it), or from
    // another window (the blur guard), where previewing would reopen a
    // menu the user just closed or left.
    //
    // Focusing a row inside a menu previews its submenu (keyboard at
    // once, pointer after the hover delay) and dismisses any sibling
    // submenu preview.
    container.addEventListener('focusin', (event) => {
        const target = event.target as HTMLElement;
        window.clearTimeout(hoverPreviewTimer);
        if (triggers.includes(target as HTMLButtonElement)) {
            const trigger = target as HTMLButtonElement;
            setTabStop(trigger);
            if (suppressPreview) {
                return;
            }
            const menu = menuForTrigger.get(trigger);
            const from = event.relatedTarget as Node | null;
            if (menu !== undefined && from !== null && menu.contains(from)) {
                return;
            }
            if (from instanceof Element && from.closest('dialog') !== null) {
                return;
            }
            preview(trigger);
            return;
        }
        const parentMenu = target.closest<HTMLElement>('[popover]');
        if (parentMenu === null) {
            return;
        }
        const submenuTrigger =
            target instanceof HTMLButtonElement && menuForTrigger.has(target) ? target : undefined;
        window.clearTimeout(siblingCloseTimer);
        if (pointerFocus) {
            // Pointer crossed to a sibling row: it may be on its way
            // diagonally into the previewed submenu (the bridge covers
            // much of that path, but not every pixel), so give it a
            // beat before closing. Resting on the sibling still closes
            // (this timer, or the sibling's own preview).
            siblingCloseTimer = window.setTimeout(() => {
                // Except the row the pointer settled on: if it is a
                // submenu trigger, its own preview must survive.
                closeSiblingSubmenus(parentMenu, submenuTrigger);
            }, SUBMENU_BRIDGE_REST_MS);
        } else {
            closeSiblingSubmenus(parentMenu, submenuTrigger);
        }
        if (submenuTrigger === undefined) {
            return;
        }
        const from = event.relatedTarget as Node | null;
        const submenu = menuForTrigger.get(submenuTrigger);
        if (submenu !== undefined && from !== null && submenu.contains(from)) {
            // Focus returning from inside the submenu (ArrowLeft/Escape):
            // it was just closed on purpose — do not preview it back.
            return;
        }
        if (pointerFocus) {
            // Hover preview after a short delay, so crossing the trigger
            // on the way elsewhere does not flash the submenu open. The
            // timer is cleared by the next focusin, so leaving the
            // trigger cancels the preview.
            hoverPreviewTimer = window.setTimeout(() => {
                if (document.activeElement === submenuTrigger) {
                    preview(submenuTrigger);
                }
            }, SUBMENU_HOVER_DELAY_MS);
        } else {
            preview(submenuTrigger);
        }
    });

    // Focus leaving the bar entirely closes any preview/open menu. (Tab
    // from inside a menu is handled in keydown, which restores focus to
    // the trigger first so the Tab lands after the bar, not on <body>.)
    container.addEventListener('focusout', (event) => {
        if (recentlyOpened()) {
            return;
        }
        const to = event.relatedTarget as Node | null;
        if (to === null || !container.contains(to)) {
            closeOthers();
        }
    });

    // Focus landing anywhere outside the bar closes every menu — the
    // menubar counts as inside its own menu system, or Tab landing on a
    // trigger would close the menu it just previewed.
    document.addEventListener('focusin', (event) => {
        if (recentlyOpened()) {
            return;
        }
        if (!container.contains(event.target as Node)) {
            closeOthers();
        }
    });

    window.addEventListener('blur', () => {
        suppressPreview = true;
    });
    window.addEventListener('focus', () => {
        // Clear a tick later: the refocus of the last trigger happens as
        // part of the window regaining focus, and must still be ignored.
        window.setTimeout(() => {
            suppressPreview = false;
        }, 0);
    });

    // ---- Keyboard behaviour (delegated on the bar). ----

    // Swatch grid arrows, capture phase so they win over focusgroup's
    // linear Up/Down: Left/Right step within the row (Left from the
    // first column closes the submenu, like any submenu row; Right from
    // the last column stays), Up/Down step by a row (Down from the last
    // row lands on Reset, Up from Reset lands back on the grid's last
    // row — Reset is handled in the bar handler below, which sees it as
    // a plain row).
    container.addEventListener(
        'keydown',
        (event) => {
            const target = event.target as HTMLElement;
            const grid = target.closest<HTMLElement>('.menu-bar-swatch-grid');
            if (grid === null || !(target instanceof HTMLButtonElement)) {
                return;
            }
            const swatches = Array.from(grid.querySelectorAll<HTMLButtonElement>('button'));
            const current = swatches.indexOf(target);
            if (current < 0) {
                return;
            }
            const column = current % MENU_COLOR_COLUMNS;
            let next: number | undefined;
            if (event.key === 'ArrowRight') {
                next = column < MENU_COLOR_COLUMNS - 1 ? current + 1 : current;
            } else if (event.key === 'ArrowLeft') {
                if (column === 0) {
                    const menu = target.closest<HTMLElement>('[popover]');
                    if (menu !== null) {
                        event.preventDefault();
                        event.stopPropagation();
                        closeAndRestore(menu, false);
                    }
                    return;
                }
                next = current - 1;
            } else if (event.key === 'ArrowDown') {
                if (current + MENU_COLOR_COLUMNS < swatches.length) {
                    next = current + MENU_COLOR_COLUMNS;
                } else {
                    // Last row: Down moves to the Reset row under the grid.
                    const menu = target.closest<HTMLElement>('[popover]');
                    const reset = menu?.querySelector<HTMLButtonElement>(
                        'button[data-menu-item-id$="-reset"]',
                    );
                    if (reset !== null && reset !== undefined) {
                        event.preventDefault();
                        event.stopPropagation();
                        reset.focus({ preventScroll: true });
                    }
                    return;
                }
            } else if (event.key === 'ArrowUp') {
                next = current - MENU_COLOR_COLUMNS >= 0 ? current - MENU_COLOR_COLUMNS : current;
            } else if (event.key === 'Home') {
                next = 0;
            } else if (event.key === 'End') {
                next = swatches.length - 1;
            } else {
                return;
            }
            event.preventDefault();
            event.stopPropagation();
            swatches[next]?.focus({ preventScroll: true });
        },
        true,
    );

    container.addEventListener('keydown', (event) => {
        const target = event.target as HTMLElement;
        const topTrigger = triggers.includes(target as HTMLButtonElement)
            ? (target as HTMLButtonElement)
            : null;

        if (topTrigger !== null) {
            const menu = menuForTrigger.get(topTrigger);
            if (event.key === 'ArrowRight' || event.key === 'ArrowLeft') {
                event.preventDefault();
                moveToTrigger(topTrigger, event.key === 'ArrowRight' ? 1 : -1);
            } else if (event.key === 'ArrowDown') {
                event.preventDefault();
                enterMenu(topTrigger, 'first');
            } else if (event.key === 'ArrowUp' || event.key === 'End') {
                event.preventDefault();
                enterMenu(topTrigger, 'last');
            } else if (event.key === 'Home') {
                event.preventDefault();
                enterMenu(topTrigger, 'first');
            } else if (event.key === 'Escape' && menu !== undefined && isOpen(menu)) {
                event.preventDefault();
                menu.hidePopover();
            } else if (event.key === 'Tab' && menu !== undefined && isOpen(menu)) {
                // Leave the bar: close the preview, let the Tab proceed
                // from the trigger to whatever follows the bar.
                menu.hidePopover();
            }
            // Enter/Space are not intercepted: the invoker (or the click
            // fallback) toggles natively.
            return;
        }

        // Inside an open menu. The row may be a plain item, a swatch, or
        // a submenu trigger.
        const row = target.closest<HTMLButtonElement>(
            'button[data-menu-item-id], button[data-menu-submenu-id]',
        );
        if (row === null) {
            return;
        }
        const menu = row.closest<HTMLElement>('[popover]');
        if (menu === null) {
            return;
        }
        const submenu = menuForTrigger.get(row);
        const inTopMenu = isTopMenu(menu);

        if (event.key === 'ArrowRight') {
            event.preventDefault();
            if (submenu !== undefined) {
                // Enter the submenu at its first row.
                enterMenu(row, 'first');
            } else {
                // A plain row: switch to the next top menu as a preview,
                // closing the whole chain (native menubar behaviour).
                const owner = topTriggerOf(menu);
                if (owner !== undefined) {
                    moveToTrigger(owner, 1);
                }
            }
        } else if (event.key === 'ArrowLeft') {
            event.preventDefault();
            if (!inTopMenu) {
                // Back out of the submenu to its trigger.
                closeAndRestore(menu, false);
            } else {
                const owner = topTriggerOf(menu);
                if (owner !== undefined) {
                    moveToTrigger(owner, -1);
                }
            }
        } else if (event.key === 'Escape') {
            event.preventDefault();
            if (submenu !== undefined && isOpen(submenu) && document.activeElement === row) {
                // Escape on a submenu trigger closes only its preview.
                submenu.hidePopover();
            } else {
                closeAndRestore(menu, false);
            }
        } else if (event.key === 'Tab') {
            // Restore focus to the top trigger, then let the Tab proceed
            // from there: closing with focus still inside a popover
            // would drop focus to <body> and restart the tab order.
            const owner = topTriggerOf(menu);
            owner?.focus({ preventScroll: true });
            closeOthers();
        } else if (
            event.key === 'ArrowUp' &&
            row.dataset.menuItemId?.endsWith('-reset') === true &&
            menu.querySelector('.menu-bar-swatch-grid') !== null
        ) {
            // Up from a colour submenu's Reset row returns to the grid's
            // last row (the grid handler owns Down into Reset).
            event.preventDefault();
            const swatches = menu.querySelectorAll<HTMLButtonElement>('.menu-bar-swatch-grid button');
            swatches[swatches.length - MENU_COLOR_COLUMNS]?.focus({ preventScroll: true });
        }
        // ArrowUp/Down/Home/End belong to focusgroup (or its fallback);
        // Enter/Space activate through the native button click.
    });
}
