/**
 * The Google Sheets-style menu bar (File / Edit / View / Insert / Format /
 * Data / Tools / Help) in the app header, above Univer's ribbon.
 *
 * Why this module exists: the header used to be one row of toolbar buttons
 * (Open / Export .xlsx / Reset / Solver) beside the title. Jeff asked for
 * the Google Sheets arrangement instead — title and account on the first
 * row, a menu bar on the second, with the functions grouped into menus and
 * their existing icons unchanged. The ribbon below is Univer's and is not
 * touched; the menu bar is ours, so it follows the Modern Web Guidance
 * `app-menus` + `menu` guides:
 *
 * - role="menubar" on the trigger container, triggers as direct children
 *   with role="menuitem", aria-haspopup="menu", aria-expanded; one tab stop
 *   (roving tabindex), ArrowLeft/Right move between triggers and preview
 *   the menu, ArrowDown enters at the first item, Home/End enter at the
 *   first/last, hover switches only while a menu is already open,
 *   Escape/Tab/outside-click close, and switching windows does not reopen
 *   the last menu (the blur/focus guard below).
 * - Each dropdown is a popover="auto" opened by an invoker
 *   (commandfor + command="toggle-popover"), with a nested
 *   focusgroup="menu nomemory" and the guide's keyboard fallback when
 *   native focusgroup is absent (Safari/Firefox at time of writing).
 *   Where invoker commands are absent, script toggles the popover instead.
 * - Positioning is CSS anchor positioning where supported; where it is
 *   not, script places the menu below its trigger, clamped to the
 *   viewport — never the popover's default centred placement.
 *
 * The menu model (menus, items, separators, icons, command ids) is plain
 * data in MENU_BAR_MODEL so it can be unit-tested without a DOM. Items
 * either run a shell action (the app's own handlers: New, Open, Download,
 * Solver, conditional formatting, About) or execute a Univer command by
 * id through the executor the App passes in.
 *
 * Two items from the original plan are deliberately absent:
 * - Data > "Split text to columns": Univer 1.5.2 ships only the command
 *   (sheet.command.split-text-to-columns), which needs a range and a
 *   delimiter as parameters — there is no dialog operation to open, so a
 *   menu item could only guess a delimiter and silently rewrite cells.
 *   It is omitted rather than shipped half-working.
 * - (Paste is present: it verifies against the real clipboard in the
 *   harness; see tests/verify-menu-bar.mjs.)
 */

/** Actions the shell/App handle itself, rather than Univer commands. */
export type MenuShellAction =
    | 'new'
    | 'open'
    | 'download'
    | 'solver'
    | 'conditional-formatting'
    | 'about';

/** What choosing a menu item does. */
export type MenuItemAction =
    | { kind: 'shell'; action: MenuShellAction }
    | { kind: 'command'; commandId: string; params?: Record<string, unknown> };

/** One row in a dropdown: a command item, or a separator between groups. */
export type MenuEntry =
    | {
          type: 'item';
          /** Stable id, rendered as data-menu-item-id (the harness clicks by it). */
          id: string;
          label: string;
          /** Sprite symbol name, only where the function already had an icon. */
          icon?: string;
          action: MenuItemAction;
      }
    | { type: 'separator' };

/** One top-level menu (File, Edit, …) and its dropdown entries. */
export type MenuDefinition = {
    id: string;
    label: string;
    entries: readonly MenuEntry[];
};

/**
 * The whole menu bar as data. Command ids are Univer 1.5.2's; the ones
 * that need parameters carry them here, because executing them bare does
 * not fail politely:
 * - insert-row/column-before/after read params.value as the count and
 *   throw on undefined params, so the count (one row/column, like Google
 *   Sheets' Insert menu) is explicit.
 * - Cut/Copy/Paste are univer.command.* — the multi-implementation ids
 *   the sheet clipboard handlers register under (their command *names*
 *   are sheet.command.cut/copy/paste, which are not registered ids and
 *   throw when executed; verified against the served build).
 * - Conditional formatting goes through the shell instead: the panel
 *   operation needs { value: 2 } ("view rules"), a magic number that
 *   already lives, documented, in src/conditional-formatting.ts — the
 *   menu reuses that handler (and its failure status) rather than
 *   duplicating the number here.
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
            { type: 'item', id: 'edit-undo', label: 'Undo', action: { kind: 'command', commandId: 'univer.command.undo' } },
            { type: 'item', id: 'edit-redo', label: 'Redo', action: { kind: 'command', commandId: 'univer.command.redo' } },
            { type: 'separator' },
            { type: 'item', id: 'edit-cut', label: 'Cut', action: { kind: 'command', commandId: 'univer.command.cut' } },
            { type: 'item', id: 'edit-copy', label: 'Copy', action: { kind: 'command', commandId: 'univer.command.copy' } },
            { type: 'item', id: 'edit-paste', label: 'Paste', action: { kind: 'command', commandId: 'univer.command.paste' } },
            { type: 'separator' },
            {
                type: 'item',
                id: 'edit-delete-values',
                label: 'Delete values',
                action: { kind: 'command', commandId: 'sheet.command.clear-selection-content' },
            },
        ],
    },
    {
        id: 'view',
        label: 'View',
        entries: [
            {
                type: 'item',
                id: 'view-freeze-first-row',
                label: 'Freeze first row',
                action: { kind: 'command', commandId: 'sheet.command.set-first-row-frozen' },
            },
            {
                type: 'item',
                id: 'view-freeze-first-column',
                label: 'Freeze first column',
                action: { kind: 'command', commandId: 'sheet.command.set-first-column-frozen' },
            },
            {
                type: 'item',
                id: 'view-unfreeze',
                label: 'Unfreeze',
                action: { kind: 'command', commandId: 'sheet.command.cancel-frozen' },
            },
            { type: 'separator' },
            {
                type: 'item',
                id: 'view-toggle-gridlines',
                label: 'Toggle gridlines',
                action: { kind: 'command', commandId: 'sheet.command.toggle-gridlines' },
            },
        ],
    },
    {
        id: 'insert',
        label: 'Insert',
        entries: [
            {
                type: 'item',
                id: 'insert-row-above',
                label: 'Row above',
                action: { kind: 'command', commandId: 'sheet.command.insert-row-before', params: { value: 1 } },
            },
            {
                type: 'item',
                id: 'insert-row-below',
                label: 'Row below',
                action: { kind: 'command', commandId: 'sheet.command.insert-row-after', params: { value: 1 } },
            },
            {
                type: 'item',
                id: 'insert-column-left',
                label: 'Column left',
                action: { kind: 'command', commandId: 'sheet.command.insert-col-before', params: { value: 1 } },
            },
            {
                type: 'item',
                id: 'insert-column-right',
                label: 'Column right',
                action: { kind: 'command', commandId: 'sheet.command.insert-col-after', params: { value: 1 } },
            },
            { type: 'separator' },
            {
                type: 'item',
                id: 'insert-new-sheet',
                label: 'New sheet',
                action: { kind: 'command', commandId: 'sheet.command.insert-sheet' },
            },
        ],
    },
    {
        id: 'format',
        label: 'Format',
        entries: [
            { type: 'item', id: 'format-bold', label: 'Bold', action: { kind: 'command', commandId: 'sheet.command.set-range-bold' } },
            {
                type: 'item',
                id: 'format-italic',
                label: 'Italic',
                action: { kind: 'command', commandId: 'sheet.command.set-range-italic' },
            },
            {
                type: 'item',
                id: 'format-underline',
                label: 'Underline',
                action: { kind: 'command', commandId: 'sheet.command.set-range-underline' },
            },
            {
                type: 'item',
                id: 'format-strikethrough',
                label: 'Strikethrough',
                action: { kind: 'command', commandId: 'sheet.command.set-range-stroke' },
            },
            { type: 'separator' },
            {
                type: 'item',
                id: 'format-clear-formatting',
                label: 'Clear formatting',
                action: { kind: 'command', commandId: 'sheet.command.clear-selection-format' },
            },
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

/** Every item entry in the model, in menu order (separators skipped). */
export function menuItems(model: readonly MenuDefinition[] = MENU_BAR_MODEL): Extract<MenuEntry, { type: 'item' }>[] {
    const items: Extract<MenuEntry, { type: 'item' }>[] = [];
    for (const menu of model) {
        for (const entry of menu.entries) {
            if (entry.type === 'item') {
                items.push(entry);
            }
        }
    }
    return items;
}

/** The item with this id, or undefined when the model has no such item. */
export function findMenuItem(
    id: string,
    model: readonly MenuDefinition[] = MENU_BAR_MODEL,
): Extract<MenuEntry, { type: 'item' }> | undefined {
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

/** What the menu bar calls when an item is chosen. */
export type MenuBarHandlers = {
    /** A shell action (New, Open, Download, Solver, conditional formatting, About). */
    onShellAction: (action: MenuShellAction) => void;
    /** A Univer command, executed by the App through ICommandService. */
    onCommand: (commandId: string, params?: Record<string, unknown>) => void;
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

    const triggers: HTMLButtonElement[] = [];
    const menuForTrigger = new Map<HTMLButtonElement, HTMLElement>();
    const triggerForMenu = new Map<HTMLElement, HTMLButtonElement>();

    /** A menu is open exactly when its popover is in the top layer. */
    const isOpen = (menu: HTMLElement): boolean => menu.matches(':popover-open');
    /** The enabled items of a menu, in order (separators are <hr>, skipped). */
    const itemsOf = (menu: HTMLElement): HTMLButtonElement[] =>
        Array.from(menu.querySelectorAll<HTMLButtonElement>('button[data-menu-item-id]')).filter(
            (item) => !item.disabled,
        );

    // Menus to enter when they open, and at which edge — keyboard opens
    // only. A pointer open leaves focus on the trigger, like Google
    // Sheets. The edge travels with the open because the popover toggle
    // event (where focus moves) is queued, not synchronous.
    const enterOnOpen = new WeakMap<HTMLElement, 'first' | 'last'>();
    // The trigger last pressed by a pointer, so the toggle handler knows
    // the open came from the mouse and focus should stay ringless there.
    let pointerTrigger: HTMLButtonElement | null = null;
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

    /** Close every open menu except, optionally, one. */
    const closeOthers = (except?: HTMLElement): void => {
        for (const menu of triggerForMenu.keys()) {
            if (menu !== except && isOpen(menu)) {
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
        closeOthers(menu);
        lastOpenedAt = Date.now();
        menu.showPopover({ source: trigger });
    };

    /**
     * ArrowLeft/Right between triggers (and from inside an open menu):
     * close what is open, move the tab stop, focus the adjacent trigger —
     * its focus handler previews its menu. Left/Right never land inside a
     * menu, matching native menubars; ArrowDown then enters.
     */
    const moveToTrigger = (from: HTMLButtonElement, direction: 1 | -1): void => {
        const index = triggers.indexOf(from);
        const next = triggers[nextTriggerIndex(index, direction, triggers.length)];
        closeOthers();
        setTabStop(next);
        next.focus({ preventScroll: true });
    };

    /** Focus the first (or last) item of a menu, opening it first if needed. */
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

    /** Run a chosen item: close its menu, restore focus, then act. */
    const activate = (item: HTMLButtonElement, fromPointer: boolean): void => {
        const definition = findMenuItem(item.dataset.menuItemId ?? '');
        const menu = item.closest<HTMLElement>('[popover]');
        if (menu !== null) {
            closeAndRestore(menu, fromPointer);
        }
        if (definition === undefined) {
            return;
        }
        // Act only after the menu is closed and focus restored, so a
        // dialog (Solver, reset prompt) or the file picker never opens
        // underneath a still-open popover.
        if (definition.action.kind === 'shell') {
            handlers.onShellAction(definition.action.action);
        } else {
            handlers.onCommand(definition.action.commandId, definition.action.params);
        }
    };

    // ---- Build the DOM from the model. ----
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

        for (const entry of menu.entries) {
            if (entry.type === 'separator') {
                // A native separator: not focusable, skipped by arrow keys.
                group.append(document.createElement('hr'));
                continue;
            }
            const item = document.createElement('button');
            item.type = 'button';
            item.className = 'menu-bar-item';
            item.dataset.menuItemId = entry.id;
            if (!hasFocusGroup) {
                item.setAttribute('role', 'menuitem');
            }
            // A fixed-size leading slot keeps labels aligned whether or
            // not the item carries one of the existing icons.
            const iconSlot = document.createElement('span');
            iconSlot.className = 'menu-bar-item-icon';
            iconSlot.setAttribute('aria-hidden', 'true');
            if (entry.icon !== undefined) {
                const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
                svg.setAttribute('aria-hidden', 'true');
                const use = document.createElementNS('http://www.w3.org/2000/svg', 'use');
                // The same sprite symbols the old toolbar buttons used —
                // the icons themselves are unchanged, only relocated.
                use.setAttribute('href', `${spriteUrl}#${entry.icon}`);
                svg.append(use);
                iconSlot.append(svg);
            }
            const label = document.createElement('span');
            // textContent, never innerHTML: labels are our constants, but
            // the rule costs nothing and keeps the injection path closed.
            label.textContent = entry.label;
            item.append(iconSlot, label);
            group.append(item);
        }

        popover.append(group);
        // Trigger immediately followed by its popover: browsers then add
        // no implicit aria-details relationship.
        container.append(trigger, popover);
        triggers.push(trigger);
        menuForTrigger.set(trigger, popover);
        triggerForMenu.set(popover, trigger);

        // aria-expanded is set only here, in the toggle handler, so it
        // covers preview and open states alike and can never drift.
        popover.addEventListener('toggle', (event) => {
            const open = (event as ToggleEvent).newState === 'open';
            trigger.setAttribute('aria-expanded', open ? 'true' : 'false');
            if (!open) {
                return;
            }
            lastOpenedAt = Date.now();
            if (!hasAnchorPositioning) {
                // Script positioning fallback: below the trigger, clamped
                // to the viewport. left/top are genuinely dynamic values
                // with no class equivalent, so setProperty is the
                // sanctioned exception to the CSS-classes rule.
                const triggerRect = trigger.getBoundingClientRect();
                const position = clampMenuPosition(
                    triggerRect,
                    { width: popover.offsetWidth, height: popover.offsetHeight },
                    { width: window.innerWidth, height: window.innerHeight },
                    MENU_VIEWPORT_MARGIN_PX,
                );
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
            // this menu's own items, wrapping. Capture phase +
            // stopImmediatePropagation so the bar-level handler below
            // never double-handles a key.
            group.addEventListener(
                'keydown',
                (event) => {
                    if (!['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(event.key)) {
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
        if (triggers.includes(button as HTMLButtonElement)) {
            pointerTrigger = button as HTMLButtonElement;
        }
    });

    // Hover switches menus only while one is already open; with nothing
    // open, pointing at a trigger does nothing (plain hover styling).
    container.addEventListener('pointerover', (event) => {
        const trigger = (event.target as HTMLElement).closest<HTMLButtonElement>(
            'button[data-menu-id]',
        );
        if (trigger !== null) {
            const anyOpen = [...triggerForMenu.keys()].some(isOpen);
            const ownMenu = menuForTrigger.get(trigger);
            if (anyOpen && ownMenu !== undefined && !isOpen(ownMenu)) {
                closeOthers(ownMenu);
                // Focusing previews it (the focus handler below), without
                // a ring: the pointer, not the keyboard, moved here.
                trigger.focus({ preventScroll: true, focusVisible: false });
            }
            return;
        }
        // Hover follows focus inside an open menu, so the highlighted
        // item and the focused item are always the same one.
        const item = (event.target as HTMLElement).closest<HTMLButtonElement>(
            'button[data-menu-item-id]',
        );
        if (item !== null && document.activeElement !== item) {
            item.focus({ preventScroll: true, focusVisible: false });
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
        if (!triggers.includes(trigger)) {
            return;
        }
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
                if (event.detail === 0 && !enterOnOpen.has(menu)) {
                    // Keyboard open enters the menu; pointer open does not.
                    enterOnOpen.set(menu, 'first');
                }
                preview(trigger);
            }
            return;
        }
        // With invokers, the browser toggles natively. A keyboard press on
        // a closed trigger should enter the menu once it opens, so mark
        // it now (the menu is still closed at click time; the toggle
        // happens as the click's default action). Enter/Space on a
        // previewed (open) menu closes it natively and keeps focus on
        // the trigger — that path needs no script at all.
        if (!isOpen(menu)) {
            // The invoker is about to open it as this click's default
            // action; stamp the grace window now, synchronously.
            lastOpenedAt = Date.now();
        }
        if (event.detail === 0 && !isOpen(menu) && !enterOnOpen.has(menu)) {
            enterOnOpen.set(menu, 'first');
        }
    });

    // ---- Focus behaviour. ----

    // Focusing a trigger previews its menu — except when focus is
    // returning from inside its own menu (Escape, activation), from a
    // dialog the menu opened (Solver, the reset/open prompts: closing
    // the dialog returns focus to the trigger, and previewing then
    // would pop the menu back open uninvited — and make the next
    // trigger click toggle it closed instead of opening it), or from
    // another window (the blur guard), where previewing would reopen a
    // menu the user just closed or left.
    container.addEventListener('focusin', (event) => {
        const trigger = event.target as HTMLElement;
        if (!triggers.includes(trigger as HTMLButtonElement)) {
            return;
        }
        setTabStop(trigger as HTMLButtonElement);
        if (suppressPreview) {
            return;
        }
        const menu = menuForTrigger.get(trigger as HTMLButtonElement);
        const from = event.relatedTarget as Node | null;
        if (menu !== undefined && from !== null && menu.contains(from)) {
            return;
        }
        if (from instanceof Element && from.closest('dialog') !== null) {
            return;
        }
        preview(trigger as HTMLButtonElement);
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
    container.addEventListener('keydown', (event) => {
        const target = event.target as HTMLElement;
        const trigger = triggers.includes(target as HTMLButtonElement)
            ? (target as HTMLButtonElement)
            : null;

        if (trigger !== null) {
            const menu = menuForTrigger.get(trigger);
            if (event.key === 'ArrowRight' || event.key === 'ArrowLeft') {
                event.preventDefault();
                moveToTrigger(trigger, event.key === 'ArrowRight' ? 1 : -1);
            } else if (event.key === 'ArrowDown') {
                event.preventDefault();
                enterMenu(trigger, 'first');
            } else if (event.key === 'ArrowUp' || event.key === 'End') {
                event.preventDefault();
                enterMenu(trigger, 'last');
            } else if (event.key === 'Home') {
                event.preventDefault();
                enterMenu(trigger, 'first');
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

        // Inside an open menu.
        const item = target.closest<HTMLButtonElement>('button[data-menu-item-id]');
        if (item === null) {
            return;
        }
        const menu = item.closest<HTMLElement>('[popover]');
        const owner = menu === null ? undefined : triggerForMenu.get(menu);
        if (menu === null || owner === undefined) {
            return;
        }
        if (event.key === 'ArrowRight' || event.key === 'ArrowLeft') {
            // Switch to the adjacent menu as a preview, focus on its
            // trigger — never inside it.
            event.preventDefault();
            moveToTrigger(owner, event.key === 'ArrowRight' ? 1 : -1);
        } else if (event.key === 'Escape') {
            event.preventDefault();
            closeAndRestore(menu, false);
        } else if (event.key === 'Tab') {
            // Restore focus to the trigger, then let the Tab proceed from
            // there: closing with focus still inside the popover would
            // drop focus to <body> and restart the tab order.
            closeAndRestore(menu, false);
        }
        // ArrowUp/Down/Home/End belong to focusgroup (or its fallback);
        // Enter/Space activate through the native button click.
    });
}
