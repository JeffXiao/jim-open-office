/**
 * Served-build check for the Google Sheets-style menu bar (Playwright).
 *
 * Runs against dist-menu-bar on port 4177 — deliberately NOT the other
 * harnesses' ports (4173–4176), so they can run without clashing. Build
 * it first:
 *   npx vite build --outDir dist-menu-bar && node tests/verify-menu-bar.mjs
 * The dist-menu-bar build is deleted at the end of the run.
 *
 * Checks the Google Sheets layout (menu bar, one icon toolbar row with
 * the curated Insert/Data/View icons, formula bar, grid, sheet tabs —
 * and NO ribbon tab strip), the bar's structure (menus, items, icons,
 * one tab stop), its keyboard/hover behaviour (preview on focus,
 * ArrowLeft/Right between triggers, ArrowDown/Home/End into a menu,
 * submenu preview/ArrowRight-in/ArrowLeft-back, the diagonal-hover
 * bridge, swatch-grid arrows, Escape/Tab/outside-click close, hover
 * switches only while a menu is open), and — the point of the exercise
 * — that every menu item actually does its job when clicked: File,
 * Edit (clipboard, Paste special, format painter), View (freeze,
 * gridlines, every Zoom level, Fullscreen), Insert (rows/columns, New
 * sheet, every Function, Data Bar/Icon Set editors), Format (styles,
 * every Font and Font size, every colour swatch, borders, alignment,
 * wrap, rotation, merge, shrink, number formats, decimals), Data
 * (Conditional formatting panel), Tools (Solver), Help (About), plus
 * the curated toolbar icons themselves. A menu item that silently does
 * nothing must fail here, not ship.
 */
import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { chromium } from 'playwright';
import * as XLSX from 'xlsx';

const DIR = path.dirname(fileURLToPath(import.meta.url));
const PROJECT = path.resolve(DIR, '..');
const DIST = path.join(PROJECT, 'dist-menu-bar');
const PORT = 4177;
const BASE = '/jim-open-office/open-sheet/';
const BASE_URL = `http://localhost:${PORT}${BASE}`;
const FIXTURE = path.join(DIR, 'downloads', 'menu-bar-fixture.xlsx');

const MIME = {
    '.html': 'text/html',
    '.js': 'text/javascript',
    '.css': 'text/css',
    '.svg': 'image/svg+xml',
    '.json': 'application/json',
};

const checks = [];
function check(name, ok, detail = '') {
    checks.push({ name, ok, detail });
    console.log(`${ok ? '  ok' : 'FAIL'}  ${name}${detail === '' ? '' : ` — ${detail}`}`);
}

/** Serve dist-menu-bar under the Pages base path. */
function serve() {
    return new Promise((resolve) => {
        const server = http.createServer((req, res) => {
            const url = new URL(req.url ?? '/', `http://localhost:${PORT}`);
            let pathname = decodeURIComponent(url.pathname);
            if (pathname === '/favicon.svg') {
                pathname = '/jim-open-office/open-sheet/favicon.svg';
            }
            if (!pathname.startsWith(BASE)) {
                res.writeHead(404);
                res.end();
                return;
            }
            const rel = pathname.slice(BASE.length) || 'index.html';
            const file = path.join(DIST, rel);
            if (!file.startsWith(DIST)) {
                res.writeHead(403);
                res.end();
                return;
            }
            fs.readFile(file, (error, data) => {
                if (error !== null) {
                    res.writeHead(404);
                    res.end('not found');
                    return;
                }
                res.writeHead(200, {
                    'content-type': MIME[path.extname(file)] ?? 'application/octet-stream',
                });
                res.end(data);
            });
        });
        server.listen(PORT, () => resolve(server));
    });
}

const server = await serve();
let browser = null;
try {
    // A tiny .xlsx for the File > Open… check (fake data, as always).
    fs.mkdirSync(path.dirname(FIXTURE), { recursive: true });
    const fixtureBook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
        fixtureBook,
        XLSX.utils.aoa_to_sheet([[42]]),
        'Sheet1',
    );
    // SheetJS's ESM build never wires Node's fs into writeFile, so write
    // the buffer directly (same workaround as the import harness).
    fs.writeFileSync(FIXTURE, XLSX.write(fixtureBook, { type: 'buffer', bookType: 'xlsx' }));

    browser = await chromium.launch();
    // Clipboard permissions granted: Edit > Copy/Cut/Paste run against
    // the real clipboard, exactly as they do for Jeff.
    const context = await browser.newContext({
        viewport: { width: 1280, height: 800 },
        permissions: ['clipboard-read', 'clipboard-write'],
    });
    const page = await context.newPage();
    const errors = [];
    page.on('pageerror', (error) => errors.push(String(error)));
    page.on('console', (message) => {
        // Google's sign-in script is external and optional; this sandbox
        // cannot reach accounts.google.com, so its load failure is
        // expected (same filter as the main harness). The URL is in the
        // message location, not its text.
        const url = message.location()?.url ?? '';
        if (message.type() === 'error' && !url.includes('accounts.google.com')) {
            errors.push(`console: ${url} ${message.text()}`);
        }
    });
    page.on('requestfailed', (request) => {
        if (!request.url().includes('accounts.google.com')) {
            errors.push(`failed request: ${request.url()}`);
        }
    });

    await page.goto(BASE_URL, { waitUntil: 'domcontentloaded' });
    await page.waitForFunction(() => window.__aiOffice !== undefined, null, { timeout: 30000 });
    await page.waitForTimeout(1000);

    const inspect = (address) =>
        page.evaluate((addr) => window.__aiOffice.inspectCell(addr), address);
    const rawValue = async (address) => (await inspect(address))?.rawValue;
    const setCell = (address, value) =>
        page.evaluate(([addr, val]) => window.__aiOffice.setCell(addr, val), [address, value]);
    const selectCell = (address) =>
        page.evaluate((addr) => window.__aiOffice.selectCell(addr), address);
    const sheetState = () => page.evaluate(() => window.__aiOffice.getSheetState());
    const trigger = (menuId) => page.locator(`#app-menu-bar > button[data-menu-id="${menuId}"]`);
    const item = (itemId) => page.locator(`button[data-menu-item-id="${itemId}"]`);
    const menuOpen = (menuId) =>
        page.evaluate(
            (id) => document.querySelector(`#menu-${id}`)?.matches(':popover-open') ?? false,
            menuId,
        );
    const activeText = () =>
        page.evaluate(() => document.activeElement?.textContent?.trim() ?? '');
    /** Click a top-level trigger, then an item in its dropdown. */
    async function clickMenuItem(menuId, itemId) {
        await trigger(menuId).click();
        await item(itemId).click();
        await page.waitForTimeout(400);
    }
    const submenuTrigger = (submenuId) =>
        page.locator(`button[data-menu-submenu-id="${submenuId}"]`);
    /**
     * Click a top-level trigger, hover a submenu trigger until its
     * submenu previews, then click an item inside it. Playwright's
     * click waits for the item to be visible/stable, which covers the
     * hover-preview delay and the open transition.
     */
    async function clickSubmenuItem(menuId, submenuId, itemId) {
        await trigger(menuId).click();
        await submenuTrigger(submenuId).hover();
        await item(itemId).click();
        await page.waitForTimeout(250);
    }
    /** Like clickSubmenuItem, through two submenu levels (Insert > Function > category). */
    async function clickNestedSubmenuItem(menuId, submenuId, nestedId, itemId) {
        await trigger(menuId).click();
        await submenuTrigger(submenuId).hover();
        await submenuTrigger(nestedId).hover();
        await item(itemId).click();
        await page.waitForTimeout(250);
    }

    // ---- Structure. ----
    const structure = await page.evaluate(() => {
        const bar = document.querySelector('#app-menu-bar');
        const triggers = [...bar.querySelectorAll(':scope > button[data-menu-id]')];
        return {
            role: bar.getAttribute('role'),
            ariaLabel: bar.getAttribute('aria-label'),
            labels: triggers.map((t) => t.textContent.trim()),
            roles: triggers.map((t) => t.getAttribute('role')),
            haspopup: triggers.map((t) => t.getAttribute('aria-haspopup')),
            expanded: triggers.map((t) => t.getAttribute('aria-expanded')),
            tabIndexes: triggers.map((t) => t.tabIndex),
            // Continuous strip: each trigger starts where the previous ended.
            gaps: triggers.slice(1).map((t, i) =>
                Math.round(t.getBoundingClientRect().left - triggers[i].getBoundingClientRect().right),
            ),
            accountButtons: [...document.querySelectorAll('#app-toolbar button[data-action]')].map(
                (b) => b.getAttribute('data-action'),
            ),
            title: document.querySelector('.app-header h1')?.textContent.trim(),
        };
    });
    check('menubar role + label', structure.role === 'menubar' && structure.ariaLabel !== null);
    check(
        'triggers are File…Help in order',
        JSON.stringify(structure.labels) ===
            JSON.stringify(['File', 'Edit', 'View', 'Insert', 'Format', 'Data', 'Tools', 'Help']),
        structure.labels.join(', '),
    );
    check(
        'triggers are menuitems with aria-haspopup=menu, collapsed',
        structure.roles.every((role) => role === 'menuitem') &&
            structure.haspopup.every((value) => value === 'menu') &&
            structure.expanded.every((value) => value === 'false'),
    );
    check(
        'one tab stop (first trigger tabbable, rest -1)',
        JSON.stringify(structure.tabIndexes) === JSON.stringify([0, -1, -1, -1, -1, -1, -1, -1]),
        structure.tabIndexes.join(','),
    );
    check(
        'continuous strip (no gaps between triggers)',
        structure.gaps.every((gap) => gap === 0),
        `gaps: ${structure.gaps.join(',')}`,
    );
    check(
        'account toolbar keeps only Sign in/out; title row intact',
        JSON.stringify(structure.accountButtons) === JSON.stringify(['signin', 'signout']) &&
            structure.title.includes('Open Sheet'),
        structure.title,
    );

    // Menu contents + icons, read from the built DOM.
    const contents = await page.evaluate(() => {
        const result = {};
        for (const popover of document.querySelectorAll('#app-menu-bar > [popover]')) {
            const group = popover.querySelector('[focusgroup]');
            result[popover.id] = [...group.children]
                .filter((child) => child.tagName === 'HR' || child.tagName === 'BUTTON')
                .map((child) =>
                    child.tagName === 'HR'
                        ? '—'
                        : `${child.textContent.trim().replace(/›$/, ' ›')}${child.querySelector('use') ? ` [${child.querySelector('use').getAttribute('href').split('#')[1]}]` : ''}`,
                );
        }
        return result;
    });
    const expectedContents = {
        'menu-file': ['New [reset]', 'Open… [open]', '—', 'Download (.xlsx) [download]'],
        'menu-edit': [
            'Undo', 'Redo', '—', 'Cut', 'Copy', 'Paste', 'Paste special ›', '—',
            'Format painter', 'Delete values',
        ],
        'menu-view': [
            'Freeze first row', 'Freeze first column', 'Unfreeze', '—',
            'Toggle gridlines', 'Zoom ›', '—', 'Fullscreen',
        ],
        'menu-insert': [
            'Row above', 'Row below', 'Column left', 'Column right', '—',
            'New sheet', '—', 'Function ›', '—', 'Data Bar', 'Icon Set',
        ],
        'menu-format': [
            'Bold', 'Italic', 'Underline', 'Strikethrough', '—', 'Font ›',
            'Font size ›', 'Increase font size', 'Decrease font size', '—',
            'Text color ›', 'Fill color ›', '—', 'Borders ›',
            'Horizontal align ›', 'Vertical align ›', 'Text wrap ›',
            'Text rotation ›', 'Merge cells ›', 'Shrink to fit', '—',
            'Number format ›', 'Increase decimal places',
            'Decrease decimal places', '—', 'Clear formatting',
        ],
        'menu-data': ['Conditional formatting'],
        'menu-tools': ['Solver [solver]'],
        'menu-help': ['About Open Sheet'],
    };
    for (const [menuId, expected] of Object.entries(expectedContents)) {
        check(
            `${menuId} contents (icons unchanged)`,
            JSON.stringify(contents[menuId]) === JSON.stringify(expected),
            (contents[menuId] ?? []).join(' | '),
        );
    }

    // ---- Google Sheets layout: no ribbon tabs, one toolbar row. ----
    const layout = await page.evaluate(() => {
        const container = document.getElementById('univer-container');
        const tabLabels = [...container.querySelectorAll('[role="tab"]')].map((el) =>
            el.textContent.trim(),
        );
        // Visible toolbar icons by title, in the toolbar row (y 60–120).
        const seen = new Set();
        const toolbar = [];
        for (const el of container.querySelectorAll('[title], [aria-label]')) {
            const label = (el.getAttribute('title') || el.getAttribute('aria-label') || '').trim();
            const rect = el.getBoundingClientRect();
            if (!label || rect.top < 60 || rect.top > 120 || rect.width === 0) {
                continue;
            }
            const key = `${label}@${Math.round(rect.left)}`;
            if (seen.has(key)) {
                continue;
            }
            seen.add(key);
            toolbar.push(label);
        }
        const canvas = container.querySelector('canvas');
        return {
            tabLabels,
            toolbar,
            canvasTop: canvas === null ? null : Math.round(canvas.getBoundingClientRect().top),
            // The formula bar's name box shows the active cell address.
            nameBox: [...container.querySelectorAll('input')].some(
                (input) => input.value === 'A1' && input.getBoundingClientRect().top < 160,
            ),
        };
    });
    check(
        'no ribbon tab strip (only the Sheet1 sheet tab remains)',
        JSON.stringify(layout.tabLabels) === JSON.stringify(['Sheet1']),
        layout.tabLabels.join(', '),
    );
    check(
        'toolbar row shows Home defaults plus curated CF/Data Bar/Icon Set/Freeze',
        ['Undo', 'Redo', 'Format Painter', 'Paste', 'Bold', 'Text color', 'Fill color',
         'Border', 'Horizontal align', 'Merge cells', 'Conditional Formatting',
         'Data Bar', 'Icon Set', 'Freeze'].every((label) => layout.toolbar.includes(label)),
        layout.toolbar.join(', '),
    );
    check(
        'menu-only defaults are off the toolbar (Clear formatting, Text wrap, Vertical align)',
        !layout.toolbar.includes('Clear formatting') &&
            !layout.toolbar.includes('Text wrap') &&
            !layout.toolbar.includes('Vertical align'),
        layout.toolbar.join(', '),
    );
    check(
        'formula bar present above the grid',
        layout.nameBox && layout.canvasTop !== null && layout.canvasTop < 160,
        `canvasTop=${layout.canvasTop}`,
    );

    // ---- Pointer behaviour. ----
    await trigger('file').click();
    await page.waitForTimeout(300);
    check('clicking File opens its menu below the trigger', await menuOpen('file'));
    const fileMenuPos = await page.evaluate(() => {
        const menu = document.querySelector('#menu-file').getBoundingClientRect();
        const trig = document.querySelector('[data-menu-id="file"]').getBoundingClientRect();
        return { menuX: Math.round(menu.x), trigX: Math.round(trig.x), menuY: Math.round(menu.y), trigBottom: Math.round(trig.bottom) };
    });
    check(
        'dropdown sits below its trigger, left-aligned (not centred)',
        Math.abs(fileMenuPos.menuX - fileMenuPos.trigX) <= 1 &&
            Math.abs(fileMenuPos.menuY - fileMenuPos.trigBottom) <= 1,
        JSON.stringify(fileMenuPos),
    );
    check(
        'aria-expanded tracks the open menu',
        (await trigger('file').getAttribute('aria-expanded')) === 'true',
    );
    // Hover switches while a menu is open…
    await trigger('edit').hover();
    await page.waitForTimeout(300);
    check(
        'hovering Edit while File is open switches to Edit',
        (await menuOpen('edit')) && !(await menuOpen('file')),
    );
    // …clicking the open trigger closes it…
    await trigger('edit').click();
    await page.waitForTimeout(300);
    check('clicking the open trigger closes its menu', !(await menuOpen('edit')));
    // …and hover with nothing open does nothing.
    await trigger('tools').hover();
    await page.waitForTimeout(300);
    check('hovering with nothing open opens nothing', !(await menuOpen('tools')));
    // Outside click closes.
    await trigger('view').click();
    await page.waitForTimeout(300);
    await page.mouse.click(900, 500);
    await page.waitForTimeout(300);
    check('outside click closes the menu', !(await menuOpen('view')));

    // ---- Keyboard behaviour. ----
    await trigger('file').focus();
    await page.waitForTimeout(300);
    check(
        'focusing a trigger previews its menu, focus stays on the trigger',
        (await menuOpen('file')) && (await activeText()) === 'File',
    );
    await page.keyboard.press('ArrowRight');
    await page.waitForTimeout(300);
    check(
        'ArrowRight previews the adjacent menu without entering it',
        (await menuOpen('edit')) && !(await menuOpen('file')) && (await activeText()) === 'Edit',
    );
    await page.keyboard.press('ArrowDown');
    await page.waitForTimeout(300);
    check('ArrowDown enters at the first item', (await activeText()) === 'Undo');
    await page.keyboard.press('ArrowDown');
    await page.waitForTimeout(200);
    check('ArrowDown moves within the menu', (await activeText()) === 'Redo');
    await page.keyboard.press('End');
    await page.waitForTimeout(200);
    check('End jumps to the last item', (await activeText()) === 'Delete values');
    await page.keyboard.press('Home');
    await page.waitForTimeout(200);
    check('Home jumps to the first item', (await activeText()) === 'Undo');
    await page.keyboard.press('ArrowRight');
    await page.waitForTimeout(300);
    check(
        'ArrowRight inside a menu previews the next menu, focus on its trigger',
        (await menuOpen('view')) && !(await menuOpen('edit')) && (await activeText()) === 'View',
    );
    await page.keyboard.press('Escape');
    await page.waitForTimeout(300);
    check(
        'Escape closes and returns focus to the trigger (no reopen)',
        !(await menuOpen('view')) && (await activeText()) === 'View',
    );
    await page.keyboard.press('Enter');
    await page.waitForTimeout(400);
    check(
        'Enter on a closed trigger opens and enters the menu',
        (await menuOpen('view')) && (await activeText()) === 'Freeze first row',
    );
    await page.keyboard.press('Tab');
    await page.waitForTimeout(300);
    const afterTab = await page.evaluate(() => ({
        viewOpen: document.querySelector('#menu-view').matches(':popover-open'),
        activeInBar: document.querySelector('#app-menu-bar').contains(document.activeElement),
    }));
    check('Tab closes the menu and leaves the bar', !afterTab.viewOpen && !afterTab.activeInBar);
    // Wrap-around at the ends.
    await trigger('help').focus();
    await page.waitForTimeout(300);
    await page.keyboard.press('ArrowRight');
    await page.waitForTimeout(300);
    check(
        'ArrowRight wraps from Help to File',
        (await menuOpen('file')) && (await activeText()) === 'File',
    );
    await page.keyboard.press('Escape');
    await page.waitForTimeout(200);

    // ---- Submenu behaviour. ----
    await trigger('format').click();
    await page.waitForTimeout(300);
    await submenuTrigger('format-font').hover();
    await page.waitForTimeout(500);
    check(
        'hovering a submenu trigger previews its submenu beside it',
        await menuOpen('format-font'),
    );
    const submenuPos = await page.evaluate(() => {
        const submenu = document.querySelector('#menu-format-font').getBoundingClientRect();
        const parent = document.querySelector('#menu-format').getBoundingClientRect();
        return { submenuX: Math.round(submenu.x), parentRight: Math.round(parent.right) };
    });
    check(
        'submenu sits beside the parent menu (not centred, not below)',
        submenuPos.submenuX >= submenuPos.parentRight - 8,
        JSON.stringify(submenuPos),
    );
    // Moving to a sibling row dismisses the preview.
    await item('format-bold').hover();
    await page.waitForTimeout(400);
    check('hovering a sibling row closes the submenu preview', !(await menuOpen('format-font')));
    // Diagonal movement toward the submenu keeps it open (bridge).
    await submenuTrigger('format-font').hover();
    await page.waitForTimeout(500);
    const diagonal = await page.evaluate(() => {
        const triggerRect = document
            .querySelector('button[data-menu-submenu-id="format-font"]')
            .getBoundingClientRect();
        const itemRect = document
            .querySelector('button[data-menu-item-id="format-font-verdana"]')
            .getBoundingClientRect();
        return {
            from: { x: triggerRect.left + 40, y: triggerRect.top + triggerRect.height / 2 },
            to: { x: itemRect.left + itemRect.width / 2, y: itemRect.top + itemRect.height / 2 },
        };
    });
    await page.mouse.move(diagonal.from.x, diagonal.from.y);
    await page.mouse.move(diagonal.to.x, diagonal.to.y, { steps: 12 });
    await page.waitForTimeout(300);
    check(
        'diagonal hover into the submenu keeps it open (safe-triangle bridge)',
        await menuOpen('format-font'),
    );
    await page.keyboard.press('Escape');
    await page.waitForTimeout(300);
    check(
        'Escape inside a submenu closes only the submenu',
        !(await menuOpen('format-font')) && (await menuOpen('format')),
    );
    await page.keyboard.press('Escape');
    await page.waitForTimeout(300);
    check('second Escape closes the parent menu', !(await menuOpen('format')));

    // Keyboard: ArrowRight enters a submenu, ArrowLeft backs out,
    // Escape on the trigger closes only the preview.
    await trigger('edit').focus();
    await page.waitForTimeout(300);
    await page.keyboard.press('ArrowDown');
    await page.waitForTimeout(200);
    // Undo, Redo, Cut, Copy, Paste, Paste special — six downs from Undo.
    for (let i = 0; i < 5; i++) {
        await page.keyboard.press('ArrowDown');
        await page.waitForTimeout(120);
    }
    check(
        'focusing a submenu trigger previews it (keyboard, no delay)',
        (await activeText()).startsWith('Paste special') && (await menuOpen('edit-paste-special')),
        await activeText(),
    );
    await page.keyboard.press('ArrowRight');
    await page.waitForTimeout(300);
    check('ArrowRight enters the submenu at its first item', (await activeText()) === 'Values only');
    await page.keyboard.press('ArrowDown');
    await page.waitForTimeout(150);
    check('ArrowDown moves inside the submenu', (await activeText()) === 'Format only');
    await page.keyboard.press('ArrowLeft');
    await page.waitForTimeout(300);
    check(
        'ArrowLeft backs out to the submenu trigger and closes the submenu',
        (await activeText()).startsWith('Paste special') && !(await menuOpen('edit-paste-special')),
        await activeText(),
    );
    // Focus stayed on the trigger; ArrowDown then Up re-previews, and
    // Escape closes only the preview, leaving the parent menu open.
    await page.keyboard.press('ArrowDown');
    await page.waitForTimeout(150);
    await page.keyboard.press('ArrowUp');
    await page.waitForTimeout(300);
    check('re-focusing the trigger previews again', await menuOpen('edit-paste-special'));
    await page.keyboard.press('Escape');
    await page.waitForTimeout(300);
    check(
        'Escape on a submenu trigger closes only its preview',
        !(await menuOpen('edit-paste-special')) && (await menuOpen('edit')),
    );
    await page.keyboard.press('Escape');
    await page.waitForTimeout(300);
    check('second Escape closes the parent menu', !(await menuOpen('edit')));

    // Swatch grid keyboard: arrows move in the grid, Down from the last
    // row reaches Reset, Up returns, Left from column 1 backs out.
    await trigger('format').click();
    await page.waitForTimeout(300);
    await submenuTrigger('format-text-color').hover();
    await page.waitForTimeout(500);
    await item('format-text-color-black').focus();
    await page.keyboard.press('ArrowRight');
    await page.waitForTimeout(150);
    let swatchLabel = await page.evaluate(() => document.activeElement?.getAttribute('aria-label'));
    check('swatch grid ArrowRight moves one column', swatchLabel === 'Charcoal', swatchLabel);
    await page.keyboard.press('ArrowDown');
    await page.waitForTimeout(150);
    swatchLabel = await page.evaluate(() => document.activeElement?.getAttribute('aria-label'));
    check('swatch grid ArrowDown moves one row', swatchLabel === 'Light orange', swatchLabel);
    await page.keyboard.press('End');
    await page.waitForTimeout(150);
    await page.keyboard.press('ArrowDown');
    await page.waitForTimeout(200);
    check('swatch grid ArrowDown from the last row reaches Reset', (await activeText()) === 'Reset');
    await page.keyboard.press('ArrowUp');
    await page.waitForTimeout(200);
    swatchLabel = await page.evaluate(() => document.activeElement?.getAttribute('aria-label'));
    check('ArrowUp from Reset returns to the grid', swatchLabel === 'Dark red', swatchLabel);
    await page.keyboard.press('Home');
    await page.waitForTimeout(150);
    await page.keyboard.press('ArrowLeft');
    await page.waitForTimeout(300);
    check(
        'swatch grid ArrowLeft from the first column backs out to the trigger',
        (await activeText()).startsWith('Text color') && !(await menuOpen('format-text-color')),
        await activeText(),
    );
    await page.keyboard.press('Escape');
    await page.waitForTimeout(300);

    // ---- Help > About. ----
    await clickMenuItem('help', 'help-about');
    const aboutStatus = await page.locator('#status').innerText();
    check(
        'Help > About shows name + version in the status line',
        /Open Sheet/.test(aboutStatus) && /v2\.312/.test(aboutStatus),
        aboutStatus,
    );

    // ---- Tools > Solver opens the dialog. ----
    await clickMenuItem('tools', 'tools-solver');
    check('Tools > Solver opens the Solver dialog', await page.locator('#solver-dialog').isVisible());
    await page.locator('#solver-close').click();
    await page.waitForTimeout(300);

    // ---- Edit: clipboard + Delete values + Undo/Redo. ----
    await setCell('A1', 11);
    await selectCell('A1');
    await clickMenuItem('edit', 'edit-copy');
    await selectCell('B1');
    await clickMenuItem('edit', 'edit-paste');
    check('Edit > Copy then Paste copies the value (B1 = 11)', (await rawValue('B1')) === 11);
    await selectCell('A1');
    await clickMenuItem('edit', 'edit-cut');
    await selectCell('C1');
    await clickMenuItem('edit', 'edit-paste');
    check(
        'Edit > Cut then Paste moves the value (C1 = 11, A1 empty)',
        (await rawValue('C1')) === 11 &&
            [undefined, null, ''].includes(await rawValue('A1')),
        `A1=${JSON.stringify(await rawValue('A1'))} C1=${JSON.stringify(await rawValue('C1'))}`,
    );
    await selectCell('C1');
    await clickMenuItem('edit', 'edit-delete-values');
    check(
        'Edit > Delete values clears the selection',
        [undefined, null, ''].includes(await rawValue('C1')),
    );
    await clickMenuItem('edit', 'edit-undo');
    check('Edit > Undo restores the deleted value', (await rawValue('C1')) === 11);
    await clickMenuItem('edit', 'edit-redo');
    check(
        'Edit > Redo deletes it again',
        [undefined, null, ''].includes(await rawValue('C1')),
    );

    // ---- Format. ----
    await setCell('A2', 5);
    await selectCell('A2');
    await clickMenuItem('format', 'format-bold');
    check('Format > Bold bolds the selection', (await inspect('A2'))?.style.bold === true);
    await clickMenuItem('format', 'format-italic');
    await clickMenuItem('format', 'format-underline');
    await clickMenuItem('format', 'format-strikethrough');
    const styled = (await inspect('A2'))?.style;
    check(
        'Format > Italic/Underline/Strikethrough apply',
        styled?.italic === true && styled?.underline === true && styled?.strikethrough === true,
        JSON.stringify(styled),
    );
    await clickMenuItem('format', 'format-clear-formatting');
    const cleared = (await inspect('A2'))?.style;
    check(
        'Format > Clear formatting removes every style flag',
        cleared?.bold === false &&
            cleared?.italic === false &&
            cleared?.underline === false &&
            cleared?.strikethrough === false,
        JSON.stringify(cleared),
    );

    // ---- View: freeze + gridlines. ----
    await clickMenuItem('view', 'view-freeze-first-row');
    let state = await sheetState();
    check('View > Freeze first row freezes row 1', state?.freeze.ySplit === 1, JSON.stringify(state?.freeze));
    await clickMenuItem('view', 'view-freeze-first-column');
    state = await sheetState();
    check('View > Freeze first column freezes column A', state?.freeze.xSplit === 1, JSON.stringify(state?.freeze));
    await clickMenuItem('view', 'view-unfreeze');
    state = await sheetState();
    check(
        'View > Unfreeze clears the freeze',
        state?.freeze.xSplit === 0 && state?.freeze.ySplit === 0,
        JSON.stringify(state?.freeze),
    );
    const gridlinesBefore = state?.showGridlines;
    await clickMenuItem('view', 'view-toggle-gridlines');
    state = await sheetState();
    check(
        'View > Toggle gridlines flips gridlines',
        state?.showGridlines === !gridlinesBefore,
        `${gridlinesBefore} -> ${state?.showGridlines}`,
    );
    await clickMenuItem('view', 'view-toggle-gridlines');

    // ---- Insert: rows and columns shift values. ----
    await setCell('A5', 50);
    await selectCell('A5');
    await clickMenuItem('insert', 'insert-row-above');
    check(
        'Insert > Row above shifts the value down (A5 empty, A6 = 50)',
        [undefined, null, ''].includes(await rawValue('A5')) && (await rawValue('A6')) === 50,
    );
    await selectCell('A6');
    await clickMenuItem('insert', 'insert-row-below');
    check('Insert > Row below leaves the value in place (A6 = 50)', (await rawValue('A6')) === 50);
    await selectCell('A6');
    await clickMenuItem('insert', 'insert-column-left');
    check(
        'Insert > Column left shifts the value right (B6 = 50)',
        (await rawValue('B6')) === 50 && [undefined, null, ''].includes(await rawValue('A6')),
    );
    await selectCell('B6');
    await clickMenuItem('insert', 'insert-column-right');
    check('Insert > Column right leaves the value in place (B6 = 50)', (await rawValue('B6')) === 50);

    // ---- Edit: Paste special + Format painter. ----
    // Source: bold 21 in A10. Values only pastes the number without bold;
    // Format only pastes bold without the number; Formula only pastes a
    // formula; Besides border pastes value+format but no border.
    await setCell('A10', 21);
    await selectCell('A10');
    await clickMenuItem('format', 'format-bold');
    await clickMenuItem('edit', 'edit-copy');
    await selectCell('B10');
    await clickSubmenuItem('edit', 'edit-paste-special', 'edit-paste-values');
    check(
        'Paste special > Values only pastes value without formatting',
        (await rawValue('B10')) === 21 && (await inspect('B10'))?.style.bold === false,
    );
    await selectCell('C10');
    await clickSubmenuItem('edit', 'edit-paste-special', 'edit-paste-format');
    check(
        'Paste special > Format only pastes formatting without the value',
        [undefined, null, ''].includes(await rawValue('C10')) &&
            (await inspect('C10'))?.style.bold === true,
    );
    await setCell('A11', '=A10*2');
    await selectCell('A11');
    await clickMenuItem('edit', 'edit-copy');
    await selectCell('B11');
    await clickSubmenuItem('edit', 'edit-paste-special', 'edit-paste-formula');
    check(
        'Paste special > Formula only pastes the formula (references adjust)',
        ((await inspect('B11'))?.formula ?? '').includes('*2'),
        (await inspect('B11'))?.formula,
    );
    // Besides border: give the source a border, paste besides it.
    await selectCell('A10');
    await clickSubmenuItem('format', 'format-borders', 'format-border-all');
    await clickMenuItem('edit', 'edit-copy');
    await selectCell('D10');
    await clickSubmenuItem('edit', 'edit-paste-special', 'edit-paste-besides-border');
    const besidesBorder = await inspect('D10');
    check(
        'Paste special > Besides border pastes value+format, no border',
        besidesBorder?.rawValue === 21 &&
            besidesBorder?.style.bold === true &&
            (besidesBorder?.borderSides.length ?? -1) === 0,
        JSON.stringify(besidesBorder?.borderSides),
    );
    // Format painter: paint A10's bold onto plain E10 by clicking it.
    await setCell('E10', 7);
    await selectCell('A10');
    await clickMenuItem('edit', 'edit-format-painter');
    // E10 centre: row header 46px + 4 columns of 88px + half a column;
    // row 1 centre y=170 in this viewport (probed), 20px rows, so
    // row 10 centre is y=390. Zoom is 100% here.
    const e10Point = { x: 46 + 4 * 88 + 44, y: 390 };
    await page.mouse.click(e10Point.x, e10Point.y);
    await page.waitForTimeout(600);
    check(
        'Edit > Format painter paints the source formatting onto the clicked cell',
        (await inspect('E10'))?.style.bold === true,
        JSON.stringify((await inspect('E10'))?.style),
    );

    // ---- Format: fonts and sizes (every item). ----
    await setCell('A12', 'Font');
    const fontFailures = [];
    for (const family of [
        'Arial', 'Calibri', 'Cambria', 'Comic Sans MS', 'Courier New', 'Georgia',
        'Helvetica', 'Impact', 'Times New Roman', 'Trebuchet MS', 'Verdana',
    ]) {
        await selectCell('A12');
        const slug = family.toLowerCase().replace(/[^a-z0-9]+/g, '-');
        await clickSubmenuItem('format', 'format-font', `format-font-${slug}`);
        const applied = (await inspect('A12'))?.fontFamily;
        if (applied !== family) {
            fontFailures.push(`${family} -> ${applied}`);
        }
    }
    check('Format > Font applies every family', fontFailures.length === 0, fontFailures.join('; '));
    const sizeFailures = [];
    for (const size of [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72]) {
        await selectCell('A12');
        await clickSubmenuItem('format', 'format-font-size', `format-font-size-${size}`);
        const applied = (await inspect('A12'))?.fontSize;
        if (applied !== size) {
            sizeFailures.push(`${size} -> ${applied}`);
        }
    }
    check('Format > Font size applies every size', sizeFailures.length === 0, sizeFailures.join('; '));
    await selectCell('A12');
    await clickSubmenuItem('format', 'format-font-size', 'format-font-size-11');
    await selectCell('A12');
    await clickMenuItem('format', 'format-font-increase');
    check('Format > Increase font size steps up', (await inspect('A12'))?.fontSize === 12);
    await selectCell('A12');
    await clickMenuItem('format', 'format-font-decrease');
    check('Format > Decrease font size steps down', (await inspect('A12'))?.fontSize === 11);

    // ---- Format: colour swatches (every swatch) + Reset. ----
    const palette = [
        ['black', '#000000'], ['charcoal', '#434343'], ['gray', '#666666'],
        ['silver', '#999999'], ['light-gray', '#cccccc'], ['white', '#ffffff'],
        ['light-red', '#e06666'], ['light-orange', '#f6b26b'], ['light-yellow', '#ffd966'],
        ['light-green', '#93c47d'], ['light-blue', '#6fa8dc'], ['light-purple', '#8e7cc3'],
        ['red', '#cc0000'], ['orange', '#e69138'], ['yellow', '#f1c232'],
        ['green', '#6aa84f'], ['blue', '#3d85c6'], ['purple', '#674ea7'],
        ['dark-red', '#990000'], ['dark-orange', '#b45f06'], ['dark-yellow', '#bf9000'],
        ['dark-green', '#38761d'], ['dark-blue', '#0b5394'], ['dark-purple', '#351c75'],
    ];
    const textColorFailures = [];
    for (const [name, hex] of palette) {
        await selectCell('A12');
        await clickSubmenuItem('format', 'format-text-color', `format-text-color-${name}`);
        const applied = (await inspect('A12'))?.color?.toLowerCase();
        if (applied !== hex) {
            textColorFailures.push(`${name} -> ${applied}`);
        }
    }
    check('Format > Text color applies every swatch', textColorFailures.length === 0, textColorFailures.join('; '));
    await selectCell('A12');
    await clickSubmenuItem('format', 'format-text-color', 'format-text-color-reset');
    check(
        'Format > Text color > Reset restores the default text colour',
        (await inspect('A12'))?.color?.toLowerCase() === '#1b1c1f',
        (await inspect('A12'))?.color,
    );
    const fillFailures = [];
    for (const [name, hex] of palette) {
        await selectCell('A12');
        await clickSubmenuItem('format', 'format-fill-color', `format-fill-color-${name}`);
        const applied = (await inspect('A12'))?.background?.toLowerCase();
        if (applied !== hex) {
            fillFailures.push(`${name} -> ${applied}`);
        }
    }
    check('Format > Fill color applies every swatch', fillFailures.length === 0, fillFailures.join('; '));
    await selectCell('A12');
    await clickSubmenuItem('format', 'format-fill-color', 'format-fill-color-reset');
    check(
        'Format > Fill color > Reset clears the fill',
        ['#fff', '#ffffff'].includes((await inspect('A12'))?.background?.toLowerCase()),
        (await inspect('A12'))?.background,
    );

    // ---- Format: borders, alignment, wrap, rotation, merge, shrink. ----
    await selectCell('B12:C13');
    await clickSubmenuItem('format', 'format-borders', 'format-border-all');
    const allBorderSides = (await inspect('B12'))?.borderSides ?? [];
    check(
        'Borders > All borders borders every side',
        ['t', 'b', 'l', 'r'].every((side) => allBorderSides.includes(side)),
        JSON.stringify(allBorderSides),
    );
    await selectCell('B12:C13');
    await clickSubmenuItem('format', 'format-borders', 'format-border-none');
    check(
        'Borders > No border clears borders',
        ((await inspect('B12'))?.borderSides.length ?? -1) === 0,
    );
    for (const [itemId, side] of [
        ['format-border-top', 't'], ['format-border-bottom', 'b'],
        ['format-border-left', 'l'], ['format-border-right', 'r'],
    ]) {
        await selectCell('B12');
        await clickSubmenuItem('format', 'format-borders', 'format-border-none');
        await selectCell('B12');
        await clickSubmenuItem('format', 'format-borders', itemId);
        check(
            `Borders > ${itemId.replace('format-border-', '')} sets only that side`,
            JSON.stringify((await inspect('B12'))?.borderSides) === JSON.stringify([side]),
            JSON.stringify((await inspect('B12'))?.borderSides),
        );
    }
    await selectCell('B12:C13');
    await clickSubmenuItem('format', 'format-borders', 'format-border-outside');
    const outsideCorner = (await inspect('B12'))?.borderSides ?? [];
    check(
        'Borders > Outside borders frames the range',
        outsideCorner.includes('t') && outsideCorner.includes('l'),
        JSON.stringify(outsideCorner),
    );
    await selectCell('B12:C13');
    await clickSubmenuItem('format', 'format-borders', 'format-border-none');
    await selectCell('B12:C13');
    await clickSubmenuItem('format', 'format-borders', 'format-border-inside');
    const insideSides = (await inspect('B12'))?.borderSides ?? [];
    check(
        'Borders > Inside borders rules between cells',
        insideSides.includes('b') && insideSides.includes('r') && !insideSides.includes('t'),
        JSON.stringify(insideSides),
    );

    for (const [itemId, expected] of [
        ['format-align-left', 1], ['format-align-center', 2], ['format-align-right', 3],
    ]) {
        await selectCell('A12');
        await clickSubmenuItem('format', 'format-align-horizontal', itemId);
        check(
            `Horizontal align > ${itemId.replace('format-align-', '')} applies`,
            (await inspect('A12'))?.horizontalAlign === expected,
            String((await inspect('A12'))?.horizontalAlign),
        );
    }
    for (const [itemId, expected] of [
        ['format-align-top', 1], ['format-align-middle', 2], ['format-align-bottom', 3],
    ]) {
        await selectCell('A12');
        await clickSubmenuItem('format', 'format-align-vertical', itemId);
        check(
            `Vertical align > ${itemId.replace('format-align-', '')} applies`,
            (await inspect('A12'))?.verticalAlign === expected,
            String((await inspect('A12'))?.verticalAlign),
        );
    }
    for (const [itemId, expected] of [
        ['format-wrap-overflow', 1], ['format-wrap-wrap', 3], ['format-wrap-clip', 2],
    ]) {
        await selectCell('A12');
        await clickSubmenuItem('format', 'format-text-wrap', itemId);
        check(
            `Text wrap > ${itemId.replace('format-wrap-', '')} applies`,
            (await inspect('A12'))?.wrapStrategy === expected,
            String((await inspect('A12'))?.wrapStrategy),
        );
    }
    for (const [itemId, angle, vertical] of [
        ['format-rotation-angle-up', -45, false],
        ['format-rotation-angle-down', 45, false],
        ['format-rotation-vertical', 0, true],
        ['format-rotation-up', -90, false],
        ['format-rotation-down', 90, false],
        ['format-rotation-none', 0, false],
    ]) {
        await selectCell('A12');
        await clickSubmenuItem('format', 'format-text-rotation', itemId);
        const rotation = (await inspect('A12'))?.textRotation;
        check(
            `Text rotation > ${itemId.replace('format-rotation-', '')} applies`,
            rotation?.angle === angle && rotation?.vertical === vertical,
            JSON.stringify(rotation),
        );
    }

    await selectCell('B14:C15');
    await clickSubmenuItem('format', 'format-merge-cells', 'format-merge-all');
    check(
        'Merge cells > Merge all merges the range',
        (await sheetState())?.merges.includes('B14:C15'),
        JSON.stringify((await sheetState())?.merges),
    );
    await selectCell('B14');
    await clickSubmenuItem('format', 'format-merge-cells', 'format-unmerge');
    check(
        'Merge cells > Unmerge splits it again',
        !((await sheetState())?.merges ?? []).some((merge) => merge.startsWith('B14')),
        JSON.stringify((await sheetState())?.merges),
    );
    await selectCell('B14:C14');
    await clickSubmenuItem('format', 'format-merge-cells', 'format-merge-horizontal');
    check(
        'Merge cells > Merge horizontally merges the row',
        (await sheetState())?.merges.includes('B14:C14'),
        JSON.stringify((await sheetState())?.merges),
    );
    await selectCell('B14');
    await clickSubmenuItem('format', 'format-merge-cells', 'format-unmerge');
    await selectCell('B14:B15');
    await clickSubmenuItem('format', 'format-merge-cells', 'format-merge-vertical');
    check(
        'Merge cells > Merge vertically merges the column',
        (await sheetState())?.merges.includes('B14:B15'),
        JSON.stringify((await sheetState())?.merges),
    );
    await selectCell('B14');
    await clickSubmenuItem('format', 'format-merge-cells', 'format-unmerge');

    await selectCell('A12');
    await clickSubmenuItem('format', 'format-text-wrap', 'format-wrap-overflow');
    await selectCell('A12');
    await clickMenuItem('format', 'format-shrink-to-fit');
    check('Format > Shrink to fit turns on', (await inspect('A12'))?.shrinkToFit === true);
    await selectCell('A12');
    await clickMenuItem('format', 'format-shrink-to-fit');
    check('Format > Shrink to fit toggles off', (await inspect('A12'))?.shrinkToFit === false);

    // ---- Format: number formats + decimals. ----
    await setCell('A16', 0.5);
    for (const [itemId, pattern] of [
        ['format-number-number', '0.00'],
        ['format-number-percent', '0.00%'],
        ['format-number-currency', '"$"#,##0.00'],
        ['format-number-scientific', '0.00E+00'],
        ['format-number-text', '@'],
    ]) {
        await selectCell('A16');
        await clickSubmenuItem('format', 'format-number-format', itemId);
        check(
            `Number format > ${itemId.replace('format-number-', '')} stores its pattern`,
            (await inspect('A16'))?.numberFormat === pattern,
            (await inspect('A16'))?.numberFormat,
        );
    }
    await selectCell('A16');
    await clickSubmenuItem('format', 'format-number-format', 'format-number-percent');
    check(
        'Number format > Percent displays 50.00%',
        (await inspect('A16'))?.displayValue === '50.00%',
        (await inspect('A16'))?.displayValue,
    );
    await setCell('A17', 46000.5);
    await selectCell('A17');
    await clickSubmenuItem('format', 'format-number-format', 'format-number-date');
    check(
        'Number format > Date displays a date',
        /^\d{4}-\d{2}-\d{2}$/.test((await inspect('A17'))?.displayValue ?? ''),
        (await inspect('A17'))?.displayValue,
    );
    await selectCell('A17');
    await clickSubmenuItem('format', 'format-number-format', 'format-number-time');
    check(
        'Number format > Time displays a time',
        /^\d{1,2}:\d{2}:\d{2}$/.test((await inspect('A17'))?.displayValue ?? ''),
        (await inspect('A17'))?.displayValue,
    );
    await selectCell('A16');
    await clickSubmenuItem('format', 'format-number-format', 'format-number-general');
    check(
        'Number format > General clears the pattern',
        (await inspect('A16'))?.numberFormat === null,
        String((await inspect('A16'))?.numberFormat),
    );
    await setCell('A18', 1.2345);
    await selectCell('A18');
    await clickSubmenuItem('format', 'format-number-format', 'format-number-number');
    await selectCell('A18');
    await clickMenuItem('format', 'format-decimal-increase');
    check(
        'Format > Increase decimal places adds a decimal',
        (await inspect('A18'))?.numberFormat === '0.000',
        (await inspect('A18'))?.numberFormat,
    );
    await selectCell('A18');
    await clickMenuItem('format', 'format-decimal-decrease');
    check(
        'Format > Decrease decimal places removes it',
        (await inspect('A18'))?.numberFormat === '0.00',
        (await inspect('A18'))?.numberFormat,
    );

    // ---- View: Zoom levels + Fullscreen. ----
    for (const level of [50, 75, 90, 100, 125, 150, 200]) {
        await clickSubmenuItem('view', 'view-zoom', `view-zoom-${level}`);
        const zoom = (await sheetState())?.zoomRatio;
        check(`View > Zoom ${level}% applies`, Math.abs((zoom ?? 0) - level / 100) < 0.001, String(zoom));
    }
    await clickSubmenuItem('view', 'view-zoom', 'view-zoom-100');
    await clickMenuItem('view', 'view-fullscreen');
    await page.waitForTimeout(500);
    check(
        'View > Fullscreen enters fullscreen',
        await page.evaluate(() => document.fullscreenElement !== null),
    );
    // Toggle back off through the menu (DOM clicks: in fullscreen the
    // sidebar close icon can intercept the pointer over the trigger).
    await page.evaluate(() => {
        document.querySelector('button[data-menu-id="view"]')?.click();
    });
    await page.waitForTimeout(300);
    await page.evaluate(() => {
        document.querySelector('button[data-menu-item-id="view-fullscreen"]')?.click();
    });
    await page.waitForTimeout(500);
    check(
        'View > Fullscreen again exits fullscreen',
        await page.evaluate(() => document.fullscreenElement === null),
    );

    // ---- Insert: every Function starts its formula. ----
    const functionCategories = {
        'insert-function-category-financial': ['PMT', 'FV', 'PV', 'NPV', 'IRR', 'RATE'],
        'insert-function-category-logical': ['IF', 'AND', 'OR', 'NOT', 'IFERROR', 'TRUE', 'FALSE'],
        'insert-function-category-text': ['CONCATENATE', 'LEFT', 'RIGHT', 'MID', 'LEN', 'UPPER', 'LOWER', 'TRIM', 'TEXT'],
        'insert-function-category-date-time': ['TODAY', 'NOW', 'DATE', 'YEAR', 'MONTH', 'DAY', 'WEEKDAY'],
        'insert-function-category-lookup-reference': ['VLOOKUP', 'HLOOKUP', 'INDEX', 'MATCH', 'INDIRECT', 'OFFSET'],
        'insert-function-category-math-trig': ['SUM', 'SUMIF', 'SUMIFS', 'ROUND', 'ABS', 'SQRT', 'POWER', 'MOD', 'INT', 'SIN', 'COS', 'PI'],
        'insert-function-category-statistical': ['AVERAGE', 'COUNT', 'COUNTA', 'COUNTIF', 'MAX', 'MIN', 'MEDIAN', 'STDEV'],
    };
    let functionRow = 20;
    for (const [categoryId, names] of Object.entries(functionCategories)) {
        const failures = [];
        for (const name of names) {
            const address = `F${functionRow++}`;
            await selectCell(address);
            await clickNestedSubmenuItem(
                'insert',
                'insert-function',
                categoryId,
                `insert-function-${name.toLowerCase()}`,
            );
            // Enter commits the started formula; the stored formula is
            // the proof the function actually inserted.
            await page.keyboard.press('Enter');
            await page.waitForTimeout(200);
            const formula = (await inspect(address))?.formula ?? '';
            if (!formula.startsWith(`=${name}(`)) {
                failures.push(`${name} -> ${formula}`);
            }
        }
        check(
            `Insert > Function > ${categoryId.replace('insert-function-category-', '')} inserts every function`,
            failures.length === 0,
            failures.join('; '),
        );
    }

    // ---- Insert: Data Bar / Icon Set editors. ----
    await selectCell('A10:A12');
    await clickMenuItem('insert', 'insert-data-bar');
    await page.waitForTimeout(900);
    const dataBarEditor = await page.evaluate(() =>
        [...document.querySelectorAll('body *')].some(
            (el) =>
                el.children.length === 0 &&
                el.textContent?.trim() === 'Data Bar' &&
                el.getBoundingClientRect().left > 700 &&
                !document.querySelector('#app-menu-bar').contains(el),
        ),
    );
    check('Insert > Data Bar opens the data-bar editor', dataBarEditor);
    await page.keyboard.press('Escape');
    await page.waitForTimeout(400);
    await selectCell('A10:A12');
    await clickMenuItem('insert', 'insert-icon-set');
    await page.waitForTimeout(900);
    const iconSetEditor = await page.evaluate(() =>
        [...document.querySelectorAll('body *')].some(
            (el) =>
                el.children.length === 0 &&
                el.textContent?.trim() === 'Icon Set' &&
                el.getBoundingClientRect().left > 700 &&
                !document.querySelector('#app-menu-bar').contains(el),
        ),
    );
    check('Insert > Icon Set opens the icon-set editor', iconSetEditor);
    await page.keyboard.press('Escape');
    await page.waitForTimeout(400);
    // Close any CF sidebar the editors left open so later clicks land:
    // Cancel the editor first, then the sidebar's close button, and
    // wait until the sidebar is actually gone.
    async function closeCfSidebar() {
        await page.evaluate(() => {
            const cancel = [...document.querySelectorAll('button')].find(
                (button) => button.textContent.trim() === 'Cancel' && button.offsetParent !== null,
            );
            cancel?.click();
        });
        await page.waitForTimeout(400);
        await page.evaluate(() => {
            const close = [...document.querySelectorAll('button')].find(
                (button) => button.getAttribute('aria-label') === 'Close sidebar',
            );
            close?.click();
        });
        await page
            .waitForFunction(
                () =>
                    ![...document.querySelectorAll('button')].some(
                        (button) =>
                            button.getAttribute('aria-label') === 'Close sidebar' &&
                            button.getBoundingClientRect().width > 0 &&
                            button.getBoundingClientRect().left < window.innerWidth,
                    ),
                null,
                { timeout: 5000 },
            )
            .catch(() => {});
        await page.waitForTimeout(300);
    }
    await closeCfSidebar();

    // ---- Curated toolbar icons actually work. ----
    const toolbarButton = (title) =>
        page
            .locator(`#univer-container [title="${title}"], #univer-container [aria-label="${title}"]`)
            .first();
    await selectCell('A10:A12');
    // Univer's CF toolbar item is a selector: clicking it opens the
    // rule-type dropdown (Highlight Cell … Manage Conditional
    // Formatting), exactly as the old Data tab item did. Choose
    // Manage to reach the rules panel.
    await toolbarButton('Conditional Formatting').click();
    await page.waitForTimeout(600);
    await page.getByText('Manage Conditional Formatting', { exact: true }).last().click();
    await page.waitForTimeout(900);
    const toolbarCfPanel = await page.evaluate(() =>
        [...document.querySelectorAll('body *')].some(
            (el) =>
                el.children.length === 0 &&
                el.textContent?.trim() === 'Conditional Formatting' &&
                el.getBoundingClientRect().left > 700 &&
                !document.querySelector('#app-menu-bar').contains(el),
        ),
    );
    check('toolbar Conditional Formatting > Manage opens the rules panel', toolbarCfPanel);
    await page.keyboard.press('Escape');
    await page.waitForTimeout(400);
    await closeCfSidebar();

    const cfRuleCount = () =>
        page.evaluate(() => window.__aiOffice.listCfRules().length);
    const rulesBefore = await cfRuleCount();
    await selectCell('A10:A12');
    await toolbarButton('Data Bar').click();
    await page.waitForTimeout(900);
    check(
        'toolbar Data Bar icon adds a data-bar rule',
        (await cfRuleCount()) === rulesBefore + 1,
        `${rulesBefore} -> ${await cfRuleCount()}`,
    );
    await selectCell('B10:B12');
    await toolbarButton('Icon Set').click();
    await page.waitForTimeout(900);
    check(
        'toolbar Icon Set icon adds an icon-set rule',
        (await cfRuleCount()) === rulesBefore + 2,
        `${rulesBefore} -> ${await cfRuleCount()}`,
    );
    // Freeze dropdown: choose Freeze first row from the toolbar icon.
    await toolbarButton('Freeze').click();
    await page.waitForTimeout(600);
    const freezeChoice = page.getByText('Freeze first row', { exact: true }).last();
    await freezeChoice.click();
    await page.waitForTimeout(600);
    check(
        'toolbar Freeze icon freezes the first row',
        (await sheetState())?.freeze.ySplit === 1,
        JSON.stringify((await sheetState())?.freeze),
    );
    await clickMenuItem('view', 'view-unfreeze');

    // ---- Data: conditional formatting panel. ----
    await clickMenuItem('data', 'data-conditional-formatting');
    await page.waitForTimeout(800);
    const cfPanelVisible = await page.evaluate(() =>
        [...document.querySelectorAll('body *')].some(
            (el) =>
                el.children.length === 0 &&
                el.textContent?.trim() === 'Conditional Formatting' &&
                el.getBoundingClientRect().width > 0 &&
                !document.querySelector('#app-menu-bar').contains(el),
        ),
    );
    check('Data > Conditional formatting opens the rules panel', cfPanelVisible);
    await page.keyboard.press('Escape');
    await page.waitForTimeout(400);

    // ---- File: Download, Open, New. ----
    const downloadPromise = page.waitForEvent('download', { timeout: 15000 });
    await clickMenuItem('file', 'file-download');
    const download = await downloadPromise;
    check(
        'File > Download (.xlsx) downloads the workbook',
        download.suggestedFilename().endsWith('.xlsx'),
        download.suggestedFilename(),
    );

    // Open the fixture: the sheet has data, so the save prompt appears;
    // Don't save opens the file.
    await clickMenuItem('file', 'file-open');
    await page.locator('#open-file-input').setInputFiles(FIXTURE);
    await page.locator('#open-dialog').waitFor({ state: 'visible', timeout: 5000 });
    check('File > Open… picks a file and asks about unsaved changes', true);
    await page.locator('#open-dialog button[value="discard"]').click();
    await page.waitForFunction(
        () => document.querySelector('#status')?.textContent === 'Opened menu-bar-fixture.xlsx.',
        null,
        { timeout: 10000 },
    );
    check('opened fixture lands in the sheet (A1 = 42)', (await rawValue('A1')) === 42);

    // Insert > New sheet (after Open, so the active-sheet switch cannot
    // disturb the checks above).
    await clickMenuItem('insert', 'insert-new-sheet');
    const sheets = await page.evaluate(() => window.__aiOffice.listSheets());
    check('Insert > New sheet adds a sheet', sheets.length === 2, sheets.join(', '));

    // File > New on a sheet with data asks, then resets to blank.
    await clickMenuItem('file', 'file-new');
    await page.locator('#reset-dialog').waitFor({ state: 'visible', timeout: 5000 });
    check('File > New asks before discarding a sheet with data', true);
    await page.locator('#reset-dialog button[value="discard"]').click();
    await page.waitForFunction(
        () => {
            const cell = window.__aiOffice.inspectCell('A1');
            const raw = cell === null ? undefined : cell.rawValue;
            return raw === undefined || raw === null || raw === '';
        },
        null,
        { timeout: 15000 },
    );
    check('File > New (Don\'t save) restores a blank workbook', true);
    const sheetsAfterNew = await page.evaluate(() => window.__aiOffice.listSheets());
    check(
        'blank workbook has one Sheet1 again',
        JSON.stringify(sheetsAfterNew) === JSON.stringify(['Sheet1']),
        sheetsAfterNew.join(', '),
    );

    // ---- Wide window: curated dropdowns still open (Jeff, 2026-12-14).
    // At >=~1640px the original Insert/Data/View copies uncollapse next
    // to the curated ones; shared item ids broke Univer's dropdown
    // state and the Data Bar / Icon Set popups never opened. The
    // curated copies now carry unique ids and the originals are
    // hidden, so both dropdowns open and every preset row applies.
    await setCell('A1', 60);
    await setCell('A2', 15);
    await setCell('A3', 10);
    await page.setViewportSize({ width: 1920, height: 900 });
    await page.waitForTimeout(800);
    await selectCell('A1:A3');
    const wideRulesBefore = await page.evaluate(() => window.__aiOffice.listCfRules().length);
    await toolbarButton('Data Bar More').click();
    await page.waitForTimeout(600);
    const wideDataBarRows = await page.evaluate(() =>
        [...document.querySelectorAll('body *')]
            .filter((el) => el.children.length === 0 && el.getBoundingClientRect().width > 0)
            .map((el) => el.textContent.trim()),
    );
    check(
        'wide window Data Bar dropdown opens with colour presets',
        ['Orange data bar', 'Blue data bar', 'Green data bar', 'Purple data bar'].every(
            (label) => wideDataBarRows.includes(label),
        ),
    );
    await page.getByText('Blue data bar', { exact: true }).last().click();
    await page.waitForTimeout(600);
    const wideRules = await page.evaluate(() => window.__aiOffice.listCfRules());
    check(
        'wide window Blue preset applies a blue data-bar rule',
        wideRules.length === wideRulesBefore + 1 &&
            JSON.stringify(wideRules).includes('#5b9bd5'),
    );
    await selectCell('A1:A3');
    await toolbarButton('Icon Set More').click();
    await page.waitForTimeout(600);
    const wideIconRows = await page.evaluate(() =>
        [...document.querySelectorAll('body *')]
            .filter((el) => el.children.length === 0 && el.getBoundingClientRect().width > 0)
            .map((el) => el.textContent.trim()),
    );
    check(
        'wide window Icon Set dropdown opens with style presets',
        ['Stars (rank)', 'Traffic lights (shape)', 'Arrows (direction)'].every((label) =>
            wideIconRows.includes(label),
        ),
    );
    await page.getByText('Arrows (direction)', { exact: true }).last().click();
    await page.waitForTimeout(600);
    check(
        'wide window Arrows preset applies an icon-set rule',
        (await page.evaluate(() => window.__aiOffice.listCfRules().length)) ===
            wideRulesBefore + 2,
    );
    // No duplicate originals beside the curated icons at wide width.
    const wideDataBarButtons = await page.evaluate(
        () =>
            [...document.querySelectorAll('button[aria-label="Data Bar"]')].filter((b) => {
                const r = b.getBoundingClientRect();
                return r.width > 0 && r.y < 130 && r.x >= 0;
            }).length,
    );
    check('wide window shows one Data Bar icon (originals hidden)', wideDataBarButtons === 1, String(wideDataBarButtons));

    check('no page errors or failed requests', errors.length === 0, errors.join('; '));
} finally {
    await browser?.close();
    server.close();
    fs.rmSync(FIXTURE, { force: true });
    fs.rmSync(DIST, { recursive: true, force: true });
}

const failed = checks.filter((c) => !c.ok);
console.log(`\n${checks.length - failed.length}/${checks.length} checks passed`);
process.exit(failed.length === 0 ? 0 : 1);
