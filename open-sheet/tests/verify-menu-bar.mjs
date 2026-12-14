/**
 * Served-build check for the Google Sheets-style menu bar (Playwright).
 *
 * Runs against dist-menu-bar on port 4177 — deliberately NOT the other
 * harnesses' ports (4173–4176), so they can run without clashing. Build
 * it first:
 *   npx vite build --outDir dist-menu-bar && node tests/verify-menu-bar.mjs
 * The dist-menu-bar build is deleted at the end of the run.
 *
 * Checks the bar's structure (menus, items, icons, one tab stop), its
 * keyboard/hover behaviour (preview on focus, ArrowLeft/Right between
 * triggers, ArrowDown/Home/End into a menu, Escape/Tab/outside-click
 * close, hover switches only while a menu is open), and — the point of
 * the exercise — that every menu item actually does its job when clicked:
 * File (New/Open/Download), Edit (Undo/Redo/Cut/Copy/Paste/Delete
 * values, against the real clipboard), View (freeze/unfreeze/gridlines),
 * Insert (row/column above/below/left/right, New sheet), Format
 * (Bold/Italic/Underline/Strikethrough/Clear formatting), Data
 * (Conditional formatting panel), Tools (Solver dialog), Help (About).
 * A menu item that silently does nothing must fail here, not ship.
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
            result[popover.id] = [...group.children].map((child) =>
                child.tagName === 'HR'
                    ? '—'
                    : `${child.textContent.trim()}${child.querySelector('use') ? ` [${child.querySelector('use').getAttribute('href').split('#')[1]}]` : ''}`,
            );
        }
        return result;
    });
    const expectedContents = {
        'menu-file': ['New [reset]', 'Open… [open]', '—', 'Download (.xlsx) [download]'],
        'menu-edit': ['Undo', 'Redo', '—', 'Cut', 'Copy', 'Paste', '—', 'Delete values'],
        'menu-view': ['Freeze first row', 'Freeze first column', 'Unfreeze', '—', 'Toggle gridlines'],
        'menu-insert': ['Row above', 'Row below', 'Column left', 'Column right', '—', 'New sheet'],
        'menu-format': ['Bold', 'Italic', 'Underline', 'Strikethrough', '—', 'Clear formatting'],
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
