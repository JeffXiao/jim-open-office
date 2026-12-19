/**
 * Served-build check for Open .xlsx (Playwright).
 *
 * Runs against dist-import on port 4174 — deliberately NOT the main
 * harness's port 4173, so the two can run without clashing. Build it first:
 *   npx vite build --outDir dist-import && node tests/verify-import.mjs
 *
 * Creates a test .xlsx with SheetJS, picks it in the Open picker, and
 * checks the save prompt: Cancel leaves the workbook untouched, Save a
 * copy downloads the current workbook then opens the file, Don't save
 * opens the file without downloading, and opening on a blank sheet asks
 * nothing. A reload starts empty again (nothing is kept in the
 * browser — Jeff, Dec 19, 2026).
 */
import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { chromium } from 'playwright';
import * as XLSX from 'xlsx';

const DIR = path.dirname(fileURLToPath(import.meta.url));
const PROJECT = path.resolve(DIR, '..');
const DIST = path.join(PROJECT, 'dist-import');
const PORT = 4174;
const BASE = '/jim-open-office/open-sheet/';
const BASE_URL = `http://localhost:${PORT}${BASE}`;
const FIXTURE = path.join(DIR, 'downloads', 'import-fixture.xlsx');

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


/**
 * Choose an item from the menu bar: click the top-level trigger, then
 * the item. (Open/Export/Reset/Solver used to be toolbar buttons; they
 * live in the menus now — File > New/Open/Save, Tools > Solver.)
 */
async function clickMenuItem(page, menuId, itemId) {
    await page.locator(`#app-menu-bar > button[data-menu-id="${menuId}"]`).click();
    const menuItem = page.locator(`button[data-menu-item-id="${itemId}"]`);
    await menuItem.waitFor({ state: 'visible', timeout: 5000 });
    await menuItem.click();
}

/** Serve dist-import under the Pages base path. */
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

function buildFixture() {
    // The third row keeps A3 inside the sheet's !ref, or the writer drops it.
    const sheet = XLSX.utils.aoa_to_sheet([[2, 0.05], [3], [null]]);
    sheet['A3'] = { t: 'n', f: 'SUM(A1:A2)', v: 5 };
    sheet['B1'] = { t: 'n', v: 0.05, z: '0.00%' };
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, sheet, 'Sheet1');
    fs.mkdirSync(path.dirname(FIXTURE), { recursive: true });
    // SheetJS 0.20.x's ESM build never wires Node's fs into writeFile
    // (set_fs is only called from the CJS entry), so writeFile always
    // throws "cannot save file" under ESM — write the buffer directly.
    fs.writeFileSync(FIXTURE, XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' }));
}

const server = await serve();
let browser = null;
try {
    buildFixture();
    browser = await chromium.launch();
    const page = await browser.newPage();
    const errors = [];
    page.on('pageerror', (error) => errors.push(String(error)));
    page.on('requestfailed', (request) => {
        if (!request.url().includes('google.com')) {
            errors.push(`failed request: ${request.url()}`);
        }
    });

    await page.goto(BASE_URL, { waitUntil: 'domcontentloaded' });
    await page.waitForFunction(() => window.__aiOffice !== undefined, null, { timeout: 15000 });
    await page.waitForFunction(
        () => document.querySelector('#status')?.textContent?.startsWith('Ready') === true,
        null,
        { timeout: 15000 },
    );

    const inspect = async (address) =>
        page.evaluate((addr) => window.__aiOffice.inspectCell(addr), address);

    const a1Empty = await inspect('A1');
    check(
        'blank workbook opens, A1 empty',
        a1Empty === null || a1Empty.rawValue === null || a1Empty.rawValue === undefined || a1Empty.rawValue === '',
        JSON.stringify(a1Empty),
    );

    // Mark the workbook so the cancel path is provable.
    await page.evaluate(() => window.__aiOffice.setCell('A1', 99));
    check('marker cell set (A1 = 99)', (await inspect('A1'))?.rawValue === 99);

    // File > Open… (the Open toolbar button moved into the menu bar).
    const openButton = { click: () => clickMenuItem(page, 'file', 'file-open') };
    const openDialog = page.locator('#open-dialog');
    const fileInput = page.locator('#open-file-input');

    // Cancel path: pick the file, cancel the dialog, workbook untouched.
    await openButton.click();
    await fileInput.setInputFiles(FIXTURE);
    await openDialog.waitFor({ state: 'visible', timeout: 5000 });
    const dialogText = (await openDialog.textContent()) ?? '';
    check('confirm dialog names the picked file', dialogText.includes('import-fixture.xlsx'), dialogText.trim().slice(0, 80));
    const openButtons = await openDialog.locator('button').allTextContents();
    check(
        "open dialog offers Save a copy, Don't save, and Cancel",
        openButtons.includes('Save a copy') &&
            openButtons.includes("Don't save") &&
            openButtons.includes('Cancel'),
        `buttons: ${JSON.stringify(openButtons)}`,
    );
    await openDialog.locator('button[value="cancel"]').click();
    await openDialog.waitFor({ state: 'hidden', timeout: 5000 });
    check('cancel keeps the workbook', (await inspect('A1'))?.rawValue === 99);

    // Save path: pick again, save a copy, the current workbook downloads
    // and the file opens.
    await openButton.click();
    const openSaveDownloadPromise = page.waitForEvent('download', { timeout: 15000 });
    await fileInput.setInputFiles(FIXTURE);
    await openDialog.waitFor({ state: 'visible', timeout: 5000 });
    await openDialog.locator('button[value="save"]').click();
    const openSaveDownload = await openSaveDownloadPromise;
    const openSavePath = path.join(DIR, 'downloads', 'open-save-copy.xlsx');
    fs.mkdirSync(path.dirname(openSavePath), { recursive: true });
    await openSaveDownload.saveAs(openSavePath);
    const openSavedCopy = XLSX.read(fs.readFileSync(openSavePath), { type: 'buffer' });
    check(
        'Save a copy downloads the current workbook before opening',
        openSavedCopy.Sheets['Sheet1']?.['A1']?.v === 99,
        `A1 in saved copy: ${JSON.stringify(openSavedCopy.Sheets['Sheet1']?.['A1'])}`,
    );
    await page.waitForFunction(
        () => document.querySelector('#status')?.textContent === 'Opened import-fixture.xlsx.',
        null,
        { timeout: 5000 },
    );
    check('status reports the opened file', true);
    check(
        'header shows the opened file name',
        (await page.locator('#workbook-name').textContent()) === 'import-fixture.xlsx',
        (await page.locator('#workbook-name').textContent()) ?? '',
    );
    check('A1 = 2 after import', (await inspect('A1'))?.rawValue === 2);
    check('A2 = 3 after import', (await inspect('A2'))?.rawValue === 3);
    // The formula engine recalculates after the workbook opens; give it a moment.
    await page
        .waitForFunction(() => window.__aiOffice.inspectCell('A3')?.rawValue === 5, null, {
            timeout: 5000,
        })
        .catch(() => {});
    const a3 = await inspect('A3');
    check('A3 formula recalculated to 5', a3?.rawValue === 5, JSON.stringify(a3));
    check('B1 = 0.05 after import', (await inspect('B1'))?.rawValue === 0.05);
    const sheets = await page.evaluate(() => window.__aiOffice.listSheets());
    check('sheet list is the imported sheet', JSON.stringify(sheets) === JSON.stringify(['Sheet1']));

    // Don't save path: mark the sheet, pick the file again, discard the
    // marker and open the file without downloading anything.
    await page.evaluate(() => window.__aiOffice.setCell('A1', 55));
    check('marker cell set (A1 = 55)', (await inspect('A1'))?.rawValue === 55);
    await openButton.click();
    await fileInput.setInputFiles(FIXTURE);
    await openDialog.waitFor({ state: 'visible', timeout: 5000 });
    await openDialog.locator('button[value="discard"]').click();
    await page.waitForFunction(
        () => document.querySelector('#status')?.textContent === 'Opened import-fixture.xlsx.',
        null,
        { timeout: 5000 },
    );
    // The workbook replacement is async; poll for the imported value
    // rather than reading once (the status line can land a beat before
    // the new workbook's cells are readable).
    await page
        .waitForFunction(() => window.__aiOffice.inspectCell('A1')?.rawValue === 2, null, {
            timeout: 10000,
        })
        .catch(() => {});
    check("Don't save opens the file, discarding the marker", (await inspect('A1'))?.rawValue === 2);

    // A reload starts empty: the import lives only in the file, and
    // the header goes back to Untitled (Jeff, Dec 19, 2026).
    await page.reload({ waitUntil: 'domcontentloaded' });
    await page.waitForFunction(() => window.__aiOffice !== undefined, null, { timeout: 15000 });
    await page.waitForFunction(
        () => document.querySelector('#status')?.textContent?.startsWith('Ready') === true,
        null,
        { timeout: 15000 },
    );
    const a1AfterReload = (await inspect('A1'))?.rawValue;
    check(
        'reload starts empty (imported A1 gone)',
        a1AfterReload === undefined || a1AfterReload === null || a1AfterReload === '',
        `A1: ${JSON.stringify(a1AfterReload)}`,
    );
    check(
        'header shows Untitled after reload',
        (await page.locator('#workbook-name').textContent()) === 'Untitled',
        (await page.locator('#workbook-name').textContent()) ?? '',
    );
    // Re-enter a value so the reset-dialog checks below have data.
    await page.evaluate(() => window.__aiOffice.setCell('A1', 2));

    // Opening a file on a blank sheet asks nothing: File > New to blank first,
    // then pick the file — no open dialog, the file opens at once.
    const resetDialog = page.locator('#reset-dialog');
    await clickMenuItem(page, 'file', 'file-new');
    await resetDialog.waitFor({ state: 'visible', timeout: 5000 });
    await resetDialog.locator('button[value="discard"]').click();
    await resetDialog.waitFor({ state: 'hidden', timeout: 5000 });
    // The reset replaces the workbook asynchronously; wait for A1 to clear.
    await page.waitForFunction(
        () => {
            const cell = window.__aiOffice.inspectCell('A1');
            const raw = cell === null ? undefined : cell.rawValue;
            return raw === undefined || raw === null || raw === '';
        },
        null,
        { timeout: 15000 },
    );
    check('sheet is blank after reset', true);
    await openButton.click();
    await fileInput.setInputFiles(FIXTURE);
    await page.waitForTimeout(500);
    check('opening on a blank sheet shows no dialog', !(await openDialog.isVisible()));
    await page.waitForFunction(
        () => document.querySelector('#status')?.textContent === 'Opened import-fixture.xlsx.',
        null,
        { timeout: 5000 },
    );
    check('file opens at once on a blank sheet', (await inspect('A1'))?.rawValue === 2);

    check('no page errors or failed requests', errors.length === 0, errors.join('; '));
} finally {
    await browser?.close();
    server.close();
    fs.rmSync(FIXTURE, { force: true });
}

const failed = checks.filter((c) => !c.ok);
console.log(`\n${checks.length - failed.length}/${checks.length} checks passed`);
process.exit(failed.length === 0 ? 0 : 1);
