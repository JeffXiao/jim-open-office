/**
 * Served-build verification harness for Open Sheet.
 * Serves dist/ with `vite preview`, drives the app in headless Chromium,
 * and checks: page load with no console/page errors, the Univer sheet
 * renders, the workbook opens blank (one empty "Sheet1"), a cell edit and a
 * formula recalculate, File > Save (.xlsx) round-trips with formulas
 * intact, a reload starts empty again (nothing is kept in the browser —
 * Jeff, Dec 19, 2026), and the reset dialog works.
 *
 * Run: node tests/verify.mjs
 * Exit code 0 = all checks passed.
 */
import { spawn } from 'node:child_process';
import { setTimeout as delay } from 'node:timers/promises';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { chromium } from 'playwright';
import * as XLSX from 'xlsx';

const DIR = path.dirname(fileURLToPath(import.meta.url));
const PROJECT = path.resolve(DIR, '..');
const PORT = 4173;
const BASE_URL = `http://localhost:${PORT}/`;

const results = [];
function check(name, passed, detail = '') {
    results.push({ name, passed, detail });
    console.log(`${passed ? 'PASS' : 'FAIL'}  ${name}${detail ? ` — ${detail}` : ''}`);
}

async function waitForServer() {
    for (let attempt = 0; attempt < 30; attempt++) {
        try {
            const response = await fetch(BASE_URL);
            if (response.ok) return;
        } catch {
            // Not up yet.
        }
        await delay(500);
    }
    throw new Error('vite preview did not start in time');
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

async function cellRawValue(page, address) {
    return page.evaluate((addr) => {
        const cell = window.__aiOffice.inspectCell(addr);
        return cell === null ? undefined : cell.rawValue;
    }, address);
}

async function main() {
    const server = spawn('npx', ['vite', 'preview', '--port', String(PORT), '--strictPort'], {
        cwd: PROJECT,
        stdio: 'ignore',
    });
    try {
        await waitForServer();

        const browser = await chromium.launch();
        try {
            const page = await browser.newPage({ viewport: { width: 1440, height: 900 } });
            const consoleErrors = [];
            const pageErrors = [];
            const failedRequests = [];
            // Google's sign-in script is external and optional: the app is
            // built to work fine when it fails to load (the fallback Sign in
            // button covers it), and this sandbox's test browser cannot reach
            // accounts.google.com at all. Filter its load failures out of the
            // error checks; every other error still fails the run.
            const TOLERATED_URL_PART = 'accounts.google.com/gsi/client';
            page.on('console', (message) => {
                if (message.type() === 'error') {
                    consoleErrors.push(`${message.location()?.url ?? ''} ${message.text()}`);
                }
            });
            page.on('pageerror', (error) => pageErrors.push(String(error)));
            page.on('requestfailed', (request) => {
                failedRequests.push(`${request.url()} (${request.failure()?.errorText ?? '?'})`);
            });

            await page.goto(BASE_URL, { waitUntil: 'domcontentloaded' });

            // The app exposes a debug handle for the harness.
            await page.waitForFunction(() => window.__aiOffice !== undefined, null, {
                timeout: 30000,
            });
            check('app boots (window.__aiOffice present)', true);

            // The workbook opens blank: one sheet, "Sheet1", no content.
            const sheets = await page.evaluate(() => window.__aiOffice.listSheets());
            check(
                'workbook opens blank with one sheet named Sheet1',
                Array.isArray(sheets) && sheets.length === 1 && sheets[0] === 'Sheet1',
                `sheets: ${JSON.stringify(sheets)}`,
            );

            // The footer shows the app version (bottom right).
            const versionText = await page.locator('#app-version').textContent();
            check(
                'footer shows the app version',
                versionText === 'v2.312',
                `version: ${JSON.stringify(versionText)}`,
            );

            // Google Sheets layout: no ribbon tab strip (the old
            // Home/Insert/Formulas/Data/View tabs are gone — their
            // functions live in the menu bar), one icon toolbar row
            // under the menu bar, formula bar below it.
            const ribbonTabs = await page.evaluate(() =>
                [...document.querySelectorAll('#univer-container [role="tab"]')].map((el) =>
                    el.textContent.trim(),
                ),
            );
            check(
                'no ribbon tab strip (only the Sheet1 sheet tab)',
                JSON.stringify(ribbonTabs) === JSON.stringify(['Sheet1']),
                `tabs: ${JSON.stringify(ribbonTabs)}`,
            );

            // The toolbar row carries the frequent Insert/Data/View
            // icons alongside the Home defaults: conditional formatting,
            // data bars, icon sets, freeze. Their dropdowns keep the
            // "Create Conditional Formatting" entry — with no Data tab
            // for it to duplicate, it is the editor path from the
            // toolbar (the old Insert-tab dedup is gone with the tabs).
            await page.locator('#univer-container [aria-label="Icon Set More"], #univer-container [title="Icon Set More"]').first().click();
            await page.waitForTimeout(500);
            const quickMenuCreates = await page.evaluate(() => {
                return [...document.querySelectorAll('body [role="menu"] *, body [class*="menu"] *')]
                    .map((el) => el.textContent?.trim() ?? '')
                    .filter((text) => text === 'Create Conditional Formatting');
            });
            check(
                'Icon Set toolbar dropdown offers Create Conditional Formatting',
                quickMenuCreates.length >= 1,
                `entries: ${quickMenuCreates.length}`,
            );
            await page.keyboard.press('Escape');
            await page.waitForTimeout(300);
            const toolbarIcons = await page.evaluate(() => {
                const labels = new Set();
                for (const el of document.querySelectorAll(
                    '#univer-container [title], #univer-container [aria-label]',
                )) {
                    const rect = el.getBoundingClientRect();
                    if (rect.top > 60 && rect.top < 120 && rect.width > 0) {
                        labels.add(el.getAttribute('title') || el.getAttribute('aria-label'));
                    }
                }
                return [...labels];
            });
            check(
                'toolbar row has curated CF/Data Bar/Icon Set/Freeze icons',
                ['Conditional Formatting', 'Data Bar', 'Icon Set', 'Freeze'].every((label) =>
                    toolbarIcons.includes(label),
                ),
                toolbarIcons.join(', '),
            );

            const a1Empty = await cellRawValue(page, 'A1');
            check(
                'blank workbook has no content (A1 empty)',
                a1Empty === undefined || a1Empty === null || a1Empty === '',
                `A1: ${JSON.stringify(a1Empty)}`,
            );
            check(
                'header shows Untitled for a blank workbook',
                (await page.locator('#workbook-name').textContent()) === 'Untitled',
                (await page.locator('#workbook-name').textContent()) ?? '',
            );

            // The Univer sheet UI is on screen (Univer renders the grid on canvas).
            const canvasCount = await page.locator('#univer-container canvas').count();
            const containerChildren = await page.locator('#univer-container > *').count();
            check(
                'Univer sheet renders in the page',
                canvasCount > 0 && containerChildren > 0,
                `canvases: ${canvasCount}, container children: ${containerChildren}`,
            );
            const statusText = await page.locator('#status').innerText();
            check('status line reports ready', /Ready/.test(statusText), statusText);

            // Desktop layout: the formatting toolbar starts at the left
            // edge (Univer centers it by default; our CSS overrides that
            // from tablet widths up), and the sheet canvas spans the
            // full width from x=0. The canvas is sized a beat after
            // Univer boots, so wait for it first.
            await page.waitForFunction(
                () =>
                    [...document.querySelectorAll('#univer-container canvas')].some(
                        (el) => el.getBoundingClientRect().height > 100,
                    ),
                null,
                { timeout: 10000 },
            );
            const alignment = await page.evaluate(() => {
                const leftEdge = (el) => {
                    if (!el) return null;
                    return Math.round(el.getBoundingClientRect().x);
                };
                const undo = [...document.querySelectorAll('#univer-container button')].find((el) =>
                    (el.getAttribute('aria-label') ?? '').toLowerCase().includes('undo'),
                );
                const sheetCanvas = [...document.querySelectorAll('#univer-container canvas')].find((el) => {
                    const rect = el.getBoundingClientRect();
                    return rect.height > 100;
                });
                return {
                    undoX: leftEdge(undo),
                    canvasX: leftEdge(sheetCanvas),
                };
            });
            check(
                'toolbar starts at the left edge on desktop',
                alignment.undoX !== null
                    && alignment.undoX < 50
                    && alignment.canvasX === 0,
                `undo x=${alignment.undoX}, canvas x=${alignment.canvasX}`,
            );

            // Optional sign-in: the button is there, nobody is signed in,
            // and the sheet works the same without signing in.
            const signinVisible = await page.locator('#signin-button').isVisible();
            check('Sign in button is visible while signed out', signinVisible);
            const signoutHidden = await page.locator('#signout-button').isHidden();
            check('Sign out button is hidden while signed out', signoutHidden);
            const signedInLabelHidden = await page.locator('#signed-in-user').isHidden();
            check('signed-in label is hidden while signed out', signedInLabelHidden);
            const configured = await page.evaluate(() => window.__aiOffice.isSignInConfigured());
            check(
                'sign-in is not configured yet (no client ID)',
                configured === false,
                `configured: ${configured}`,
            );
            const signedInUser = await page.evaluate(() => window.__aiOffice.getSignedInUser());
            check(
                'nobody is signed in on a fresh load',
                signedInUser === null,
                `user: ${JSON.stringify(signedInUser)}`,
            );
            // Clicking Sign in with no client ID explains setup is needed.
            await page.locator('#signin-button').click();
            const statusAfterSignin = await page.locator('#status').innerText();
            check(
                'Sign in without a client ID explains setup is needed',
                /isn.t set up yet/.test(statusAfterSignin),
                statusAfterSignin,
            );

            // The header is Google Sheets style: title + account on the
            // first row, the menu bar (File…Help) on the second. The old
            // Open / Export / Reset / Solver toolbar buttons live in the
            // menus; the account toolbar keeps only Sign in/out. (The
            // menu bar's own behaviour is checked in
            // tests/verify-menu-bar.mjs.)
            const menuLabels = await page
                .locator('#app-menu-bar > button[data-menu-id]')
                .evaluateAll((buttons) => buttons.map((button) => button.textContent.trim()));
            check(
                'menu bar has File, Edit, View, Insert, Format, Data, Tools, Help',
                JSON.stringify(menuLabels) ===
                    JSON.stringify(['File', 'Edit', 'View', 'Insert', 'Format', 'Data', 'Tools', 'Help']),
                menuLabels.join(', '),
            );
            const toolbarActions = await page
                .locator('#app-toolbar button[data-action]')
                .evaluateAll((buttons) =>
                    buttons.map((button) => button.getAttribute('data-action')),
                );
            check(
                'account toolbar has only Sign in and Sign out',
                JSON.stringify(toolbarActions) === JSON.stringify(['signin', 'signout']),
                toolbarActions.join(', '),
            );

            await page.screenshot({ path: path.join(DIR, 'verify-screenshot.png') });

            // Edit cells and confirm a formula recalculates.
            await page.evaluate(() => {
                window.__aiOffice.setCell('A1', 2);
                window.__aiOffice.setCell('A2', 3);
                window.__aiOffice.setCell('A3', '=SUM(A1:A2)');
            });
            const a3 = await page.waitForFunction(
                () => {
                    const cell = window.__aiOffice.inspectCell('A3');
                    return cell !== null && cell.rawValue === 5 ? cell.rawValue : null;
                },
                null,
                { timeout: 15000 },
            ).then((handle) => handle.jsonValue());
            check(
                'formula recalculates (A3 = SUM(A1:A2) = 5)',
                a3 === 5,
                `observed A3: ${JSON.stringify(a3)}`,
            );

            // Save .xlsx and read it back with SheetJS. The file is the
            // only persistence: nothing is autosaved to the browser.
            const downloadPromise = page.waitForEvent('download', { timeout: 15000 });
            await clickMenuItem(page, 'file', 'file-download');
            const download = await downloadPromise;
            const downloadPath = path.join(DIR, 'downloads', 'workbook.xlsx');
            fs.mkdirSync(path.dirname(downloadPath), { recursive: true });
            await download.saveAs(downloadPath);
            const exported = XLSX.read(fs.readFileSync(downloadPath), { type: 'buffer' });
            const sheet = exported.Sheets['Sheet1'];
            const a3Exported = sheet?.['A3'];
            check(
                'export downloads an .xlsx with the Sheet1 sheet',
                sheet !== undefined && a3Exported !== undefined,
                `A3 in export: ${JSON.stringify(a3Exported)}`,
            );
            check(
                'exported A3 keeps its formula and value',
                typeof a3Exported?.f === 'string' && a3Exported?.v === 5,
                `formula: ${a3Exported?.f ?? 'none'}, value: ${a3Exported?.v ?? 'none'}`,
            );
            const a1Exported = sheet?.['A1'];
            check(
                'exported A1 carries the edited value',
                a1Exported?.v === 2,
                `A1: ${JSON.stringify(a1Exported)}`,
            );

            // Reload: the site starts empty again (Jeff, Dec 19, 2026).
            // The edit lives only in the saved file above.
            await page.reload({ waitUntil: 'domcontentloaded' });
            await page.waitForFunction(() => window.__aiOffice !== undefined, null, {
                timeout: 30000,
            });
            await page.waitForFunction(
                () => window.__aiOffice.getStatus().startsWith('Ready'),
                null,
                { timeout: 30000 },
            );
            const a1AfterReload = await cellRawValue(page, 'A1');
            const a3AfterReload = await cellRawValue(page, 'A3');
            check(
                'reload starts with an empty workbook (no browser storage)',
                (a1AfterReload === undefined || a1AfterReload === null || a1AfterReload === '') &&
                    (a3AfterReload === undefined || a3AfterReload === null || a3AfterReload === ''),
                `A1: ${JSON.stringify(a1AfterReload)}, A3: ${JSON.stringify(a3AfterReload)}`,
            );
            // Re-enter the edit for the reset-dialog checks below.
            await page.evaluate(() => {
                window.__aiOffice.setCell('A1', 2);
            });

            // File > New save prompt: with data, New asks Save / Don't save /
            // Cancel; on a blank sheet it resets at once with no dialog.
            await clickMenuItem(page, 'file', 'file-new');
            await page.locator('#reset-dialog').waitFor({ state: 'visible', timeout: 5000 });
            check('reset dialog opens on a sheet with data (native <dialog>)', true);
            const resetButtons = await page.locator('#reset-dialog button').allTextContents();
            check(
                "reset dialog offers Save a copy, Don't save, and Cancel",
                resetButtons.includes('Save a copy') &&
                    resetButtons.includes("Don't save") &&
                    resetButtons.includes('Cancel'),
                `buttons: ${JSON.stringify(resetButtons)}`,
            );
            await page.locator('#reset-dialog button[value="cancel"]').click();
            await page.locator('#reset-dialog').waitFor({ state: 'hidden', timeout: 5000 });
            const a1AfterCancel = await cellRawValue(page, 'A1');
            check(
                'cancelling reset keeps the edited workbook',
                a1AfterCancel === 2,
                `observed A1: ${JSON.stringify(a1AfterCancel)}`,
            );
            // Don't save: resets without downloading anything.
            await clickMenuItem(page, 'file', 'file-new');
            await page.locator('#reset-dialog').waitFor({ state: 'visible', timeout: 5000 });
            await page.locator('#reset-dialog button[value="discard"]').click();
            await page.locator('#reset-dialog').waitFor({ state: 'hidden', timeout: 5000 });
            const a1AfterDiscard = await page
                .waitForFunction(
                    () => {
                        const cell = window.__aiOffice.inspectCell('A1');
                        const raw = cell === null ? undefined : cell.rawValue;
                        return raw === undefined || raw === null || raw === '' ? 'empty' : null;
                    },
                    null,
                    { timeout: 15000 },
                )
                .then((handle) => handle.jsonValue());
            check(
                "choosing Don't save restores a blank workbook",
                a1AfterDiscard === 'empty',
                `observed A1: ${JSON.stringify(a1AfterDiscard)}`,
            );
            // Save a copy: downloads the workbook with the edit, then resets.
            await page.evaluate(() => {
                window.__aiOffice.setCell('A1', 7);
            });
            const saveDownloadPromise = page.waitForEvent('download', { timeout: 15000 });
            await clickMenuItem(page, 'file', 'file-new');
            await page.locator('#reset-dialog').waitFor({ state: 'visible', timeout: 5000 });
            await page.locator('#reset-dialog button[value="save"]').click();
            const saveDownload = await saveDownloadPromise;
            const saveDownloadPath = path.join(DIR, 'downloads', 'reset-save-copy.xlsx');
            fs.mkdirSync(path.dirname(saveDownloadPath), { recursive: true });
            await saveDownload.saveAs(saveDownloadPath);
            const savedCopy = XLSX.read(fs.readFileSync(saveDownloadPath), { type: 'buffer' });
            const savedA1 = savedCopy.Sheets['Sheet1']?.['A1'];
            check(
                'Save a copy downloads the workbook with the edit',
                savedA1?.v === 7,
                `A1 in saved copy: ${JSON.stringify(savedA1)}`,
            );
            await page.locator('#reset-dialog').waitFor({ state: 'hidden', timeout: 5000 });
            const a1AfterSave = await page
                .waitForFunction(
                    () => {
                        const cell = window.__aiOffice.inspectCell('A1');
                        const raw = cell === null ? undefined : cell.rawValue;
                        return raw === undefined || raw === null || raw === '' ? 'empty' : null;
                    },
                    null,
                    { timeout: 15000 },
                )
                .then((handle) => handle.jsonValue());
            check(
                'Save a copy resets to a blank workbook after downloading',
                a1AfterSave === 'empty',
                `observed A1: ${JSON.stringify(a1AfterSave)}`,
            );
            // Reset on a blank sheet: no dialog at all, it just resets.
            await clickMenuItem(page, 'file', 'file-new');
            await page.waitForTimeout(500);
            check(
                'reset on a blank sheet shows no dialog',
                !(await page.locator('#reset-dialog').isVisible()),
            );

            check(
                'no console errors (other than the tolerated Google script load)',
                consoleErrors.filter((error) => !error.includes(TOLERATED_URL_PART)).length === 0,
                consoleErrors.join(' | '),
            );
            check('no page errors', pageErrors.length === 0, pageErrors.join(' | '));
            check(
                'no failed requests (other than the tolerated Google script load)',
                failedRequests.filter((request) => !request.includes(TOLERATED_URL_PART))
                    .length === 0,
                failedRequests.join(' | '),
            );
        } finally {
            await browser.close();
        }
    } finally {
        server.kill('SIGTERM');
    }

    const failed = results.filter((r) => !r.passed);
    console.log(`\n${results.length - failed.length}/${results.length} checks passed.`);
    process.exit(failed.length === 0 ? 0 : 1);
}

main().catch((error) => {
    console.error('Harness failed:', error);
    process.exit(1);
});
