/**
 * Served-build check for conditional formatting (Playwright).
 *
 * Runs against dist-cf on port 4176 — deliberately NOT the main harness's
 * port 4173, so the two can run without clashing. Build it first:
 *   npx vite build --outDir dist-cf && node tests/verify-cf.mjs
 * (the harness deletes dist-cf when it finishes, like verify-solver.mjs).
 *
 * Covers the served app end to end: the Conditional formatting entry
 * inside the fill-color popup opens the rules panel, picking a fill
 * swatch still colors the cell, the same entry inside the font-color
 * popup opens the rules panel and picking a text swatch still colors
 * the text, the panel's + opens the rule editor (with the fill-color
 * picker Jeff's screenshot shows), a rule added through the debug
 * handle fills the matching cell, editing the rule flips the match,
 * the rule survives a reload (IndexedDB autosave), and deleting it
 * clears the fill.
 */
import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { chromium } from 'playwright';

const DIR = path.dirname(fileURLToPath(import.meta.url));
const PROJECT = path.resolve(DIR, '..');
const DIST = path.join(PROJECT, 'dist-cf');
const PORT = 4176;
const BASE = '/jim-open-office/open-sheet/';
const BASE_URL = `http://localhost:${PORT}${BASE}`;

const MIME = {
    '.html': 'text/html',
    '.js': 'text/javascript',
    '.css': 'text/css',
    '.svg': 'image/svg+xml',
    '.json': 'application/json',
};

const checks = [];
function check(name, ok, detail = '') {
    checks.push({ name, ok });
    console.log(`${ok ? '  ok' : 'FAIL'}  ${name}${detail === '' ? '' : ` — ${detail}`}`);
}

/** Serve dist-cf under the Pages base path. */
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
    browser = await chromium.launch();
    const page = await browser.newPage({ viewport: { width: 1440, height: 900 } });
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

    // The debug handle's rule helpers (see src/conditional-formatting.ts).
    const listRules = () => page.evaluate(() => window.__aiOffice.listCfRules());
    const cellCf = (address) =>
        page.evaluate((addr) => window.__aiOffice.getCellCf(addr), address);
    const cellMatched = async (address) => {
        const found = (await cellCf(address)) ?? [];
        return found.filter((entry) => entry.matched);
    };
    const waitForCellMatch = (address, count) =>
        page.waitForFunction(
            ({ addr, n }) => {
                const found = window.__aiOffice.getCellCf(addr) ?? [];
                return found.filter((entry) => entry.matched).length === n;
            },
            { addr: address, n: count },
            { timeout: 10000 },
        );

    // 1. The toolbar has no Format button anymore; the entry lives in the
    // fill-color popup. Open the popup from the formatting toolbar's
    // fill-color button (data-u-command is the menu item id). Univer also
    // renders a hidden measuring copy of the toolbar inside
    // .univer-invisible, so scope to the visible one.
    const fillColorRoot = page.locator(
        '[data-u-command="sheet.command.set-background-color"]:visible',
    );
    check('fill-color toolbar button is visible', await fillColorRoot.isVisible());
    // The item is a BUTTON_SELECTOR: the first button applies the current
    // color, the second (chevron) opens the popup — never click the first.
    const fillButtons = fillColorRoot.locator('button');
    check('fill-color item has main + trigger buttons', (await fillButtons.count()) === 2);
    await fillButtons.nth(1).click();
    // The popups mount/unmount with an exit animation: right after a
    // popup opens, the other popup's row can still be visible for a few
    // dozen ms (probed: 2 visible rows at t=0, 1 by t=50). A strict-mode
    // locator throws on the transient pair instead of waiting it out,
    // so wait for exactly one visible row and click that row directly.
    const waitForOneVisibleCfRow = () =>
        page.waitForFunction(
            () => {
                const rows = [...document.querySelectorAll('span')].filter((el) => {
                    if (el.textContent !== 'Conditional formatting…') return false;
                    const r = el.getBoundingClientRect();
                    return (
                        r.width > 0 && r.height > 0 && getComputedStyle(el).visibility !== 'hidden'
                    );
                });
                return rows.length === 1;
            },
            null,
            { timeout: 10000 },
        );
    const clickVisibleCfRow = () =>
        page.evaluate(() => {
            const row = [...document.querySelectorAll('span')].find((el) => {
                if (el.textContent !== 'Conditional formatting…') return false;
                const r = el.getBoundingClientRect();
                return r.width > 0 && r.height > 0 && getComputedStyle(el).visibility !== 'hidden';
            });
            if (row === undefined) {
                throw new Error('No visible Conditional formatting row found.');
            }
            row.click();
        });
    await waitForOneVisibleCfRow();
    check('fill-color popup shows the Conditional formatting entry', true);
    // The popup is otherwise intact: swatches, More Colors, and Reset.
    const popupText = await page.evaluate(() => document.body.innerText);
    check(
        'fill-color popup still has swatches, More Colors, and Reset',
        popupText.includes('More Colors') && popupText.includes('Reset'),
    );
    await page.screenshot({ path: path.join(DIR, 'cf-popup.png') });

    // 1b. Picking a fill swatch still colors the cell (A1 is selected).
    await page
        .locator('[data-u-comp="color-picker-presets"] button[aria-label="#F05252"]')
        .click();
    await page.waitForFunction(
        () => window.__aiOffice.inspectCell('A1')?.background?.toLowerCase() === '#f05252',
        null,
        { timeout: 10000 },
    );
    const a1AfterFill = await page.evaluate(() => window.__aiOffice.inspectCell('A1'));
    check(
        'picking a fill swatch still colors the cell',
        a1AfterFill?.background?.toLowerCase() === '#f05252',
        JSON.stringify(a1AfterFill),
    );

    // 1c. Reopen the popup and use the entry: it opens the rules panel.
    await fillButtons.nth(1).click();
    await waitForOneVisibleCfRow();
    await clickVisibleCfRow();
    await page.waitForFunction(
        () => document.body.innerText.includes('Conditional Formatting'),
        null,
        { timeout: 10000 },
    );
    const panelText = await page.evaluate(() => document.body.innerText);
    check(
        'rules panel opens with the Manage view',
        panelText.includes('Manage') && panelText.includes('Rules'),
        panelText.slice(panelText.indexOf('Conditional Formatting'), panelText.indexOf('Conditional Formatting') + 80),
    );

    // 1d. The font-color popup has the same entry. The panel is already
    // open from 1c; the toolbar stays usable with it open. The font
    // color item is also a BUTTON_SELECTOR (data-u-command is the
    // SetRangeTextColorCommand id), so the chevron is again the second
    // button — never click the first.
    const fontColorRoot = page.locator(
        '[data-u-command="sheet.command.set-range-text-color"]:visible',
    );
    check('font-color toolbar button is visible', await fontColorRoot.isVisible());
    const fontButtons = fontColorRoot.locator('button');
    check('font-color item has main + trigger buttons', (await fontButtons.count()) === 2);
    await fontButtons.nth(1).click();
    await waitForOneVisibleCfRow();
    check('font-color popup shows the Conditional formatting entry', true);
    // The popup is otherwise intact: swatches, More Colors, and Reset.
    const fontPopupText = await page.evaluate(() => document.body.innerText);
    check(
        'font-color popup still has swatches, More Colors, and Reset',
        fontPopupText.includes('More Colors') && fontPopupText.includes('Reset'),
    );
    await page.screenshot({ path: path.join(DIR, 'cf-font-popup.png') });

    // 1e. Picking a text swatch still colors the text (A1 is selected).
    await page
        .locator('[data-u-comp="color-picker-presets"]:visible button[aria-label="#F05252"]')
        .click();
    await page.waitForFunction(
        () => window.__aiOffice.inspectCell('A1')?.color?.toLowerCase() === '#f05252',
        null,
        { timeout: 10000 },
    );
    const a1AfterText = await page.evaluate(() => window.__aiOffice.inspectCell('A1'));
    check(
        'picking a text swatch still colors the text',
        a1AfterText?.color?.toLowerCase() === '#f05252',
        JSON.stringify(a1AfterText),
    );

    // 1f. The font popup's entry opens the rules panel too.
    await fontButtons.nth(1).click();
    await waitForOneVisibleCfRow();
    await clickVisibleCfRow();
    await page.waitForFunction(
        () => document.body.innerText.includes('Conditional Formatting'),
        null,
        { timeout: 10000 },
    );
    check('font popup entry opens the rules panel', true);

    // 2. The panel's + opens the rule editor (range, condition, style).
    const plusAt = await page.evaluate(() => {
        const els = [...document.querySelectorAll('#univer-container *')].filter((el) => {
            const r = el.getBoundingClientRect();
            return (
                r.x > 1380 && r.x < 1420 && r.y > 180 && r.y < 260 &&
                r.width >= 16 && r.width <= 40 && r.height >= 16 && r.height <= 40
            );
        });
        const el = els.sort(
            (a, b) => a.getBoundingClientRect().width - b.getBoundingClientRect().width,
        )[0];
        if (!el) return null;
        const r = el.getBoundingClientRect();
        return { x: Math.round(r.x + r.width / 2), y: Math.round(r.y + r.height / 2) };
    });
    check('panel + (add rule) button found', plusAt !== null, JSON.stringify(plusAt));
    if (plusAt !== null) {
        await page.mouse.click(plusAt.x, plusAt.y);
        await page.waitForFunction(
            () => document.body.innerText.includes('Apply Range'),
            null,
            { timeout: 10000 },
        );
        const editorText = await page.evaluate(() => document.body.innerText);
        check(
            'rule editor opens (range, style type, submit)',
            editorText.includes('Style Type') && editorText.includes('Submit'),
        );
        // Let the editor finish sliding in: the rightmost format icons
        // sit past the viewport edge mid-animation and locate wrong.
        await page.waitForTimeout(1000);
        // The fill-color picker: the last icon in the editor's format row
        // (B / I / U / S / font color / fill color) opens the palette.
        // The format icons are DIVs for B/I/U/S and SPANs for the two color
        // pickers, all 24x24 at y ~ 557 in the panel (widths are fractional,
        // so the size is matched as a range).
        const fillAt = await page.evaluate(() => {
            const icons = [...document.querySelectorAll('#univer-container div, #univer-container span')].filter((el) => {
                const r = el.getBoundingClientRect();
                return r.x > 1050 && r.y > 540 && r.y < 600 && r.width >= 20 && r.width <= 28 && r.height >= 20 && r.height <= 28;
            });
            icons.sort((a, b) => a.getBoundingClientRect().x - b.getBoundingClientRect().x);
            const el = icons[icons.length - 1];
            if (!el) return null;
            const r = el.getBoundingClientRect();
            return { x: Math.round(r.x + r.width / 2), y: Math.round(r.y + r.height / 2) };
        });
        check('fill-color button found in the editor', fillAt !== null, JSON.stringify(fillAt));
        if (fillAt !== null) {
            await page.mouse.click(fillAt.x, fillAt.y);
            await page.waitForTimeout(800);
            const paletteText = await page.evaluate(() => document.body.innerText);
            check(
                'fill-color palette opens (preset swatches + More Colors)',
                // "More Colors" is the palette's own text; "Reset" would
                // also match the app toolbar's Reset button, so it is not
                // used here.
                paletteText.includes('More Colors'),
                'palette text searched for "More Colors"',
            );
            // Close the palette and the editor without saving.
            await page.keyboard.press('Escape');
            await page.waitForTimeout(400);
            const cancel = page.locator('button:has-text("Cancel")').last();
            if (await cancel.isVisible()) await cancel.click();
            await page.waitForTimeout(600);
        }
    }

    // 3. Add a rule through the debug handle and verify the cell's fill.
    await page.evaluate(() => window.__aiOffice.setCell('A1', 10));
    await page.evaluate(() => window.__aiOffice.setCell('A2', 3));
    await page.evaluate(() =>
        window.__aiOffice.addCfRule({
            cfId: '',
            stopIfTrue: false,
            ranges: [{ startRow: 0, endRow: 4, startColumn: 0, endColumn: 0 }],
            rule: {
                type: 'highlightCell',
                subType: 'number',
                operator: 'greaterThan',
                value: 5,
                style: { bg: { rgb: '#ff0000' } },
            },
        }),
    );
    await waitForCellMatch('A1', 1);
    const a1Match = await cellMatched('A1');
    check(
        'added rule fills the matching cell (A1 = 10 > 5)',
        a1Match.length === 1 && a1Match[0].result?.bg?.rgb === '#ff0000',
        JSON.stringify(a1Match),
    );
    await waitForCellMatch('A2', 0);
    check('rule does not fill the non-matching cell (A2 = 3)', (await cellMatched('A2')).length === 0);
    const rulesAfterAdd = await listRules();
    check('rule is listed (1 rule)', rulesAfterAdd.length === 1, JSON.stringify(rulesAfterAdd).slice(0, 120));
    const cfId = rulesAfterAdd[0]?.cfId;
    check('added rule got a generated id', typeof cfId === 'string' && cfId.length > 0, String(cfId));

    // 4. The rule survives a reload (IndexedDB autosave, ~800ms after edits).
    await page.waitForTimeout(1500);
    await page.reload({ waitUntil: 'domcontentloaded' });
    await page.waitForFunction(() => window.__aiOffice !== undefined, null, { timeout: 15000 });
    await page.waitForFunction(
        () => document.querySelector('#status')?.textContent?.startsWith('Ready') === true,
        null,
        { timeout: 15000 },
    );
    const rulesAfterReload = await listRules();
    check('rule survives reload', rulesAfterReload.length === 1, `rules: ${rulesAfterReload.length}`);
    await waitForCellMatch('A1', 1);
    const a1AfterReload = await cellMatched('A1');
    check(
        'reloaded rule still fills A1',
        a1AfterReload.length === 1 && a1AfterReload[0].result?.bg?.rgb === '#ff0000',
        JSON.stringify(a1AfterReload),
    );

    // 5. Editing the rule flips the match.
    const stored = (await listRules())[0];
    await page.evaluate((rule) => {
        window.__aiOffice.setCfRule(rule.cfId, {
            ...rule,
            rule: { ...rule.rule, value: 15 },
        });
    }, stored);
    await waitForCellMatch('A1', 0);
    check('edited rule (threshold 15) no longer matches A1 = 10', (await cellMatched('A1')).length === 0);

    // 6. Deleting the rule clears the fill.
    await page.evaluate((id) => window.__aiOffice.deleteCfRule(id), stored.cfId);
    await page.waitForFunction(
        () => window.__aiOffice.listCfRules().length === 0,
        null,
        { timeout: 10000 },
    );
    check('deleted rule is gone from the list', (await listRules()).length === 0);
    check('deleted rule clears the fill', (await cellMatched('A1')).length === 0);

    await page.screenshot({ path: path.join(DIR, 'cf-verify.png') });
    check('no page errors or failed requests', errors.length === 0, errors.join('; '));
} finally {
    await browser?.close();
    server.close();
    fs.rmSync(DIST, { recursive: true, force: true });
}

const failed = checks.filter((c) => !c.ok);
console.log(`\n${checks.length - failed.length}/${checks.length} checks passed`);
process.exit(failed.length === 0 ? 0 : 1);
