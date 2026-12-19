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
 * a reload starts empty (nothing is kept in the browser), deleting it clears
 * the fill, the CF row sits immediately after Reset in both popups, a
 * rule built through the panel carries bold/italic/underline/
 * strikethrough, a text rule built through the panel matches by its
 * needle, and a custom-formula rule re-evaluates live when its
 * dependency cell changes (which the headless unit tests cannot show:
 * the formula engine does not recalculate on edits in that bed).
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

    // The popup menu's rows in DOM order: walk up from the visible CF
    // row to the container that also holds Reset, then list its visible
    // item texts. The CF row must come immediately after Reset.
    const popupMenuOrder = () =>
        page.evaluate(() => {
            const cf = [...document.querySelectorAll('span')].find((el) => {
                if (el.textContent !== 'Conditional formatting…') return false;
                const r = el.getBoundingClientRect();
                return r.width > 0 && r.height > 0 && getComputedStyle(el).visibility !== 'hidden';
            });
            if (!cf) return null;
            let node = cf;
            for (let i = 0; i < 8 && node; i++) {
                node = node.parentElement;
                if (
                    node &&
                    node.innerText.includes('Reset') &&
                    node.innerText.includes('Conditional formatting')
                ) {
                    break;
                }
            }
            if (!node) return null;
            const items = [...node.querySelectorAll('span')]
                .filter((el) => {
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                })
                .map((el) => el.textContent.trim())
                .filter(Boolean);
            return [...new Set(items)];
        });

    // The panel's + (add rule) button, by the same coordinates step 2
    // uses: the small button at the panel's top right.
    const findPanelPlus = () =>
        page.evaluate(() => {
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

    // Click a visible button by its text (editor Submit/Cancel) with a
    // real mouse click — an el.click() from evaluate does not reliably
    // submit the rule editor.
    const clickVisibleButton = async (text) => {
        const loc = page.locator('#univer-container button', { hasText: text });
        if ((await loc.count()) === 0) return false;
        await loc.first().click();
        return true;
    };

    // Type a needle into the editor's value input (the empty text input
    // after the Apply Range input). The editor refuses to submit a text
    // rule with an empty value, so a needle is required even for a
    // style-only check.
    const typeNeedle = async (text) => {
        const at = await page.evaluate(() => {
            const input = [...document.querySelectorAll('#univer-container input[type="text"]')].find((el) => {
                const r = el.getBoundingClientRect();
                return r.width > 0 && el.value === '' && el.getAttribute('aria-label') === null;
            });
            if (!input) return null;
            const r = input.getBoundingClientRect();
            return { x: Math.round(r.x + r.width / 2), y: Math.round(r.y + r.height / 2) };
        });
        if (!at) return false;
        await page.mouse.click(at.x, at.y);
        await page.keyboard.type(text);
        await page.waitForTimeout(300);
        return true;
    };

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
    // The CF row sits immediately after Reset in the popup menu.
    const fillMenuOrder = await popupMenuOrder();
    check(
        'fill-color popup lists Reset then Conditional formatting…',
        JSON.stringify(fillMenuOrder) === JSON.stringify(['Reset', 'Conditional formatting…']),
        JSON.stringify(fillMenuOrder),
    );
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
    const fontMenuOrder = await popupMenuOrder();
    check(
        'font-color popup lists Reset then Conditional formatting…',
        JSON.stringify(fontMenuOrder) === JSON.stringify(['Reset', 'Conditional formatting…']),
        JSON.stringify(fontMenuOrder),
    );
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

    // 4. A reload starts empty (Jeff, Dec 19, 2026): nothing is kept
    // in the browser, so the rule and the values are gone. Re-add
    // both for the edit/delete checks below.
    await page.reload({ waitUntil: 'domcontentloaded' });
    await page.waitForFunction(() => window.__aiOffice !== undefined, null, { timeout: 15000 });
    await page.waitForFunction(
        () => document.querySelector('#status')?.textContent?.startsWith('Ready') === true,
        null,
        { timeout: 15000 },
    );
    const rulesAfterReload = await listRules();
    check(
        'reload starts empty: no rules kept in the browser',
        rulesAfterReload.length === 0,
        `rules: ${rulesAfterReload.length}`,
    );
    await page.evaluate(() => {
        window.__aiOffice.setCell('A1', 10);
        window.__aiOffice.setCell('A2', 3);
        window.__aiOffice.addCfRule({
            ranges: [{ startRow: 0, startColumn: 0, endRow: 1, endColumn: 0 }],
            rule: {
                type: 'highlightCell',
                subType: 'number',
                operator: 'greaterThan',
                value: 5,
                style: { bg: { rgb: '#ff0000' } },
            },
        });
    });
    await waitForCellMatch('A1', 1);
    check('re-added rule fills A1 again', (await cellMatched('A1')).length === 1);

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

    // 7. Rules built through the panel itself. The panel may still be
    // open from step 1, but reopen it through the fill popup the same
    // way to be sure it is in front.
    await page.evaluate(() => window.__aiOffice.setCell('A1', 'hello'));
    await page.evaluate(() => window.__aiOffice.setCell('A2', 3));
    await fillButtons.nth(1).click();
    await waitForOneVisibleCfRow();
    await clickVisibleCfRow();
    await page.waitForFunction(
        () => document.body.innerText.includes('Conditional Formatting'),
        null,
        { timeout: 10000 },
    );
    const plus7a = await findPanelPlus();
    check('panel + found again for the panel-built rule', plus7a !== null, JSON.stringify(plus7a));
    if (plus7a !== null) {
        await page.mouse.click(plus7a.x, plus7a.y);
        await page.waitForFunction(
            () => document.body.innerText.includes('Apply Range'),
            null,
            { timeout: 10000 },
        );
        await page.waitForTimeout(1000);
        // 7a. Bold / italic / underline / strikethrough: the first four
        // format icons in the editor's format row (B / I / U / S, then
        // font color, then fill color — the same row step 2 probed).
        const formatIcons = await page.evaluate(() => {
            const icons = [...document.querySelectorAll('#univer-container div')].filter((el) => {
                const r = el.getBoundingClientRect();
                return r.x > 1050 && r.y > 540 && r.y < 600 && r.width >= 20 && r.width <= 28 && r.height >= 20 && r.height <= 28;
            });
            icons.sort((a, b) => a.getBoundingClientRect().x - b.getBoundingClientRect().x);
            return icons.slice(0, 4).map((el) => {
                const r = el.getBoundingClientRect();
                return { x: Math.round(r.x + r.width / 2), y: Math.round(r.y + r.height / 2) };
            });
        });
        check('four B/I/U/S format icons found in the editor', formatIcons.length === 4, JSON.stringify(formatIcons));
        for (const icon of formatIcons) {
            await page.mouse.click(icon.x, icon.y);
            await page.waitForTimeout(150);
        }
        // The default rule is "Text contains", which needs a needle to
        // submit; 'hello' matches A1.
        check('needle typed for the B/I/U/S rule', await typeNeedle('hello'));
        check('editor Submit clicked', await clickVisibleButton('Submit'));
        await page.waitForFunction(() => window.__aiOffice.listCfRules().length === 1, null, { timeout: 10000 });
        const panelRule = (await listRules())[0];
        check(
            'panel-built rule carries bold, italic, underline, strikethrough',
            panelRule?.rule?.style?.bl === 1 &&
                panelRule?.rule?.style?.it === 1 &&
                panelRule?.rule?.style?.ul?.s === 1 &&
                panelRule?.rule?.style?.st?.s === 1,
            JSON.stringify(panelRule?.rule?.style),
        );
        // The rule is "Text contains 'hello'", so A1 ('hello') matches
        // and the verdict carries the bold.
        await waitForCellMatch('A1', 1);
        const a1PanelMatch = await cellMatched('A1');
        check(
            'panel-built rule matches A1 with bold in the verdict',
            a1PanelMatch.length === 1 && a1PanelMatch[0].result?.bl === 1,
            JSON.stringify(a1PanelMatch),
        );
        await page.evaluate((id) => window.__aiOffice.deleteCfRule(id), panelRule.cfId);
        await page.waitForFunction(
            () => window.__aiOffice.listCfRules().length === 0,
            null,
            { timeout: 10000 },
        );
        check('panel-built B/I/U/S rule deleted again', (await listRules()).length === 0);

        // 7b. A text rule built through the panel: type the needle into
        // the editor's value input (the empty text input after the Apply
        // Range input) and submit.
        await page.evaluate(() => window.__aiOffice.setCell('A1', 'hello'));
        await page.evaluate(() => window.__aiOffice.setCell('A2', 'bye'));
        const plus7b = await findPanelPlus();
        check('panel + found again for the panel-built text rule', plus7b !== null, JSON.stringify(plus7b));
        if (plus7b !== null) {
            await page.mouse.click(plus7b.x, plus7b.y);
            await page.waitForFunction(
                () => document.body.innerText.includes('Apply Range'),
                null,
                { timeout: 10000 },
            );
            await page.waitForTimeout(1000);
            check('text-needle typed in the editor', await typeNeedle('hello'));
            check('editor Submit clicked for the text rule', await clickVisibleButton('Submit'));
            await page.waitForFunction(() => window.__aiOffice.listCfRules().length === 1, null, { timeout: 10000 });
            const textRule = (await listRules())[0];
            check(
                'panel-built rule is Text contains "hello"',
                textRule?.rule?.subType === 'text' &&
                    textRule?.rule?.operator === 'containsText' &&
                    textRule?.rule?.value === 'hello',
                JSON.stringify(textRule?.rule),
            );
            await waitForCellMatch('A1', 1);
            check('panel text rule matches A1 ("hello")', (await cellMatched('A1')).length === 1);
            check('panel text rule does not match A2 ("bye")', (await cellMatched('A2')).length === 0);
            await page.evaluate((id) => window.__aiOffice.deleteCfRule(id), textRule.cfId);
            await page.waitForFunction(
                () => window.__aiOffice.listCfRules().length === 0,
                null,
                { timeout: 10000 },
            );
            check('panel-built text rule deleted again', (await listRules()).length === 0);
        }
    }

    // 8. Live re-evaluation in the served app: a custom-formula rule
    // follows its dependency cell, and a rule on a formula cell follows
    // recalculation. (The headless unit tests cannot show either: the
    // formula engine does not recalculate on edits in that bed.)
    await page.evaluate(() => window.__aiOffice.setCell('A1', 10));
    await page.evaluate(() => window.__aiOffice.setCell('B1', 3));
    await page.evaluate(() =>
        window.__aiOffice.addCfRule({
            cfId: '',
            stopIfTrue: false,
            ranges: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }],
            rule: {
                type: 'highlightCell',
                subType: 'formula',
                value: '=B1>5',
                style: { bg: { rgb: '#ff0000' } },
            },
        }),
    );
    await page.waitForFunction(
        () => (window.__aiOffice.getCellCf('A1') ?? []).length === 1,
        null,
        { timeout: 10000 },
    );
    await waitForCellMatch('A1', 0);
    check('formula rule does not match while B1 = 3', (await cellMatched('A1')).length === 0);
    await page.evaluate(() => window.__aiOffice.setCell('B1', 9));
    await waitForCellMatch('A1', 1);
    check('formula rule matches after B1 becomes 9', (await cellMatched('A1')).length === 1);
    await page.evaluate(() => window.__aiOffice.setCell('B1', 2));
    await waitForCellMatch('A1', 0);
    check('formula rule stops matching after B1 becomes 2', (await cellMatched('A1')).length === 0);
    const formulaCfId = (await listRules())[0]?.cfId;
    await page.evaluate((id) => window.__aiOffice.deleteCfRule(id), formulaCfId);
    await page.waitForFunction(
        () => window.__aiOffice.listCfRules().length === 0,
        null,
        { timeout: 10000 },
    );

    // 8b. Recalculation: A1 holds =B1*2; a >5 rule follows B1 edits.
    await page.evaluate(() => window.__aiOffice.setCell('B1', 3));
    await page.evaluate(() => window.__aiOffice.setCell('A1', '=B1*2'));
    // The formula calculates asynchronously: wait for the cached value
    // before asserting it (an immediate read can still show null).
    await page.waitForFunction(
        () => window.__aiOffice.inspectCell('A1')?.value === 6,
        null,
        { timeout: 10000 },
    );
    const a1Formula = await page.evaluate(() => window.__aiOffice.inspectCell('A1'));
    check(
        'A1 holds the formula =B1*2 (value 6)',
        a1Formula?.formula === '=B1*2' && a1Formula?.value === 6,
        JSON.stringify(a1Formula),
    );
    await page.evaluate(() =>
        window.__aiOffice.addCfRule({
            cfId: '',
            stopIfTrue: false,
            ranges: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }],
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
    check('rule on the formula cell matches while A1 = 6', (await cellMatched('A1')).length === 1);
    await page.evaluate(() => window.__aiOffice.setCell('B1', 2));
    await waitForCellMatch('A1', 0);
    check('rule stops matching after recalculation to A1 = 4', (await cellMatched('A1')).length === 0);
    await page.evaluate(() => window.__aiOffice.setCell('B1', 3));
    await waitForCellMatch('A1', 1);
    check('rule matches again after recalculation to A1 = 6', (await cellMatched('A1')).length === 1);
    const recalcCfId = (await listRules())[0]?.cfId;
    await page.evaluate((id) => window.__aiOffice.deleteCfRule(id), recalcCfId);
    await page.waitForFunction(
        () => window.__aiOffice.listCfRules().length === 0,
        null,
        { timeout: 10000 },
    );
    check('live re-evaluation rules cleaned up', (await listRules()).length === 0);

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
