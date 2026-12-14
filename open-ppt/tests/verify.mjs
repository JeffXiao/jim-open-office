/**
 * Open PPT served-build verification harness.
 *
 * Serves dist/ under the GitHub Pages base path, drives the real app in
 * Chromium, and checks the V1 contract end to end: blank deck, open a
 * generated sample .pptx, edit (add a slide), download, reopen the
 * downloaded bytes with the engine core, autosave restore after reload,
 * invalid/oversized rejection, present mode, and zero external requests.
 *
 * Run after `npm run build`:  npm run verify
 */
import { chromium } from 'playwright';
import http from 'node:http';
import { mkdir, readFile, truncate, writeFile } from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { PptxHandler } from 'ooxml-core/pptx';

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, '..', 'dist');
const downloadsDir = path.join(here, 'downloads');
const BASE = '/jim-open-office/open-ppt/';
const MAX_FILE_BYTES = 50 * 1024 * 1024;

let checks = 0;
let failures = 0;
function check(name, condition, detail = '') {
    checks += 1;
    if (condition) {
        console.log(`  ok ${checks} - ${name}`);
    } else {
        failures += 1;
        console.log(`  FAIL ${checks} - ${name}${detail ? ` (${detail})` : ''}`);
    }
}

async function makeSampleDeck() {
    const { handler, data, createSlide } = await PptxHandler.createBlank({
        title: 'Open PPT Sample',
    });
    data.slides.push(
        createSlide('Title Slide')
            .addText('Open PPT Sample', { fontSize: 40, x: 80, y: 80, width: 900, height: 80 })
            .addText('Round trip works', { fontSize: 24, x: 80, y: 190, width: 900, height: 60 })
            .build(),
        createSlide('Title Slide')
            .addText('Second slide', { fontSize: 36, x: 80, y: 80, width: 900, height: 80 })
            .build(),
    );
    return handler.save(data.slides);
}

const MIME = {
    '.html': 'text/html',
    '.js': 'text/javascript',
    '.css': 'text/css',
    '.svg': 'image/svg+xml',
    '.png': 'image/png',
};

async function startServer() {
    const server = http.createServer(async (req, res) => {
        try {
            let pathname = decodeURIComponent(new URL(req.url, 'http://localhost').pathname);
            if (!pathname.startsWith(BASE)) {
                res.writeHead(404).end('not found');
                return;
            }
            pathname = pathname.slice(BASE.length) || 'index.html';
            const filePath = path.join(root, pathname);
            if (!filePath.startsWith(root)) {
                res.writeHead(403).end('forbidden');
                return;
            }
            const data = await readFile(filePath);
            res.writeHead(200, {
                'content-type': MIME[path.extname(filePath)] ?? 'application/octet-stream',
            });
            res.end(data);
        } catch {
            res.writeHead(404).end('not found');
        }
    });
    await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
    return { server, url: `http://127.0.0.1:${server.address().port}${BASE}` };
}

async function waitForStatus(page, pattern, timeout = 30000) {
    await page.waitForFunction(
        (source) => new RegExp(source).test(document.querySelector('#status')?.textContent ?? ''),
        pattern.source,
        { timeout },
    );
}

await mkdir(downloadsDir, { recursive: true });
const sampleBytes = await makeSampleDeck();
const samplePath = path.join(downloadsDir, 'sample.pptx');
await writeFile(samplePath, sampleBytes);
check('generated sample deck is a ZIP package', sampleBytes[0] === 0x50 && sampleBytes[1] === 0x4b);

const { server, url } = await startServer();
const browser = await chromium.launch();
const context = await browser.newContext({
    viewport: { width: 1440, height: 900 },
    acceptDownloads: true,
});
const page = await context.newPage();
const pageErrors = [];
const externalRequests = [];
page.on('pageerror', (error) => pageErrors.push(error.message));
page.on('request', (request) => {
    const requestUrl = request.url();
    if (
        !requestUrl.startsWith('http://127.0.0.1:') &&
        !requestUrl.startsWith('data:') &&
        !requestUrl.startsWith('blob:')
    ) {
        externalRequests.push(requestUrl);
    }
});

try {
    await page.goto(url);
    await waitForStatus(page, /Autosaved locally|New presentation ready/);
    check('page title names Open PPT', (await page.title()).includes('Open PPT'), await page.title());
    check('header brands Open PPT', (await page.locator('.brand h1').innerText()) === 'Open PPT');
    const headerLayout = await page.evaluate(() => {
        const brand = document.querySelector('.brand h1')?.getBoundingClientRect();
        const deckLine = document.querySelector('.brand p')?.getBoundingClientRect();
        const header = document.querySelector('.app-header')?.getBoundingClientRect();
        const primary = document.querySelector('[data-pptx-chrome="ribbon-primary"]');
        const tabs = document.querySelector('pptx-ui-ribbon-tabs')?.getBoundingClientRect();
        return {
            deckLineBesideBrand: Boolean(
                brand && deckLine && deckLine.left > brand.right && Math.abs(deckLine.top - brand.top) < 12,
            ),
            primaryStripHidden: !primary || getComputedStyle(primary).display === 'none',
            tabsDirectlyBelowHeader: Boolean(header && tabs && Math.abs(tabs.top - header.bottom) <= 2),
            detail: { brand, deckLine, header, tabs },
        };
    });
    check('suite/deck line sits beside Open PPT', headerLayout.deckLineBesideBrand, JSON.stringify(headerLayout.detail));
    check('empty engine primary strip is removed', headerLayout.primaryStripHidden);
    check('ribbon tabs sit directly below the header', headerLayout.tabsDirectlyBelowHeader, JSON.stringify(headerLayout.detail));
    for (const action of ['new', 'open', 'download', 'present']) {
        check(
            `host action "${action}" is visible`,
            await page.locator(`[data-action="${action}"]`).isVisible(),
        );
    }
    await page.waitForFunction(
        () =>
            [...document.querySelectorAll('*')].some(
                (el) =>
                    el.children.length === 0 &&
                    el.textContent === 'Untitled presentation' &&
                    el.getBoundingClientRect().width > 200,
            ),
        undefined,
        { timeout: 30000 },
    );
    check('blank deck slide is visible', true);
    check(
        'editor ribbon is visible',
        await page.getByText('New Slide', { exact: true }).first().isVisible(),
    );

    // Open the generated sample through the host file input.
    await page.locator('#open-file-input').setInputFiles(samplePath);
    await waitForStatus(page, /Opened “sample\.pptx”|Autosaved locally/);
    await page.getByText('Open PPT Sample', { exact: true }).first().waitFor({ timeout: 30000 });
    await page.waitForFunction(
        () => document.querySelector('#deck-name')?.textContent === 'sample.pptx',
        undefined,
        { timeout: 30000 },
    );
    check('opened sample slide text is visible', true);
    check(
        'deck name shows the opened file',
        (await page.locator('#deck-name').innerText()) === 'sample.pptx',
    );
    check(
        'sample second slide thumbnail is visible',
        await page.getByText('Second slide', { exact: true }).first().isVisible(),
    );

    // Edit: add a slide from the thumbnail rail.
    await page.getByText('Add Slide', { exact: true }).last().click();
    await page.waitForFunction(
        () => document.title.startsWith('•'),
        undefined,
        { timeout: 30000 },
    );
    check('adding a slide marks the deck dirty', true);
    await waitForStatus(page, /Autosaved locally/);
    check('edit autosaved locally', true);

    // Download and reopen the bytes with the engine core.
    const downloadPromise = page.waitForEvent('download', { timeout: 30000 });
    await page.locator('[data-action="download"]').click();
    const download = await downloadPromise;
    check('download keeps the deck file name', download.suggestedFilename() === 'sample.pptx', download.suggestedFilename());
    const downloadedPath = path.join(downloadsDir, 'downloaded.pptx');
    await download.saveAs(downloadedPath);
    const downloadedBytes = await readFile(downloadedPath);
    check(
        'downloaded file is a ZIP package',
        downloadedBytes[0] === 0x50 && downloadedBytes[1] === 0x4b && downloadedBytes[2] === 0x03,
    );
    const reopenHandler = new PptxHandler();
    const reopened = await reopenHandler.load(
        downloadedBytes.buffer.slice(
            downloadedBytes.byteOffset,
            downloadedBytes.byteOffset + downloadedBytes.byteLength,
        ),
    );
    check('downloaded deck reopens with three slides', reopened.slides.length === 3, String(reopened.slides.length));
    check(
        'downloaded deck keeps sample text',
        JSON.stringify(reopened.slides).includes('Open PPT Sample'),
    );

    // Reload: host autosave restores the sample deck.
    await page.reload();
    await waitForStatus(page, /Restored autosaved|Autosaved locally/);
    await page.getByText('Open PPT Sample', { exact: true }).first().waitFor({ timeout: 30000 });
    check('autosave restores the deck after reload', true);
    check(
        'restored deck name is preserved',
        (await page.locator('#deck-name').innerText()) === 'sample.pptx',
    );

    // Invalid file: clear error, current deck unchanged.
    await page.locator('#open-file-input').setInputFiles({
        name: 'not-a-deck.pptx',
        mimeType: 'application/octet-stream',
        buffer: Buffer.from('this is not a presentation'),
    });
    await waitForStatus(page, /not a valid Office Open XML/);
    check('invalid .pptx is rejected with a clear error', true);
    check(
        'invalid file leaves the current deck in place',
        (await page.locator('#deck-name').innerText()) === 'sample.pptx',
    );

    // Oversized file: rejected by size before reading.
    const hugePath = path.join(downloadsDir, 'huge.pptx');
    await writeFile(hugePath, '');
    await truncate(hugePath, MAX_FILE_BYTES + 1);
    await page.locator('#open-file-input').setInputFiles(hugePath);
    await waitForStatus(page, /over Open PPT's 50\.0 MiB limit/);
    check('oversized file is rejected by the size cap', true);

    // New presentation replaces the clean restored deck.
    await page.locator('[data-action="new"]').click();
    await waitForStatus(page, /New presentation ready|Autosaved locally/);
    await page.getByText('Untitled presentation', { exact: true }).first().waitFor({ timeout: 30000 });
    check('New creates a blank Open PPT deck', true);

    // Present mode starts without an error status.
    await page.locator('[data-action="present"]').click();
    await page.waitForTimeout(1500);
    const presenting = await page.evaluate(() => document.fullscreenElement !== null);
    const statusAfterPresent = await page.locator('#status').innerText();
    check(
        'Present starts presentation mode',
        presenting || !/could not/i.test(statusAfterPresent),
        statusAfterPresent,
    );
    await page.keyboard.press('Escape');
    await page.waitForTimeout(500);

    check('no page errors', pageErrors.length === 0, pageErrors.join('; '));
    check('no external requests', externalRequests.length === 0, externalRequests.join(', '));
    await page.screenshot({ path: path.join(here, 'openppt-verify.png'), fullPage: true });
} finally {
    await browser.close();
    server.close();
}

console.log(`\nOpen PPT verify: ${checks - failures}/${checks} checks passed`);
if (failures > 0) {
    process.exit(1);
}
