/**
 * Open Word served-build verification harness.
 *
 * Serves dist/ under the GitHub Pages base path, drives the real app in
 * Chromium, and checks the V1 contract end to end: blank document,
 * typing, download, reopening the downloaded bytes, opening a generated
 * sample .docx with known text/formatting, replace confirmation,
 * autosave restore after reload, invalid/oversized rejection, header
 * layout, and zero external requests (SuperDoc telemetry must stay off).
 *
 * The sample .docx is generated here as a minimal OOXML package (stored
 * ZIP entries with real CRCs), and downloaded files are verified by
 * unzipping word/document.xml — no personal files, no extra dependency.
 *
 * Run after `npm run build`:  npm run verify
 */
import { chromium } from 'playwright';
import http from 'node:http';
import { mkdir, readFile, truncate, writeFile } from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { inflateRawSync } from 'node:zlib';

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, '..', 'dist');
const downloadsDir = path.join(here, 'downloads');
const BASE = '/jim-open-office/open-word/';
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

// --- Minimal OOXML fixture -------------------------------------------------

const CRC_TABLE = (() => {
    const table = new Int32Array(256);
    for (let n = 0; n < 256; n += 1) {
        let c = n;
        for (let k = 0; k < 8; k += 1) {
            c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
        }
        table[n] = c;
    }
    return table;
})();

function crc32(bytes) {
    let crc = 0xffffffff;
    for (const byte of bytes) {
        crc = CRC_TABLE[(crc ^ byte) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
}

/** Build a stored-entry ZIP package from [name, text] pairs. */
function makeZip(entries) {
    const encoder = new TextEncoder();
    const localParts = [];
    const centralParts = [];
    let localOffset = 0;
    for (const [name, text] of entries) {
        const nameBytes = encoder.encode(name);
        const data = encoder.encode(text);
        const crc = crc32(data);

        const local = new DataView(new ArrayBuffer(30));
        local.setUint32(0, 0x04034b50, true);
        local.setUint16(4, 20, true);
        local.setUint32(14, crc, true);
        local.setUint32(18, data.length, true);
        local.setUint32(22, data.length, true);
        local.setUint16(26, nameBytes.length, true);
        localParts.push(Buffer.from(local.buffer), nameBytes, data);

        const central = new DataView(new ArrayBuffer(46));
        central.setUint32(0, 0x02014b50, true);
        central.setUint16(4, 20, true);
        central.setUint16(6, 20, true);
        central.setUint32(16, crc, true);
        central.setUint32(20, data.length, true);
        central.setUint32(24, data.length, true);
        central.setUint16(28, nameBytes.length, true);
        central.setUint32(42, localOffset, true);
        centralParts.push(Buffer.from(central.buffer), nameBytes);

        localOffset += 30 + nameBytes.length + data.length;
    }
    const centralBytes = Buffer.concat(centralParts);
    const eocd = new DataView(new ArrayBuffer(22));
    eocd.setUint32(0, 0x06054b50, true);
    eocd.setUint16(8, entries.length, true);
    eocd.setUint16(10, entries.length, true);
    eocd.setUint32(12, centralBytes.length, true);
    eocd.setUint32(16, localOffset, true);
    return Buffer.concat([...localParts, centralBytes, Buffer.from(eocd.buffer)]);
}

function makeSampleDocx() {
    const documentXml =
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
        '<w:body>' +
        '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>' +
        '<w:r><w:t>Open Word Sample</w:t></w:r></w:p>' +
        '<w:p><w:r><w:t xml:space="preserve">Round trip </w:t></w:r>' +
        '<w:r><w:rPr><w:b/></w:rPr><w:t>works</w:t></w:r>' +
        '<w:r><w:t xml:space="preserve"> for Test User.</w:t></w:r></w:p>' +
        '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
        '<w:r><w:t>First bullet</w:t></w:r></w:p>' +
        '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
        '<w:r><w:t>Second bullet</w:t></w:r></w:p>' +
        '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>' +
        '</w:body></w:document>';
    const stylesXml =
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
        '<w:docDefaults><w:rPrDefault><w:rPr>' +
        '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/>' +
        '</w:rPr></w:rPrDefault></w:docDefaults>' +
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">' +
        '<w:name w:val="Normal"/></w:style>' +
        '<w:style w:type="paragraph" w:styleId="Heading1">' +
        '<w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>' +
        '<w:pPr><w:spacing w:before="480" w:after="120"/></w:pPr>' +
        '<w:rPr><w:b/><w:sz w:val="40"/><w:color w:val="2B579A"/></w:rPr></w:style>' +
        '</w:styles>';
    const numberingXml =
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
        '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0">' +
        '<w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/>' +
        '<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>' +
        '</w:lvl></w:abstractNum>' +
        '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>';
    return makeZip([
        [
            '[Content_Types].xml',
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
                '<Default Extension="xml" ContentType="application/xml"/>' +
                '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
                '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
                '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>' +
                '</Types>',
        ],
        [
            '_rels/.rels',
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
                '</Relationships>',
        ],
        ['word/document.xml', documentXml],
        [
            'word/_rels/document.xml.rels',
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>' +
                '</Relationships>',
        ],
        ['word/styles.xml', stylesXml],
        ['word/numbering.xml', numberingXml],
    ]);
}

/** Extract one entry's text from a ZIP package via its central directory. */
function unzipEntryText(bytes, wantedName) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    let eocd = -1;
    for (let offset = bytes.length - 22; offset >= 0; offset -= 1) {
        if (view.getUint32(offset, true) === 0x06054b50) {
            eocd = offset;
            break;
        }
    }
    if (eocd < 0) return null;
    const count = view.getUint16(eocd + 10, true);
    let offset = view.getUint32(eocd + 16, true);
    const decoder = new TextDecoder();
    for (let index = 0; index < count; index += 1) {
        const method = view.getUint16(offset + 10, true);
        const compressedSize = view.getUint32(offset + 20, true);
        const nameLength = view.getUint16(offset + 28, true);
        const extraLength = view.getUint16(offset + 30, true);
        const commentLength = view.getUint16(offset + 32, true);
        const localOffset = view.getUint32(offset + 42, true);
        const name = decoder.decode(bytes.subarray(offset + 46, offset + 46 + nameLength));
        if (name === wantedName) {
            const localNameLength = view.getUint16(localOffset + 26, true);
            const localExtraLength = view.getUint16(localOffset + 28, true);
            const dataStart = localOffset + 30 + localNameLength + localExtraLength;
            const compressed = bytes.subarray(dataStart, dataStart + compressedSize);
            const data = method === 8 ? inflateRawSync(compressed) : Buffer.from(compressed);
            return data.toString('utf-8');
        }
        offset += 46 + nameLength + extraLength + commentLength;
    }
    return null;
}

// --- Static server for the production build --------------------------------

const MIME = {
    '.html': 'text/html',
    '.js': 'text/javascript',
    '.mjs': 'text/javascript',
    '.css': 'text/css',
    '.svg': 'image/svg+xml',
    '.png': 'image/png',
    '.json': 'application/json',
    '.woff2': 'font/woff2',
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

async function waitForStatus(page, pattern, timeout = 60000) {
    await page.waitForFunction(
        (source) => new RegExp(source).test(document.querySelector('#status')?.textContent ?? ''),
        pattern.source,
        { timeout },
    );
}

async function editorText(page) {
    return page.evaluate(() => document.querySelector('#editor-host')?.textContent ?? '');
}

async function waitForEditorText(page, text, timeout = 60000) {
    await page.waitForFunction(
        (wanted) =>
            (document.querySelector('#editor-host')?.textContent ?? '').includes(wanted),
        text,
        { timeout },
    );
}

await mkdir(downloadsDir, { recursive: true });
const sampleBytes = makeSampleDocx();
const samplePath = path.join(downloadsDir, 'sample.docx');
await writeFile(samplePath, sampleBytes);
check(
    'generated sample document is a ZIP package',
    sampleBytes[0] === 0x50 && sampleBytes[1] === 0x4b,
);
check(
    'sample document.xml carries the known text',
    (unzipEntryText(sampleBytes, 'word/document.xml') ?? '').includes('Open Word Sample'),
);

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
    await waitForStatus(page, /New document ready|Autosaved locally/);
    check('page title names Open Word', (await page.title()).includes('Open Word'), await page.title());
    check('header brands Open Word', (await page.locator('.brand h1').innerText()) === 'Open Word');
    const headerLayout = await page.evaluate(() => {
        const brand = document.querySelector('.brand h1')?.getBoundingClientRect();
        const docLine = document.querySelector('.brand p')?.getBoundingClientRect();
        const header = document.querySelector('.app-header')?.getBoundingClientRect();
        const toolbar = document.querySelector('#toolbar-host')?.getBoundingClientRect();
        return {
            docLineBesideBrand: Boolean(
                brand && docLine && docLine.left > brand.right && Math.abs(docLine.top - brand.top) < 12,
            ),
            toolbarDirectlyBelowHeader: Boolean(
                header && toolbar && Math.abs(toolbar.top - header.bottom) <= 2 && toolbar.height > 20,
            ),
            detail: { brand, docLine, header, toolbar },
        };
    });
    check('suite/document line sits beside Open Word', headerLayout.docLineBesideBrand, JSON.stringify(headerLayout.detail));
    check('toolbar sits directly below the header, no empty strip', headerLayout.toolbarDirectlyBelowHeader, JSON.stringify(headerLayout.detail));
    for (const action of ['new', 'open', 'download']) {
        check(
            `host action "${action}" is visible`,
            await page.locator(`[data-action="${action}"]`).isVisible(),
        );
    }
    check(
        'SuperDoc formatting toolbar is visible',
        (await page.evaluate(() => document.querySelector('#toolbar-host')?.innerHTML.length ?? 0)) > 1000,
    );
    check(
        'blank document starts with the default name',
        (await page.locator('#document-name').innerText()) === 'Untitled document.docx',
    );

    // Type into the blank document: dirty flag, autosave, download.
    const editorBox = await page.locator('#editor-host').boundingBox();
    await page.mouse.click(editorBox.x + editorBox.width / 2, editorBox.y + 200);
    await page.keyboard.type('Hello from Open Word');
    await page.waitForFunction(() => document.title.startsWith('•'), undefined, { timeout: 30000 });
    check('typing marks the document dirty', true);
    check('typed text is visible in the editor', (await editorText(page)).includes('Hello from Open Word'));
    await waitForStatus(page, /Autosaved locally/);
    check('edit autosaved locally', true);

    const downloadPromise = page.waitForEvent('download', { timeout: 30000 });
    await page.locator('[data-action="download"]').click();
    const download = await downloadPromise;
    check(
        'download keeps the document file name',
        download.suggestedFilename() === 'Untitled document.docx',
        download.suggestedFilename(),
    );
    const downloadedPath = path.join(downloadsDir, 'downloaded.docx');
    await download.saveAs(downloadedPath);
    const downloadedBytes = await readFile(downloadedPath);
    check(
        'downloaded file is a ZIP package',
        downloadedBytes[0] === 0x50 && downloadedBytes[1] === 0x4b && downloadedBytes[2] === 0x03,
    );
    const downloadedXml = unzipEntryText(downloadedBytes, 'word/document.xml') ?? '';
    check('downloaded .docx contains the typed text', downloadedXml.includes('Hello from Open Word'));
    await waitForStatus(page, /Saved “Untitled document\.docx”/);
    check('download clears the dirty state', !(await page.title()).startsWith('•'));

    // Replace confirmation: dirty the document, ask for New, cancel.
    await page.mouse.click(editorBox.x + editorBox.width / 2, editorBox.y + 200);
    await page.keyboard.press('End');
    await page.keyboard.type(' again');
    await page.waitForFunction(() => document.title.startsWith('•'), undefined, { timeout: 30000 });
    await page.locator('[data-action="new"]').click();
    await page.locator('#replace-dialog[open]').waitFor({ timeout: 10000 });
    check('replacing a changed document asks for confirmation', true);
    await page.locator('#replace-dialog button[value="cancel"]').click();
    await page.waitForTimeout(500);
    check(
        'cancelling keeps the current document',
        (await editorText(page)).includes('Hello from Open Word'),
    );
    await page.locator('[data-action="new"]').click();
    await page.locator('#replace-dialog[open]').waitFor({ timeout: 10000 });
    await page.locator('#replace-dialog button[value="discard"]').click();
    await waitForStatus(page, /New document ready|Autosaved locally/);
    await page.waitForFunction(
        () => !(document.querySelector('#editor-host')?.textContent ?? '').includes('Hello from Open Word'),
        undefined,
        { timeout: 30000 },
    );
    check('discarding creates a blank document', true);

    // Open the generated sample through the host file input.
    await page.locator('#open-file-input').setInputFiles(samplePath);
    await waitForEditorText(page, 'Open Word Sample');
    check('opened sample heading is visible', true);
    check('opened sample body text is visible', (await editorText(page)).includes('Round trip'));
    check('opened sample bullets are visible', (await editorText(page)).includes('First bullet'));
    await page.waitForFunction(
        () => document.querySelector('#document-name')?.textContent === 'sample.docx',
        undefined,
        { timeout: 30000 },
    );
    check('document name shows the opened file', true);
    await waitForStatus(page, /Opened “sample\.docx”|Autosaved locally/);
    // Pagination settles asynchronously after the document is ready.
    await page.waitForFunction(
        () => /1 page/.test(document.querySelector('#page-count')?.textContent ?? ''),
        undefined,
        { timeout: 30000 },
    );
    check('page count is reported', true);

    // Edit the sample, download, and verify the round-trip bytes.
    const sampleBox = await page.locator('#editor-host').boundingBox();
    await page.mouse.click(sampleBox.x + sampleBox.width / 2, sampleBox.y + 320);
    await page.keyboard.press('End');
    await page.keyboard.type(' Edited.');
    await waitForStatus(page, /Autosaved locally/);
    const sampleDownloadPromise = page.waitForEvent('download', { timeout: 30000 });
    await page.locator('[data-action="download"]').click();
    const sampleDownload = await sampleDownloadPromise;
    check(
        'sample download keeps its file name',
        sampleDownload.suggestedFilename() === 'sample.docx',
        sampleDownload.suggestedFilename(),
    );
    const sampleDownloadedPath = path.join(downloadsDir, 'sample-downloaded.docx');
    await sampleDownload.saveAs(sampleDownloadedPath);
    const sampleDownloadedXml =
        unzipEntryText(await readFile(sampleDownloadedPath), 'word/document.xml') ?? '';
    check('round-tripped .docx keeps the heading', sampleDownloadedXml.includes('Open Word Sample'));
    check('round-tripped .docx keeps the edit', sampleDownloadedXml.includes('Edited.'));
    check(
        'round-tripped .docx keeps bold formatting',
        /<w:b[\s/>]/.test(sampleDownloadedXml),
    );

    // Reopen the downloaded file through the host picker.
    await page.locator('#open-file-input').setInputFiles(sampleDownloadedPath);
    await waitForEditorText(page, 'Open Word Sample');
    check('reopened download shows the document again', true);
    // Let the debounced autosave land before reloading, so the record
    // being restored is this document under its new name.
    await waitForStatus(page, /Autosaved locally/);

    // Reload: host autosave restores the document.
    await page.reload();
    await waitForStatus(page, /Restored autosaved|Autosaved locally/);
    await waitForEditorText(page, 'Open Word Sample');
    check('autosave restores the document after reload', true);
    check(
        'restored document name is preserved',
        (await page.locator('#document-name').innerText()) === 'sample-downloaded.docx',
    );

    // Invalid file: clear error, current document unchanged.
    await page.locator('#open-file-input').setInputFiles({
        name: 'not-a-document.docx',
        mimeType: 'application/octet-stream',
        buffer: Buffer.from('this is not a document'),
    });
    await waitForStatus(page, /not a valid Office Open XML/);
    check('invalid .docx is rejected with a clear error', true);
    check(
        'invalid file leaves the current document in place',
        (await page.locator('#document-name').innerText()) === 'sample-downloaded.docx',
    );

    // Legacy .doc: rejected by the extension allowlist.
    await page.locator('#open-file-input').setInputFiles({
        name: 'legacy.doc',
        mimeType: 'application/msword',
        buffer: Buffer.from('legacy binary'),
    });
    await waitForStatus(page, /legacy \.doc is not supported/);
    check('legacy .doc is rejected with a clear error', true);

    // Oversized file: rejected by size before reading.
    const hugePath = path.join(downloadsDir, 'huge.docx');
    await writeFile(hugePath, '');
    await truncate(hugePath, MAX_FILE_BYTES + 1);
    await page.locator('#open-file-input').setInputFiles(hugePath);
    await waitForStatus(page, /over Open Word's 50\.0 MiB limit/);
    check('oversized file is rejected by the size cap', true);

    check('no page errors', pageErrors.length === 0, pageErrors.join('; '));
    check('no external requests', externalRequests.length === 0, externalRequests.join(', '));
    await page.screenshot({ path: path.join(here, 'openword-verify.png'), fullPage: true });
} finally {
    await browser.close();
    server.close();
}

console.log(`\nOpen Word verify: ${checks - failures}/${checks} checks passed`);
if (failures > 0) {
    process.exit(1);
}
