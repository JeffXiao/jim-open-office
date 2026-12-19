/**
 * Unit tests for the .xlsx importer (src/importer.ts).
 * Only the pure conversion (xlsxWorkbookToSnapshot) and the file read
 * (readXlsxFile) are tested here — both run in Node with SheetJS workbooks
 * built in memory, no browser needed. The toolbar wiring (picker, confirm
 * dialog, replace) is covered by the Playwright harness, which picks a real
 * file in a real browser.
 */
import { describe, expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { LocaleType } from '@univerjs/core';
import { extractSolverParams, readXlsxFile, xlsxWorkbookToSnapshot } from '../../src/importer';
import { snapshotToXlsxWorkbook } from '../../src/exporter';
import { buildBlankWorkbookSnapshot } from '../../src/blank-workbook';
import { CONFIG } from '../../src/config';

/** Build a SheetJS workbook from named worksheets. */
function makeWorkbook(sheets: Record<string, XLSX.WorkSheet>): XLSX.WorkBook {
    const workbook = XLSX.utils.book_new();
    for (const [name, sheet] of Object.entries(sheets)) {
        XLSX.utils.book_append_sheet(workbook, sheet, name);
    }
    return workbook;
}

/** Read one imported cell back out, without fighting the Univer types. */
function cellAt(
    snapshot: ReturnType<typeof xlsxWorkbookToSnapshot>,
    sheetIndex: number,
    row: number,
    col: number,
): { v?: unknown; f?: string; s?: string } {
    const sheetId = snapshot.sheetOrder[sheetIndex];
    const sheet = sheetId === undefined ? undefined : snapshot.sheets[sheetId];
    const cell = sheet?.cellData?.[row]?.[col] as
        | { v?: unknown; f?: string; s?: string }
        | undefined;
    return cell ?? {};
}

/** A workbook carrying exactly the given solver names (Sheet1 + Sheet2 present). */
function solverWorkbook(
    names: { Name: string; Ref: string }[],
    sheets: Record<string, XLSX.WorkSheet> = {
        Sheet1: XLSX.utils.aoa_to_sheet([[1]]),
        Sheet2: XLSX.utils.aoa_to_sheet([[2]]),
    },
): XLSX.WorkBook {
    const workbook = makeWorkbook(sheets);
    setSolverNames(workbook, names);
    return workbook;
}

/** The smallest usable Solver model: objective B1, changing A1:A2. */
const MIN_MODEL = [
    { Name: 'solver_opt', Ref: 'Sheet1!$B$1' },
    { Name: 'solver_adj', Ref: 'Sheet1!$A$1:$A$2' },
];

describe('xlsxWorkbookToSnapshot', () => {
    it('opens a file with no sheets as a blank workbook', () => {
        const snapshot = xlsxWorkbookToSnapshot(XLSX.utils.book_new());
        expect(snapshot.sheetOrder).toEqual([CONFIG.SHEET_ID]);
        expect(snapshot.sheets[CONFIG.SHEET_ID]?.cellData).toEqual({});
    });

    it('keeps numbers, strings, and booleans with their types', () => {
        const sheet = XLSX.utils.aoa_to_sheet([[42, 'hello', true, 3.5]]);
        const snapshot = xlsxWorkbookToSnapshot(makeWorkbook({ Sheet1: sheet }));
        expect(cellAt(snapshot, 0, 0, 0)).toMatchObject({ v: 42 });
        expect(cellAt(snapshot, 0, 0, 1)).toMatchObject({ v: 'hello' });
        expect(cellAt(snapshot, 0, 0, 2)).toMatchObject({ v: true });
        expect(cellAt(snapshot, 0, 0, 3)).toMatchObject({ v: 3.5 });
    });

    it('keeps a formula (with = added back) and its cached value', () => {
        const sheet = XLSX.utils.aoa_to_sheet([[2], [3]]);
        sheet['A3'] = { t: 'n', f: 'SUM(A1:A2)', v: 5 };
        const snapshot = xlsxWorkbookToSnapshot(makeWorkbook({ Sheet1: sheet }));
        expect(cellAt(snapshot, 0, 2, 0)).toMatchObject({ f: '=SUM(A1:A2)', v: 5 });
    });

    it('keeps a formula even when no cached value was stored', () => {
        const sheet: XLSX.WorkSheet = {};
        sheet['A1'] = { t: 'n', f: 'SUM(B1:B2)' };
        const snapshot = xlsxWorkbookToSnapshot(makeWorkbook({ Sheet1: sheet }));
        expect(cellAt(snapshot, 0, 0, 0).f).toBe('=SUM(B1:B2)');
        expect(cellAt(snapshot, 0, 0, 0).v).toBeUndefined();
    });

    it('turns a number-format pattern into one shared style entry', () => {
        const sheet = XLSX.utils.aoa_to_sheet([[0.05, 0.07]]);
        sheet['A1']!.z = '0.00%';
        sheet['B1']!.z = '0.00%';
        const snapshot = xlsxWorkbookToSnapshot(makeWorkbook({ Sheet1: sheet }));
        const first = cellAt(snapshot, 0, 0, 0);
        const second = cellAt(snapshot, 0, 0, 1);
        expect(first.s).toBeDefined();
        expect(first.s).toBe(second.s);
        const style = first.s === undefined ? undefined : snapshot.styles[first.s];
        expect(style).toMatchObject({ n: { pattern: '0.00%' } });
    });

    it('carries column widths across', () => {
        const sheet = XLSX.utils.aoa_to_sheet([[1]]);
        const cols: XLSX.ColInfo[] = [];
        cols[0] = { wpx: 120 };
        cols[2] = { wpx: 80 };
        sheet['!cols'] = cols;
        const snapshot = xlsxWorkbookToSnapshot(makeWorkbook({ Sheet1: sheet }));
        const sheetId = snapshot.sheetOrder[0];
        const imported = sheetId === undefined ? undefined : snapshot.sheets[sheetId];
        expect(imported?.columnData).toMatchObject({ '0': { w: 120 }, '2': { w: 80 } });
    });

    it('keeps every sheet, in order, under its own name', () => {
        const snapshot = xlsxWorkbookToSnapshot(
            makeWorkbook({
                Alpha: XLSX.utils.aoa_to_sheet([[1]]),
                Beta: XLSX.utils.aoa_to_sheet([[2]]),
            }),
        );
        expect(snapshot.sheetOrder).toHaveLength(2);
        const names = snapshot.sheetOrder.map((id) => snapshot.sheets[id]?.name);
        expect(names).toEqual(['Alpha', 'Beta']);
        expect(cellAt(snapshot, 1, 0, 0)).toMatchObject({ v: 2 });
    });

    it('grows the grid past 100 rows / 26 columns when the data reaches further', () => {
        const sheet: XLSX.WorkSheet = {};
        sheet['A151'] = { t: 'n', v: 1 };
        sheet['AA1'] = { t: 'n', v: 2 };
        const snapshot = xlsxWorkbookToSnapshot(makeWorkbook({ Sheet1: sheet }));
        const sheetId = snapshot.sheetOrder[0];
        const imported = sheetId === undefined ? undefined : snapshot.sheets[sheetId];
        expect(imported?.rowCount).toBe(151);
        expect(imported?.columnCount).toBe(27);
    });

    it('grows the grid to the widest column with an explicit width, past the data', () => {
        // Data only in A1, but the file sizes columns out to AD (index
        // 29): those empty-but-sized columns are part of the layout,
        // and a grid that ends at the last cell makes them disappear.
        const sheet = XLSX.utils.aoa_to_sheet([[1]]);
        const cols: XLSX.ColInfo[] = [];
        cols[26] = { wpx: 120 };
        cols[29] = { wpx: 80 };
        sheet['!cols'] = cols;
        const snapshot = xlsxWorkbookToSnapshot(makeWorkbook({ Sheet1: sheet }));
        const sheetId = snapshot.sheetOrder[0];
        const imported = sheetId === undefined ? undefined : snapshot.sheets[sheetId];
        expect(imported?.columnCount).toBe(30);
        expect(imported?.columnData).toMatchObject({ '26': { w: 120 }, '29': { w: 80 } });
    });

    it('stays at the blank size for a small file', () => {
        const sheet = XLSX.utils.aoa_to_sheet([[1]]);
        const snapshot = xlsxWorkbookToSnapshot(makeWorkbook({ Sheet1: sheet }));
        const sheetId = snapshot.sheetOrder[0];
        const imported = sheetId === undefined ? undefined : snapshot.sheets[sheetId];
        expect(imported?.rowCount).toBe(100);
        expect(imported?.columnCount).toBe(26);
    });

    it('uses the given name as the workbook title, Untitled by default', () => {
        const workbook = makeWorkbook({ Sheet1: XLSX.utils.aoa_to_sheet([[1]]) });
        expect(xlsxWorkbookToSnapshot(workbook, 'My Report').name).toBe('My Report');
        expect(xlsxWorkbookToSnapshot(workbook).name).toBe(CONFIG.WORKBOOK_NAME);
    });

    it('round-trips through the exporter: values, formulas, formats, widths', () => {
        const snapshot = buildBlankWorkbookSnapshot();
        const sheet = snapshot.sheets[CONFIG.SHEET_ID];
        if (sheet === undefined) {
            throw new Error('blank snapshot has no sheet');
        }
        sheet.cellData = {
            '0': {
                '0': { v: 2 },
                '1': { v: 0.05, s: 'pct' },
            },
            '1': { '0': { v: 5, f: '=SUM(A1:A1)' } },
        };
        snapshot.styles = { pct: { n: { pattern: '0.00%' } } };
        sheet.columnData = { '0': { w: 120 } } as typeof sheet.columnData;

        const exported = snapshotToXlsxWorkbook(snapshot);
        const roundTripped = xlsxWorkbookToSnapshot(exported);
        expect(roundTripped.sheetOrder).toHaveLength(1);
        expect(cellAt(roundTripped, 0, 0, 0)).toMatchObject({ v: 2 });
        expect(cellAt(roundTripped, 0, 1, 0)).toMatchObject({ f: '=SUM(A1:A1)', v: 5 });
        const styled = cellAt(roundTripped, 0, 0, 1);
        const pattern =
            styled.s === undefined
                ? undefined
                : (roundTripped.styles[styled.s] as { n?: { pattern?: string } } | undefined)?.n
                      ?.pattern;
        expect(pattern).toBe('0.00%');
        const outId = roundTripped.sheetOrder[0];
        const outSheet = outId === undefined ? undefined : roundTripped.sheets[outId];
        expect(outSheet?.columnData).toMatchObject({ '0': { w: 120 } });
    });

    it('keeps a formula with a string or boolean cached value', () => {
        const sheet: XLSX.WorkSheet = {};
        sheet['A1'] = { t: 's', f: 'IF(B1>0,"done","no")', v: 'done' };
        sheet['A2'] = { t: 'b', f: 'B1>0', v: true };
        const snapshot = xlsxWorkbookToSnapshot(makeWorkbook({ Sheet1: sheet }));
        expect(cellAt(snapshot, 0, 0, 0)).toMatchObject({
            f: '=IF(B1>0,"done","no")',
            v: 'done',
        });
        expect(cellAt(snapshot, 0, 1, 0)).toMatchObject({ f: '=B1>0', v: true });
    });

    it('keeps a number format on a formula cell', () => {
        const sheet: XLSX.WorkSheet = {};
        sheet['A1'] = { t: 'n', f: 'SUM(B1:B2)', v: 5, z: '0.00%' };
        const snapshot = xlsxWorkbookToSnapshot(makeWorkbook({ Sheet1: sheet }));
        const cell = cellAt(snapshot, 0, 0, 0);
        expect(cell).toMatchObject({ f: '=SUM(B1:B2)', v: 5 });
        expect(cell.s).toBeDefined();
        const style = cell.s === undefined ? undefined : snapshot.styles[cell.s];
        expect(style).toMatchObject({ n: { pattern: '0.00%' } });
    });

    it('skips a cell with neither a formula nor a value', () => {
        const sheet: XLSX.WorkSheet = {};
        sheet['A1'] = { t: 'n' };
        sheet['A2'] = { t: 'n', v: 1 };
        const snapshot = xlsxWorkbookToSnapshot(makeWorkbook({ Sheet1: sheet }));
        const sheetId = snapshot.sheetOrder[0];
        const imported = sheetId === undefined ? undefined : snapshot.sheets[sheetId];
        expect(imported?.cellData?.['0']).toBeUndefined();
        expect(cellAt(snapshot, 0, 1, 0)).toMatchObject({ v: 1 });
    });

    it('ignores an empty number-format string', () => {
        const sheet = XLSX.utils.aoa_to_sheet([[1]]);
        sheet['A1']!.z = '';
        const snapshot = xlsxWorkbookToSnapshot(makeWorkbook({ Sheet1: sheet }));
        expect(cellAt(snapshot, 0, 0, 0).s).toBeUndefined();
    });

    it("skips '!'-prefixed keys as cells", () => {
        const sheet: XLSX.WorkSheet = { A1: { t: 'n', v: 1 } };
        sheet['!ref'] = 'A1:B2';
        sheet['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 1 } }];
        const snapshot = xlsxWorkbookToSnapshot(makeWorkbook({ Sheet1: sheet }));
        const sheetId = snapshot.sheetOrder[0];
        const imported = sheetId === undefined ? undefined : snapshot.sheets[sheetId];
        expect(Object.keys(imported?.cellData ?? {})).toEqual(['0']);
        expect(cellAt(snapshot, 0, 0, 0)).toMatchObject({ v: 1 });
    });

    it('ignores a non-array !cols', () => {
        const sheet = XLSX.utils.aoa_to_sheet([[1]]);
        sheet['!cols'] = 'not an array' as unknown as XLSX.ColInfo[];
        const snapshot = xlsxWorkbookToSnapshot(makeWorkbook({ Sheet1: sheet }));
        const sheetId = snapshot.sheetOrder[0];
        const imported = sheetId === undefined ? undefined : snapshot.sheets[sheetId];
        expect(imported?.columnData).toBeUndefined();
    });

    it('omits columnData when !cols yields no usable widths', () => {
        const sheet = XLSX.utils.aoa_to_sheet([[1]]);
        const cols: XLSX.ColInfo[] = [];
        cols[0] = undefined as unknown as XLSX.ColInfo;
        cols[1] = {} as XLSX.ColInfo;
        cols[2] = { wpx: '120' } as unknown as XLSX.ColInfo;
        sheet['!cols'] = cols;
        const snapshot = xlsxWorkbookToSnapshot(makeWorkbook({ Sheet1: sheet }));
        const sheetId = snapshot.sheetOrder[0];
        const imported = sheetId === undefined ? undefined : snapshot.sheets[sheetId];
        expect(imported?.columnData).toBeUndefined();
    });

    it('keeps only !cols entries with a numeric wpx', () => {
        const sheet = XLSX.utils.aoa_to_sheet([[1]]);
        const cols: XLSX.ColInfo[] = [];
        cols[0] = undefined as unknown as XLSX.ColInfo;
        cols[1] = { wpx: 100 };
        cols[2] = { w: 50 } as unknown as XLSX.ColInfo;
        cols[3] = { wpx: '120' } as unknown as XLSX.ColInfo;
        sheet['!cols'] = cols;
        const snapshot = xlsxWorkbookToSnapshot(makeWorkbook({ Sheet1: sheet }));
        const sheetId = snapshot.sheetOrder[0];
        const imported = sheetId === undefined ? undefined : snapshot.sheets[sheetId];
        expect(imported?.columnData).toMatchObject({ '1': { w: 100 } });
    });

    it('skips a sheet whose worksheet is missing, and opens a blank workbook when all are missing', () => {
        const oneMissing = XLSX.utils.book_new();
        oneMissing.SheetNames = ['Ghost'];
        oneMissing.Sheets = {};
        expect(xlsxWorkbookToSnapshot(oneMissing).sheetOrder).toEqual([CONFIG.SHEET_ID]);
        const allMissing = XLSX.utils.book_new();
        allMissing.SheetNames = ['A', 'B'];
        allMissing.Sheets = {};
        const blank = xlsxWorkbookToSnapshot(allMissing);
        expect(blank.sheetOrder).toEqual([CONFIG.SHEET_ID]);
        expect(blank.sheets[CONFIG.SHEET_ID]?.cellData).toEqual({});
    });

    it('gives distinct number-format patterns distinct style ids', () => {
        const sheet = XLSX.utils.aoa_to_sheet([[0.05, 1234]]);
        sheet['A1']!.z = '0.00%';
        sheet['B1']!.z = '#,##0';
        const snapshot = xlsxWorkbookToSnapshot(makeWorkbook({ Sheet1: sheet }));
        const first = cellAt(snapshot, 0, 0, 0);
        const second = cellAt(snapshot, 0, 0, 1);
        expect(first.s).toBeDefined();
        expect(second.s).toBeDefined();
        expect(first.s).not.toBe(second.s);
        expect(Object.keys(snapshot.styles)).toHaveLength(2);
    });

    it('records snapshot metadata and generated sheet ids', () => {
        const snapshot = xlsxWorkbookToSnapshot(
            makeWorkbook({
                Alpha: XLSX.utils.aoa_to_sheet([[1]]),
                Beta: XLSX.utils.aoa_to_sheet([[2]]),
            }),
        );
        expect(snapshot.id).toBe(CONFIG.WORKBOOK_ID);
        expect(snapshot.appVersion).toBe(CONFIG.UNIVER_VERSION);
        expect(snapshot.locale).toBe(LocaleType.EN_US);
        expect(snapshot.sheetOrder).toEqual(['imported-sheet-1', 'imported-sheet-2']);
        expect(snapshot.sheets['imported-sheet-1']?.name).toBe('Alpha');
        expect(snapshot.sheets['imported-sheet-2']?.name).toBe('Beta');
    });

    it('opens a zero-cell worksheet as an empty 100×26 sheet', () => {
        const snapshot = xlsxWorkbookToSnapshot(makeWorkbook({ Sheet1: {} }));
        const sheetId = snapshot.sheetOrder[0];
        const imported = sheetId === undefined ? undefined : snapshot.sheets[sheetId];
        expect(imported?.cellData).toEqual({});
        expect(imported?.rowCount).toBe(100);
        expect(imported?.columnCount).toBe(26);
    });
});

/** CRC-32 (ZIP polynomial), for the hand-built ZIP below. */
function crc32(data: Uint8Array): number {
    let table: number[] | undefined;
    const t = (table ??= (() => {
        const arr: number[] = [];
        for (let n = 0; n < 256; n++) {
            let c = n;
            for (let k = 0; k < 8; k++) {
                c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
            }
            arr.push(c >>> 0);
        }
        return arr;
    })());
    let crc = 0xffffffff;
    for (const byte of data) {
        crc = t[(crc ^ byte) & 0xff]! ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
}

/**
 * A minimal valid .xlsx ZIP (stored entries, no compression) whose
 * workbook lists no sheets — the only way to reach readXlsxFile's
 * "contains no sheets" branch, since SheetJS refuses to write an
 * empty workbook ("Workbook is empty").
 */
function zeroSheetXlsxBytes(): Uint8Array<ArrayBuffer> {
    const entries: [string, string][] = [
        [
            '[Content_Types].xml',
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>',
        ],
        [
            '_rels/.rels',
            '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        ],
        [
            'xl/workbook.xml',
            '<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets/></workbook>',
        ],
        [
            'xl/_rels/workbook.xml.rels',
            '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
        ],
    ];
    const encoder = new TextEncoder();
    const chunks: Uint8Array[] = [];
    const central: Uint8Array[] = [];
    let offset = 0;
    for (const [name, text] of entries) {
        const nameBytes = encoder.encode(name);
        const data = encoder.encode(text);
        const crc = crc32(data);
        const head = new DataView(new ArrayBuffer(30));
        head.setUint32(0, 0x04034b50, true);
        head.setUint16(4, 20, true);
        head.setUint16(8, 0, true);
        head.setUint32(14, crc, true);
        head.setUint32(18, data.length, true);
        head.setUint32(22, data.length, true);
        head.setUint16(26, nameBytes.length, true);
        chunks.push(new Uint8Array(head.buffer), nameBytes, data);
        const cen = new DataView(new ArrayBuffer(46));
        cen.setUint32(0, 0x02014b50, true);
        cen.setUint16(4, 20, true);
        cen.setUint16(6, 20, true);
        cen.setUint16(10, 0, true);
        cen.setUint32(16, crc, true);
        cen.setUint32(20, data.length, true);
        cen.setUint32(24, data.length, true);
        cen.setUint16(28, nameBytes.length, true);
        cen.setUint32(42, offset, true);
        central.push(new Uint8Array(cen.buffer), nameBytes);
        offset += 30 + nameBytes.length + data.length;
    }
    const cdOffset = offset;
    const cdSize = central.reduce((n, chunk) => n + chunk.length, 0);
    const eocd = new DataView(new ArrayBuffer(22));
    eocd.setUint32(0, 0x06054b50, true);
    eocd.setUint16(8, entries.length, true);
    eocd.setUint16(10, entries.length, true);
    eocd.setUint32(12, cdSize, true);
    eocd.setUint32(16, cdOffset, true);
    const parts = [...chunks, ...central, new Uint8Array(eocd.buffer)];
    const total = parts.reduce((n, chunk) => n + chunk.length, 0);
    const out = new Uint8Array(total);
    let at = 0;
    for (const part of parts) {
        out.set(part, at);
        at += part.length;
    }
    return out;
}

describe('readXlsxFile', () => {
    it('reads a real .xlsx file and names the workbook after it', async () => {
        const workbook = makeWorkbook({ Data: XLSX.utils.aoa_to_sheet([[1, 2]]) });
        const bytes = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
        const file = new File([bytes], 'quarterly.xlsx', {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        });
        const { snapshot, solverParams } = await readXlsxFile(file);
        expect(snapshot.name).toBe('quarterly');
        expect(cellAt(snapshot, 0, 0, 0)).toMatchObject({ v: 1 });
        expect(cellAt(snapshot, 0, 0, 1)).toMatchObject({ v: 2 });
        expect(solverParams).toBeNull();
    });

    it('rejects a file that is not a spreadsheet', async () => {
        const file = new File([new Uint8Array([1, 2, 3, 4, 5])], 'bad.xlsx');
        await expect(readXlsxFile(file)).rejects.toThrow(
            '"bad.xlsx" is not a spreadsheet file.',
        );
    });

    it('rejects a file over the 50 MiB limit', async () => {
        const file = new File(
            [new Uint8Array(CONFIG.OPEN_MAX_FILE_BYTES + 1)],
            'big.xlsx',
        );
        await expect(readXlsxFile(file)).rejects.toThrow(
            'The selected spreadsheet is too large to open.',
        );
    });

    it('reads a real .xls file (OLE2 magic)', async () => {
        const workbook = makeWorkbook({ Data: XLSX.utils.aoa_to_sheet([[1, 2]]) });
        const bytes = XLSX.write(workbook, { bookType: 'xls', type: 'array' });
        const file = new File([bytes], 'old.xls');
        const { snapshot, solverParams } = await readXlsxFile(file);
        expect(snapshot.name).toBe('old');
        expect(cellAt(snapshot, 0, 0, 0)).toMatchObject({ v: 1 });
        expect(cellAt(snapshot, 0, 0, 1)).toMatchObject({ v: 2 });
        expect(solverParams).toBeNull();
    });

    it('rejects a truncated OLE2 file with the SheetJS error', async () => {
        // The magic bytes pass the format check, so the failure surfaces
        // from SheetJS itself, unwrapped.
        const file = new File(
            [new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])],
            'old.xls',
        );
        await expect(readXlsxFile(file)).rejects.toThrow('CFB file size 8 < 512');
    });

    it('rejects a valid ZIP with no sheets', async () => {
        const file = new File([zeroSheetXlsxBytes()], 'nosheets.xlsx');
        await expect(readXlsxFile(file)).rejects.toThrow(
            '"nosheets.xlsx" contains no sheets.',
        );
    });

    it('rejects an empty file and a 1-byte file', async () => {
        await expect(
            readXlsxFile(new File([new Uint8Array([])], 'empty.xlsx')),
        ).rejects.toThrow('"empty.xlsx" is not a spreadsheet file.');
        await expect(
            readXlsxFile(new File([new Uint8Array([0x50])], 'one.xlsx')),
        ).rejects.toThrow('"one.xlsx" is not a spreadsheet file.');
    });

    it("strips the extension for the workbook title ('report', '.xlsx', 'a.b.xlsx')", async () => {
        const workbook = makeWorkbook({ S: XLSX.utils.aoa_to_sheet([[1]]) });
        const bytes = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
        for (const [fileName, title] of [
            ['report', 'report'],
            ['.xlsx', '.xlsx'],
            ['a.b.xlsx', 'a.b'],
        ] as const) {
            const { snapshot } = await readXlsxFile(new File([bytes], fileName));
            expect(snapshot.name).toBe(title);
        }
    });

    it('returns the Solver model saved on a non-first sheet, unqualified', async () => {
        // Jeff, Dec 19, 2026: the model runs on the tab active at
        // Solve time, not the tab it was saved on — so a model saved
        // on Sheet2 imports as plain addresses instead of being lost.
        const workbook = makeWorkbook({
            Sheet1: XLSX.utils.aoa_to_sheet([[0]]),
            Sheet2: XLSX.utils.aoa_to_sheet([[0]]),
        });
        setSolverNames(workbook, [
            { Name: 'solver_opt', Ref: 'Sheet2!$B$1' },
            { Name: 'solver_adj', Ref: 'Sheet2!$A$1:$A$2' },
        ]);
        const bytes = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
        const { solverParams, savedSolvers } = await readXlsxFile(
            new File([bytes], 'model.xlsx'),
        );
        expect(solverParams).toMatchObject({ objective: 'B1', changing: 'A1:A2' });
        expect(savedSolvers).toEqual([]);
    });

    it('returns the Solver model when the first sheet name needs quoting', async () => {
        const workbook = makeWorkbook({ 'My Sheet': XLSX.utils.aoa_to_sheet([[0]]) });
        setSolverNames(workbook, [
            { Name: 'solver_opt', Ref: "'My Sheet'!$B$1" },
            { Name: 'solver_adj', Ref: "'My Sheet'!$A$1:$A$2" },
            { Name: 'solver_typ', Ref: '1' },
            { Name: 'solver_num', Ref: '0' },
        ]);
        const bytes = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
        const { solverParams } = await readXlsxFile(new File([bytes], 'model.xlsx'));
        expect(solverParams).toMatchObject({
            objective: 'B1',
            changing: 'A1:A2',
            goal: 'max',
        });
    });

    it('returns the saved Solver model when the file carries one', async () => {
        const workbook = makeWorkbook({ Sheet1: XLSX.utils.aoa_to_sheet([[0, 0]]) });
        setSolverNames(workbook, SOLVER_NAMES);
        const bytes = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
        const file = new File([bytes], 'model.xlsx', {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        });
        const { solverParams } = await readXlsxFile(file);
        expect(solverParams).toMatchObject({
            objective: 'BM60',
            goal: 'max',
            changing: 'BM31:BM49',
            nonNegative: true,
            method: 'grg',
        });
        expect(solverParams?.constraints).toHaveLength(3);
    });
});

/** Attach defined names to a workbook, the way Excel stores a Solver model. */
function setSolverNames(
    workbook: XLSX.WorkBook,
    names: { Name: string; Ref: string }[],
): void {
    workbook.Workbook = { ...(workbook.Workbook ?? {}), Names: names };
}

/**
 * A synthetic Solver model in the same shape as a real portfolio file
 * (objective BM60, changing BM31:BM49, three constraints) — built from
 * scratch, not copied from any real file.
 */
const SOLVER_NAMES = [
    { Name: 'solver_opt', Ref: 'Sheet1!$BM$60' },
    { Name: 'solver_adj', Ref: 'Sheet1!$BM$31:$BM$49' },
    { Name: 'solver_typ', Ref: '1' },
    { Name: 'solver_val', Ref: '0' },
    { Name: 'solver_num', Ref: '3' },
    { Name: 'solver_lhs1', Ref: 'Sheet1!$BM$31:$BM$49' },
    { Name: 'solver_rel1', Ref: '3' },
    { Name: 'solver_rhs1', Ref: '0' },
    { Name: 'solver_lhs2', Ref: 'Sheet1!$BM$50' },
    { Name: 'solver_rel2', Ref: '1' },
    { Name: 'solver_rhs2', Ref: '1' },
    { Name: 'solver_lhs3', Ref: 'Sheet1!$BM$56' },
    { Name: 'solver_rel3', Ref: '1' },
    { Name: 'solver_rhs3', Ref: '0.2' },
    { Name: 'solver_neg', Ref: '1' },
    { Name: 'solver_eng', Ref: '1' },
];

describe('extractSolverParams', () => {
    it('extracts a full Solver model', () => {
        const workbook = makeWorkbook({ Sheet1: XLSX.utils.aoa_to_sheet([[0]]) });
        setSolverNames(workbook, SOLVER_NAMES);
        expect(extractSolverParams(workbook)).toEqual({
            objective: 'BM60',
            goal: 'max',
            targetValue: '',
            changing: 'BM31:BM49',
            nonNegative: true,
            method: 'grg',
            constraints: [
                { left: 'BM31:BM49', operator: '>=', right: '0' },
                { left: 'BM50', operator: '<=', right: '1' },
                { left: 'BM56', operator: '<=', right: '0.2' },
            ],
        });
    });

    it('returns null when the workbook has no Solver names', () => {
        const workbook = makeWorkbook({ Sheet1: XLSX.utils.aoa_to_sheet([[1]]) });
        expect(extractSolverParams(workbook)).toBeNull();
    });

    it('returns null when the objective or the changing range is missing', () => {
        const noObjective = makeWorkbook({ Sheet1: XLSX.utils.aoa_to_sheet([[1]]) });
        setSolverNames(noObjective, SOLVER_NAMES.filter((n) => n.Name !== 'solver_opt'));
        expect(extractSolverParams(noObjective)).toBeNull();
        const noChanging = makeWorkbook({ Sheet1: XLSX.utils.aoa_to_sheet([[1]]) });
        setSolverNames(noChanging, SOLVER_NAMES.filter((n) => n.Name !== 'solver_adj'));
        expect(extractSolverParams(noChanging)).toBeNull();
    });

    it('reads Value Of with its target, Min, non-negative off, and Simplex', () => {
        const workbook = makeWorkbook({ Sheet1: XLSX.utils.aoa_to_sheet([[1]]) });
        setSolverNames(workbook, [
            { Name: 'solver_opt', Ref: 'Sheet1!$B$1' },
            { Name: 'solver_adj', Ref: 'Sheet1!$A$1:$A$2' },
            { Name: 'solver_typ', Ref: '3' },
            { Name: 'solver_val', Ref: '2.5' },
            { Name: 'solver_num', Ref: '0' },
            { Name: 'solver_neg', Ref: '0' },
            { Name: 'solver_eng', Ref: '2' },
        ]);
        expect(extractSolverParams(workbook)).toEqual({
            objective: 'B1',
            goal: 'value',
            targetValue: '2.5',
            changing: 'A1:A2',
            nonNegative: false,
            method: 'simplex',
            constraints: [],
        });
        const minWorkbook = makeWorkbook({ Sheet1: XLSX.utils.aoa_to_sheet([[1]]) });
        setSolverNames(minWorkbook, [
            { Name: 'solver_opt', Ref: 'Sheet1!$B$1' },
            { Name: 'solver_adj', Ref: 'Sheet1!$A$1:$A$2' },
            { Name: 'solver_typ', Ref: '2' },
        ]);
        expect(extractSolverParams(minWorkbook)).toMatchObject({
            goal: 'min',
            targetValue: '',
            nonNegative: true,
            method: 'grg',
        });
    });

    it('keeps a cell right side as a cell, and skips an unparseable constraint', () => {
        const workbook = makeWorkbook({ Sheet1: XLSX.utils.aoa_to_sheet([[1]]) });
        setSolverNames(workbook, [
            { Name: 'solver_opt', Ref: 'Sheet1!$B$1' },
            { Name: 'solver_adj', Ref: 'Sheet1!$A$1:$A$2' },
            { Name: 'solver_typ', Ref: '1' },
            { Name: 'solver_num', Ref: '3' },
            { Name: 'solver_lhs1', Ref: 'Sheet1!$A$1:$A$2' },
            { Name: 'solver_rel1', Ref: '3' },
            { Name: 'solver_rhs1', Ref: '0' },
            // Unknown relation code (9): skipped, the others still import.
            { Name: 'solver_lhs2', Ref: 'Sheet1!$C$1' },
            { Name: 'solver_rel2', Ref: '9' },
            { Name: 'solver_rhs2', Ref: '1' },
            { Name: 'solver_lhs3', Ref: 'Sheet1!$C$1' },
            { Name: 'solver_rel3', Ref: '1' },
            { Name: 'solver_rhs3', Ref: 'Sheet1!$D$1' },
        ]);
        expect(extractSolverParams(workbook)).toEqual({
            objective: 'B1',
            goal: 'max',
            targetValue: '',
            changing: 'A1:A2',
            nonNegative: true,
            method: 'grg',
            constraints: [
                { left: 'A1:A2', operator: '>=', right: '0' },
                { left: 'C1', operator: '<=', right: 'D1' },
            ],
        });
    });

    it('imports a model saved on another sheet as unqualified addresses', () => {
        const workbook = makeWorkbook({
            Sheet1: XLSX.utils.aoa_to_sheet([[1]]),
            Sheet2: XLSX.utils.aoa_to_sheet([[2]]),
        });
        setSolverNames(workbook, [
            { Name: 'solver_opt', Ref: 'Sheet2!$B$1' },
            { Name: 'solver_adj', Ref: 'Sheet2!$A$1:$A$2' },
        ]);
        expect(extractSolverParams(workbook)).toMatchObject({
            objective: 'B1',
            changing: 'A1:A2',
        });
    });

    it('rejects a model whose objective and changing cells are on different sheets', () => {
        const workbook = makeWorkbook({
            Sheet1: XLSX.utils.aoa_to_sheet([[1]]),
            Sheet2: XLSX.utils.aoa_to_sheet([[2]]),
        });
        setSolverNames(workbook, [
            { Name: 'solver_opt', Ref: 'Sheet2!$B$1' },
            { Name: 'solver_adj', Ref: 'Sheet1!$A$1:$A$2' },
        ]);
        expect(extractSolverParams(workbook)).toBeNull();
    });

    it('skips a constraint pointing at a different sheet than the model', () => {
        const workbook = makeWorkbook({
            Sheet1: XLSX.utils.aoa_to_sheet([[1]]),
            Sheet2: XLSX.utils.aoa_to_sheet([[2]]),
        });
        setSolverNames(workbook, [
            { Name: 'solver_opt', Ref: 'Sheet2!$B$1' },
            { Name: 'solver_adj', Ref: 'Sheet2!$A$1:$A$2' },
            { Name: 'solver_num', Ref: '2' },
            { Name: 'solver_lhs1', Ref: 'Sheet2!$A$1:$A$2' },
            { Name: 'solver_rel1', Ref: '1' },
            { Name: 'solver_rhs1', Ref: '1' },
            { Name: 'solver_lhs2', Ref: 'Sheet1!$A$1' },
            { Name: 'solver_rel2', Ref: '1' },
            { Name: 'solver_rhs2', Ref: '1' },
        ]);
        expect(extractSolverParams(workbook)?.constraints).toEqual([
            { left: 'A1:A2', operator: '<=', right: '1' },
        ]);
    });

    it('reads mixed-case defined names (case-insensitive lookup)', () => {
        const workbook = solverWorkbook([
            { Name: 'Solver_Opt', Ref: 'Sheet1!$B$1' },
            { Name: 'SOLVER_ADJ', Ref: 'Sheet1!$A$1:$A$2' },
            { Name: 'Solver_Typ', Ref: '2' },
        ]);
        expect(extractSolverParams(workbook)).toMatchObject({
            objective: 'B1',
            changing: 'A1:A2',
            goal: 'min',
        });
    });

    it('skips malformed Name/Ref entries', () => {
        const malformed = [
            { Name: 42, Ref: 'Sheet1!$B$1' },
            { Name: 'solver_opt', Ref: 123 },
            { Name: 'solver_adj', Ref: null },
        ] as unknown as { Name: string; Ref: string }[];
        expect(extractSolverParams(solverWorkbook(malformed))).toBeNull();
        expect(
            extractSolverParams(solverWorkbook([...malformed, ...MIN_MODEL])),
        ).toMatchObject({ objective: 'B1', changing: 'A1:A2' });
    });

    it('lets the last entry win for a duplicate defined name', () => {
        const workbook = solverWorkbook([
            { Name: 'solver_opt', Ref: 'Sheet1!$B$1' },
            { Name: 'solver_opt', Ref: 'Sheet1!$C$1' },
            { Name: 'solver_adj', Ref: 'Sheet1!$A$1:$A$2' },
        ]);
        expect(extractSolverParams(workbook)).toMatchObject({ objective: 'C1' });
    });

    it('returns null when Workbook.Names is explicitly empty', () => {
        const workbook = makeWorkbook({ Sheet1: XLSX.utils.aoa_to_sheet([[1]]) });
        workbook.Workbook = { Names: [] };
        expect(extractSolverParams(workbook)).toBeNull();
    });

    it("unescapes an apostrophe in a quoted sheet name", () => {
        const workbook = solverWorkbook(
            [
                { Name: 'solver_opt', Ref: "'O''Brien'!$B$1" },
                { Name: 'solver_adj', Ref: "'O''Brien'!$A$1:$A$2" },
            ],
            { "O'Brien": XLSX.utils.aoa_to_sheet([[1]]) },
        );
        expect(extractSolverParams(workbook)).toMatchObject({
            objective: 'B1',
            changing: 'A1:A2',
        });
    });

    it("reads a sheet name that itself contains '!'", () => {
        const workbook = solverWorkbook(
            [
                { Name: 'solver_opt', Ref: "'A!B'!$B$1" },
                { Name: 'solver_adj', Ref: "'A!B'!$A$1:$A$2" },
            ],
            { 'A!B': XLSX.utils.aoa_to_sheet([[1]]) },
        );
        expect(extractSolverParams(workbook)).toMatchObject({
            objective: 'B1',
            changing: 'A1:A2',
        });
    });

    it('accepts sheet-less refs for the objective, changing range, and cell right side', () => {
        const workbook = solverWorkbook([
            { Name: 'solver_opt', Ref: 'BM60' },
            { Name: 'solver_adj', Ref: '$BM$31:$BM$49' },
            { Name: 'solver_typ', Ref: '1' },
            { Name: 'solver_num', Ref: '1' },
            { Name: 'solver_lhs1', Ref: 'BM50' },
            { Name: 'solver_rel1', Ref: '1' },
            { Name: 'solver_rhs1', Ref: 'D1' },
        ]);
        expect(extractSolverParams(workbook)).toEqual({
            objective: 'BM60',
            goal: 'max',
            targetValue: '',
            changing: 'BM31:BM49',
            nonNegative: true,
            method: 'grg',
            constraints: [{ left: 'BM50', operator: '<=', right: 'D1' }],
        });
    });

    it('returns null when the objective and changing ranges are on different sheets', () => {
        const workbook = solverWorkbook([
            { Name: 'solver_opt', Ref: 'Sheet1!$B$1' },
            { Name: 'solver_adj', Ref: 'Sheet2!$A$1:$A$2' },
        ]);
        expect(extractSolverParams(workbook)).toBeNull();
    });

    it('returns null for an unparseable objective or changing ref', () => {
        expect(
            extractSolverParams(
                solverWorkbook([
                    { Name: 'solver_opt', Ref: 'Sheet1!$A$0' },
                    { Name: 'solver_adj', Ref: 'Sheet1!$A$1:$A$2' },
                ]),
            ),
        ).toBeNull();
        expect(
            extractSolverParams(
                solverWorkbook([
                    { Name: 'solver_opt', Ref: 'Sheet1!$B$1' },
                    { Name: 'solver_adj', Ref: 'Sheet1!nonsense' },
                ]),
            ),
        ).toBeNull();
    });

    it('keeps a single-cell changing range', () => {
        const workbook = solverWorkbook([
            { Name: 'solver_opt', Ref: 'Sheet1!$B$1' },
            { Name: 'solver_adj', Ref: 'Sheet1!$A$1' },
        ]);
        expect(extractSolverParams(workbook)).toMatchObject({ changing: 'A1' });
    });

    it('defaults an absent, unknown, or non-numeric goal type to max', () => {
        const withTyp = (typ: string | undefined) =>
            extractSolverParams(
                solverWorkbook([
                    ...MIN_MODEL,
                    ...(typ === undefined ? [] : [{ Name: 'solver_typ', Ref: typ }]),
                ]),
            );
        expect(withTyp(undefined)).toMatchObject({ goal: 'max' });
        expect(withTyp('9')).toMatchObject({ goal: 'max' });
        expect(withTyp('abc')).toMatchObject({ goal: 'max' });
    });

    it('reads an empty target when a Value Of goal has no usable solver_val', () => {
        const withVal = (val: string | undefined) =>
            extractSolverParams(
                solverWorkbook([
                    ...MIN_MODEL,
                    { Name: 'solver_typ', Ref: '3' },
                    ...(val === undefined ? [] : [{ Name: 'solver_val', Ref: val }]),
                ]),
            );
        expect(withVal(undefined)).toMatchObject({ goal: 'value', targetValue: '' });
        expect(withVal('abc')).toMatchObject({ goal: 'value', targetValue: '' });
    });

    it("normalises the target value ('2.50' → '2.5')", () => {
        const workbook = solverWorkbook([
            ...MIN_MODEL,
            { Name: 'solver_typ', Ref: '3' },
            { Name: 'solver_val', Ref: '2.50' },
        ]);
        expect(extractSolverParams(workbook)).toMatchObject({
            goal: 'value',
            targetValue: '2.5',
        });
    });

    it('keeps the model when solver_num is absent or non-numeric, and discards it when out of range', () => {
        const withNum = (num: string | undefined) => {
            const names = [...MIN_MODEL];
            if (num !== undefined) {
                names.push({ Name: 'solver_num', Ref: num });
            }
            names.push(
                { Name: 'solver_lhs1', Ref: 'Sheet1!$C$1' },
                { Name: 'solver_rel1', Ref: '1' },
                { Name: 'solver_rhs1', Ref: '1' },
            );
            return extractSolverParams(solverWorkbook(names));
        };
        // Absent or non-numeric means "no count given": the model still
        // imports, with no constraints.
        expect(withNum(undefined)?.constraints).toHaveLength(0);
        expect(withNum('abc')?.constraints).toHaveLength(0);
        // Out of range (non-integer, negative, over 100) discards the
        // whole model instead of importing a prefix of it.
        expect(withNum('2.5')).toBeNull();
        expect(withNum('-1')).toBeNull();
        expect(withNum('101')).toBeNull();
        expect(withNum('100')?.constraints).toHaveLength(1);
        expect(withNum('3.0')?.constraints).toHaveLength(1);
    });

    it('skips constraints past the ones actually named', () => {
        const workbook = solverWorkbook([
            ...MIN_MODEL,
            { Name: 'solver_num', Ref: '3' },
            { Name: 'solver_lhs1', Ref: 'Sheet1!$C$1' },
            { Name: 'solver_rel1', Ref: '1' },
            { Name: 'solver_rhs1', Ref: '1' },
        ]);
        expect(extractSolverParams(workbook)?.constraints).toEqual([
            { left: 'C1', operator: '<=', right: '1' },
        ]);
    });

    it('skips relation codes 4, 5, and 6 (no integer/binary support)', () => {
        const names = [...MIN_MODEL, { Name: 'solver_num', Ref: '3' }];
        for (const [index, rel] of ['4', '5', '6'].entries()) {
            const n = index + 1;
            names.push(
                { Name: `solver_lhs${n}`, Ref: 'Sheet1!$C$1' },
                { Name: `solver_rel${n}`, Ref: rel },
                { Name: `solver_rhs${n}`, Ref: '1' },
            );
        }
        expect(extractSolverParams(solverWorkbook(names))?.constraints).toEqual([]);
    });

    it('skips a constraint with a missing or non-numeric relation', () => {
        const workbook = solverWorkbook([
            ...MIN_MODEL,
            { Name: 'solver_num', Ref: '3' },
            { Name: 'solver_lhs1', Ref: 'Sheet1!$C$1' },
            { Name: 'solver_rel1', Ref: '1' },
            { Name: 'solver_rhs1', Ref: '1' },
            // No solver_rel2 at all.
            { Name: 'solver_lhs2', Ref: 'Sheet1!$C$2' },
            { Name: 'solver_rhs2', Ref: '1' },
            { Name: 'solver_lhs3', Ref: 'Sheet1!$C$3' },
            { Name: 'solver_rel3', Ref: 'abc' },
            { Name: 'solver_rhs3', Ref: '1' },
        ]);
        expect(extractSolverParams(workbook)?.constraints).toEqual([
            { left: 'C1', operator: '<=', right: '1' },
        ]);
    });

    it('skips a constraint with a missing, unparseable, or other-sheet left side', () => {
        const workbook = solverWorkbook([
            ...MIN_MODEL,
            { Name: 'solver_num', Ref: '4' },
            { Name: 'solver_lhs1', Ref: 'Sheet1!$C$1' },
            { Name: 'solver_rel1', Ref: '1' },
            { Name: 'solver_rhs1', Ref: '1' },
            // No solver_lhs2 at all.
            { Name: 'solver_rel2', Ref: '1' },
            { Name: 'solver_rhs2', Ref: '1' },
            { Name: 'solver_lhs3', Ref: 'Sheet1!$A$0' },
            { Name: 'solver_rel3', Ref: '1' },
            { Name: 'solver_rhs3', Ref: '1' },
            { Name: 'solver_lhs4', Ref: 'Sheet2!$C$1' },
            { Name: 'solver_rel4', Ref: '1' },
            { Name: 'solver_rhs4', Ref: '1' },
        ]);
        expect(extractSolverParams(workbook)?.constraints).toEqual([
            { left: 'C1', operator: '<=', right: '1' },
        ]);
    });

    it('skips a constraint with a missing, unparseable, other-sheet, or range right side', () => {
        const workbook = solverWorkbook([
            ...MIN_MODEL,
            { Name: 'solver_num', Ref: '5' },
            { Name: 'solver_lhs1', Ref: 'Sheet1!$C$1' },
            { Name: 'solver_rel1', Ref: '1' },
            { Name: 'solver_rhs1', Ref: '1' },
            // No solver_rhs2 at all.
            { Name: 'solver_lhs2', Ref: 'Sheet1!$C$2' },
            { Name: 'solver_rel2', Ref: '1' },
            { Name: 'solver_lhs3', Ref: 'Sheet1!$C$3' },
            { Name: 'solver_rel3', Ref: '1' },
            { Name: 'solver_rhs3', Ref: 'Sheet1!$A$0' },
            { Name: 'solver_lhs4', Ref: 'Sheet1!$C$4' },
            { Name: 'solver_rel4', Ref: '1' },
            { Name: 'solver_rhs4', Ref: 'Sheet2!$D$1' },
            { Name: 'solver_lhs5', Ref: 'Sheet1!$C$5' },
            { Name: 'solver_rel5', Ref: '1' },
            { Name: 'solver_rhs5', Ref: 'Sheet1!$D$1:$D$2' },
        ]);
        expect(extractSolverParams(workbook)?.constraints).toEqual([
            { left: 'C1', operator: '<=', right: '1' },
        ]);
    });

    it('keeps a negative-number right side', () => {
        const workbook = solverWorkbook([
            ...MIN_MODEL,
            { Name: 'solver_num', Ref: '1' },
            { Name: 'solver_lhs1', Ref: 'Sheet1!$C$1' },
            { Name: 'solver_rel1', Ref: '1' },
            { Name: 'solver_rhs1', Ref: '-5' },
        ]);
        expect(extractSolverParams(workbook)?.constraints).toEqual([
            { left: 'C1', operator: '<=', right: '-5' },
        ]);
    });

    it('treats a missing, non-numeric, or 2 solver_neg as non-negative on', () => {
        const withNeg = (neg: string | undefined) =>
            extractSolverParams(
                solverWorkbook([
                    ...MIN_MODEL,
                    ...(neg === undefined ? [] : [{ Name: 'solver_neg', Ref: neg }]),
                ]),
            );
        expect(withNeg(undefined)).toMatchObject({ nonNegative: true });
        expect(withNeg('abc')).toMatchObject({ nonNegative: true });
        expect(withNeg('2')).toMatchObject({ nonNegative: true });
    });

    it('reads Evolutionary from solver_eng 3 and defaults unknown codes to GRG', () => {
        const withEng = (eng: string) =>
            extractSolverParams(
                solverWorkbook([...MIN_MODEL, { Name: 'solver_eng', Ref: eng }]),
            );
        expect(withEng('3')).toMatchObject({ method: 'evolutionary' });
        expect(withEng('9')).toMatchObject({ method: 'grg' });
        expect(withEng('abc')).toMatchObject({ method: 'grg' });
    });
});

describe('solver round-trips through the exporter', () => {
    /** Jeff's model, as Solver parameters (mirrors solver-params.test.ts). */
    function roundTripParams() {
        return {
            objective: 'BM60',
            goal: 'max' as const,
            targetValue: '',
            changing: 'BM31:BM49',
            nonNegative: true,
            method: 'grg',
            constraints: [
                { left: 'BM31:BM49', operator: '>=', right: '0' },
                { left: 'BM50', operator: '<=', right: '1' },
                { left: 'BM56', operator: '<=', right: '0.2' },
            ],
        };
    }

    /** Two sheets: formulas on the first, column widths on the second. */
    function twoSheetSnapshot() {
        const snapshot = buildBlankWorkbookSnapshot();
        const first = snapshot.sheets[CONFIG.SHEET_ID];
        if (first === undefined) {
            throw new Error('blank snapshot has no sheet');
        }
        first.cellData = {
            '0': {
                '0': { v: 'done', f: '=IF(B1>0,"done","no")' },
                '1': { v: true, f: '=B1>0' },
                '2': { v: 5, f: '=SUM(B1:B1)' },
            },
            '1': { '1': { v: 3 } },
        };
        snapshot.sheets['sheet-2'] = {
            id: 'sheet-2',
            name: 'Second',
            cellData: { '0': { '0': { v: 1 } } },
            rowCount: 100,
            columnCount: 26,
            columnData: { '0': { w: 120 }, '2': { w: 80 } },
        } as (typeof snapshot.sheets)[string];
        snapshot.sheetOrder = [CONFIG.SHEET_ID, 'sheet-2'];
        return snapshot;
    }

    it('round-trips Solver parameters from snapshotToXlsxWorkbook back through extractSolverParams', () => {
        const params = roundTripParams();
        const workbook = snapshotToXlsxWorkbook(buildBlankWorkbookSnapshot(), params);
        expect(extractSolverParams(workbook)).toEqual(params);
    });

    it('round-trips Solver parameters through a real .xlsx write and read', () => {
        const params = roundTripParams();
        const workbook = snapshotToXlsxWorkbook(buildBlankWorkbookSnapshot(), params);
        const bytes = XLSX.write(workbook, { bookType: 'xlsx', type: 'buffer' });
        expect(extractSolverParams(XLSX.read(bytes, { type: 'buffer' }))).toEqual(params);
    });

    it('round-trips a quoted sheet name through a real .xlsx write and read', () => {
        const params = roundTripParams();
        const snapshot = buildBlankWorkbookSnapshot();
        const sheet = snapshot.sheets[CONFIG.SHEET_ID];
        if (sheet === undefined) {
            throw new Error('blank snapshot has no sheet');
        }
        sheet.name = "O'Brien";
        const workbook = snapshotToXlsxWorkbook(snapshot, params);
        const bytes = XLSX.write(workbook, { bookType: 'xlsx', type: 'buffer' });
        expect(extractSolverParams(XLSX.read(bytes, { type: 'buffer' }))).toEqual(params);
    });

    it('round-trips exporter to importer: formulas, cached values, second-sheet widths, two sheets', () => {
        const roundTripped = xlsxWorkbookToSnapshot(
            snapshotToXlsxWorkbook(twoSheetSnapshot()),
        );
        expect(roundTripped.sheetOrder).toHaveLength(2);
        const names = roundTripped.sheetOrder.map((id) => roundTripped.sheets[id]?.name);
        expect(names).toEqual(['Sheet1', 'Second']);
        // The numeric cached value survives; the string and boolean ones
        // are dropped by the exporter (formula cells are always t:'n'),
        // so only the formula comes back for those two.
        expect(cellAt(roundTripped, 0, 0, 0)).toMatchObject({
            f: '=IF(B1>0,"done","no")',
        });
        expect(cellAt(roundTripped, 0, 0, 0).v).toBeUndefined();
        expect(cellAt(roundTripped, 0, 0, 1)).toMatchObject({ f: '=B1>0' });
        expect(cellAt(roundTripped, 0, 0, 1).v).toBeUndefined();
        expect(cellAt(roundTripped, 0, 0, 2)).toMatchObject({ f: '=SUM(B1:B1)', v: 5 });
        expect(cellAt(roundTripped, 1, 0, 0)).toMatchObject({ v: 1 });
        const secondId = roundTripped.sheetOrder[1];
        const second = secondId === undefined ? undefined : roundTripped.sheets[secondId];
        expect(second?.columnData).toMatchObject({ '0': { w: 120 }, '2': { w: 80 } });
    });
});
