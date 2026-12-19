/**
 * Unit tests for the .xlsx exporter (src/exporter.ts).
 * Only the pure conversion (snapshotToXlsxWorkbook) is tested here: it takes
 * a Univer snapshot and returns a SheetJS workbook, with no browser involved.
 * The save half (exportSnapshotToXlsx, XLSX.writeFile) is covered by the
 * Playwright harness, which clicks File > Save (.xlsx) in a real browser.
 */
import { describe, expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { snapshotToXlsxWorkbook } from '../../src/exporter';
import { extractSolverParams } from '../../src/importer';
import { extractSolverFileState, type SavedSolver } from '../../src/solver/saved';
import type { SolverParams } from '../../src/solver/params';
import { buildBlankWorkbookSnapshot } from '../../src/blank-workbook';

type Snapshot = Parameters<typeof snapshotToXlsxWorkbook>[0];

type CellInput = {
    v?: number | string | boolean | null;
    f?: string;
    s?: string | Record<string, unknown>;
};

type SheetInput = {
    name: string;
    cells?: Record<string, CellInput>;
    columnData?: Record<string, { w?: number }>;
};

/** Build a snapshot from A1-addressed cells, without touching Univer. */
function makeSnapshot(input: {
    sheets?: Record<string, SheetInput>;
    styles?: Record<string, unknown>;
} = {}): Snapshot {
    const sheetsInput = input.sheets ?? { 'sheet-1': { name: 'Sheet1', cells: {} } };
    const sheets: Record<string, unknown> = {};
    for (const [id, sheet] of Object.entries(sheetsInput)) {
        const cellData: Record<number, Record<number, CellInput>> = {};
        for (const [address, cell] of Object.entries(sheet.cells ?? {})) {
            const { r, c } = XLSX.utils.decode_cell(address);
            (cellData[r] ??= {})[c] = cell;
        }
        sheets[id] = {
            id,
            name: sheet.name,
            cellData,
            rowCount: 100,
            columnCount: 26,
            ...(sheet.columnData !== undefined ? { columnData: sheet.columnData } : {}),
        };
    }
    return {
        id: 'test-workbook',
        name: 'Test',
        appVersion: '1.5.2',
        locale: buildBlankWorkbookSnapshot().locale,
        styles: input.styles ?? {},
        sheetOrder: Object.keys(sheetsInput),
        sheets,
    } as unknown as Snapshot;
}

describe('snapshotToXlsxWorkbook', () => {
    it('exports the blank workbook as one empty Sheet1 with no used range', () => {
        const workbook = snapshotToXlsxWorkbook(buildBlankWorkbookSnapshot());
        expect(workbook.SheetNames).toEqual(['Sheet1']);
        const sheet = workbook.Sheets['Sheet1'];
        expect(sheet).toBeDefined();
        expect(sheet?.['!ref']).toBeUndefined();
        expect(Object.keys(sheet ?? {}).filter((key) => !key.startsWith('!'))).toEqual([]);
    });

    it('exports the blank workbook with no Sharpe content — removal regression', () => {
        const workbook = snapshotToXlsxWorkbook(buildBlankWorkbookSnapshot());
        expect(JSON.stringify(workbook).toLowerCase()).not.toContain('sharpe');
    });

    it('keeps numbers, strings, and booleans with their types', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot({
                sheets: {
                    'sheet-1': {
                        name: 'Sheet1',
                        cells: {
                            A1: { v: 42 },
                            A2: { v: 'hello' },
                            A3: { v: true },
                            A4: { v: 3.5 },
                        },
                    },
                },
            }),
        );
        const sheet = workbook.Sheets['Sheet1'];
        expect(sheet?.['A1']).toMatchObject({ t: 'n', v: 42 });
        expect(sheet?.['A2']).toMatchObject({ t: 's', v: 'hello' });
        expect(sheet?.['A3']).toMatchObject({ t: 'b', v: true });
        expect(sheet?.['A4']).toMatchObject({ t: 'n', v: 3.5 });
    });

    it('keeps a formula (with the leading = stripped) and its cached value', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot({
                sheets: {
                    'sheet-1': {
                        name: 'Sheet1',
                        cells: {
                            A1: { v: 2 },
                            A2: { v: 3 },
                            A3: { v: 5, f: '=SUM(A1:A2)' },
                        },
                    },
                },
            }),
        );
        const sheet = workbook.Sheets['Sheet1'];
        expect(sheet?.['A3']).toMatchObject({ t: 'n', f: 'SUM(A1:A2)', v: 5 });
    });

    it('keeps a formula even when no cached value was computed yet', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot({
                sheets: {
                    'sheet-1': {
                        name: 'Sheet1',
                        cells: { A1: { f: '=SUM(B1:B2)' } },
                    },
                },
            }),
        );
        const sheet = workbook.Sheets['Sheet1'];
        expect(sheet?.['A1']?.f).toBe('SUM(B1:B2)');
    });

    it('ignores an empty formula string and falls back to the value', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot({
                sheets: {
                    'sheet-1': {
                        name: 'Sheet1',
                        cells: { A1: { v: 7, f: '' } },
                    },
                },
            }),
        );
        const sheet = workbook.Sheets['Sheet1'];
        expect(sheet?.['A1']).toMatchObject({ t: 'n', v: 7 });
        expect(sheet?.['A1']?.f).toBeUndefined();
    });

    it('skips cells with no usable value', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot({
                sheets: {
                    'sheet-1': {
                        name: 'Sheet1',
                        cells: { A1: { v: null }, A2: { v: 1 } },
                    },
                },
            }),
        );
        const sheet = workbook.Sheets['Sheet1'];
        expect(sheet?.['A1']).toBeUndefined();
        expect(sheet?.['A2']).toMatchObject({ t: 'n', v: 1 });
    });

    it('applies a number-format pattern from the style map', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot(
                {
                    sheets: {
                        'sheet-1': {
                            name: 'Sheet1',
                            cells: {
                                A1: { v: 0.05, s: 'fmt-1' },
                                A2: { v: 0.05, s: { n: { pattern: '0.00%' } } },
                            },
                        },
                    },
                    styles: { 'fmt-1': { n: { pattern: '0.00%' } } },
                },
            ),
        );
        const sheet = workbook.Sheets['Sheet1'];
        expect(sheet?.['A1']?.z).toBe('0.00%');
        // A style given inline (the object itself, not an id into the
        // map) resolves to its own pattern too — Univer returns styles
        // in either form, and dropping the inline one would lose the
        // format on export.
        expect(sheet?.['A2']?.z).toBe('0.00%');
    });

    it('carries column widths across as pixel widths', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot({
                sheets: {
                    'sheet-1': {
                        name: 'Sheet1',
                        cells: { A1: { v: 1 } },
                        columnData: { '0': { w: 120 }, '2': { w: 80 } },
                    },
                },
            }),
        );
        const sheet = workbook.Sheets['Sheet1'];
        expect(sheet?.['!cols']?.[0]).toMatchObject({ wpx: 120 });
        expect(sheet?.['!cols']?.[2]).toMatchObject({ wpx: 80 });
    });

    it('computes the used range from the furthest cell', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot({
                sheets: {
                    'sheet-1': {
                        name: 'Sheet1',
                        cells: { A1: { v: 1 }, C3: { v: 2 } },
                    },
                },
            }),
        );
        expect(workbook.Sheets['Sheet1']?.['!ref']).toBe('A1:C3');
    });

    it('exports every sheet in sheet order, and skips ids with no sheet', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot({
                sheets: {
                    'sheet-1': { name: 'First', cells: { A1: { v: 1 } } },
                    'sheet-2': { name: 'Second', cells: { B2: { v: 2 } } },
                },
            }),
        );
        // A sheet id listed in sheetOrder but missing from sheets is skipped.
        const snapshot = makeSnapshot({
            sheets: { 'sheet-1': { name: 'Only', cells: {} } },
        });
        snapshot.sheetOrder.push('sheet-missing');
        const partial = snapshotToXlsxWorkbook(snapshot);
        expect(workbook.SheetNames).toEqual(['First', 'Second']);
        expect(workbook.Sheets['Second']?.['B2']).toMatchObject({ t: 'n', v: 2 });
        expect(partial.SheetNames).toEqual(['Only']);
    });

    it('writes Solver parameters as hidden solver_* defined names on the first sheet', () => {
        const workbook = snapshotToXlsxWorkbook(buildBlankWorkbookSnapshot(), {
            objective: 'B1',
            goal: 'min',
            targetValue: '',
            changing: 'A1:A2',
            nonNegative: true,
            method: 'grg',
            constraints: [{ left: 'C1', operator: '>=', right: '1' }],
        });
        const byName = new Map(
            (workbook.Workbook?.Names ?? []).map((entry) => [entry.Name, entry]),
        );
        expect(byName.get('solver_opt')).toMatchObject({
            Ref: 'Sheet1!$B$1',
            Hidden: true,
        });
        expect(byName.get('solver_adj')).toMatchObject({ Ref: 'Sheet1!$A$1:$A$2' });
        expect(byName.get('solver_typ')).toMatchObject({ Ref: '2' });
        expect(byName.get('solver_num')).toMatchObject({ Ref: '1' });
        expect(byName.get('solver_lhs1')).toMatchObject({ Ref: 'Sheet1!$C$1' });
        expect(byName.get('solver_rel1')).toMatchObject({ Ref: '3' });
        expect(byName.get('solver_rhs1')).toMatchObject({ Ref: '1' });
    });

    it('writes no defined names without parameters, or with a half-filled form', () => {
        expect(
            snapshotToXlsxWorkbook(buildBlankWorkbookSnapshot()).Workbook?.Names,
        ).toBeUndefined();
        expect(
            snapshotToXlsxWorkbook(buildBlankWorkbookSnapshot(), {
                objective: '',
                goal: 'max',
                targetValue: '',
                changing: '',
                nonNegative: true,
                method: 'grg',
                constraints: [],
            }).Workbook?.Names,
        ).toBeUndefined();
    });

    it('resolves an absent string style id to no pattern', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot({
                sheets: {
                    'sheet-1': {
                        name: 'Sheet1',
                        cells: { A1: { v: 0.05, s: 'missing-style' } },
                    },
                },
                styles: {},
            }),
        );
        expect(workbook.Sheets['Sheet1']?.['A1']?.z).toBeUndefined();
    });

    it('resolves a style entry without a pattern to no pattern', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot({
                sheets: {
                    'sheet-1': {
                        name: 'Sheet1',
                        cells: {
                            A1: { v: 0.05, s: 'no-n' },
                            A2: { v: 0.05, s: 'empty-n' },
                        },
                    },
                },
                styles: { 'no-n': {}, 'empty-n': { n: {} } },
            }),
        );
        const sheet = workbook.Sheets['Sheet1'];
        expect(sheet?.['A1']?.z).toBeUndefined();
        expect(sheet?.['A2']?.z).toBeUndefined();
    });

    it('drops a string or boolean cached value on a formula cell', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot({
                sheets: {
                    'sheet-1': {
                        name: 'Sheet1',
                        cells: {
                            A1: { v: 'done', f: '=IF(A2>0,"done","no")' },
                            A2: { v: true, f: '=B1>0' },
                        },
                    },
                },
            }),
        );
        const sheet = workbook.Sheets['Sheet1'];
        expect(sheet?.['A1']).toMatchObject({ t: 'n', f: 'IF(A2>0,"done","no")' });
        expect(sheet?.['A1']?.v).toBeUndefined();
        expect(sheet?.['A2']).toMatchObject({ t: 'n', f: 'B1>0' });
        expect(sheet?.['A2']?.v).toBeUndefined();
    });

    it('keeps the number format on a formula cell', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot(
                {
                    sheets: {
                        'sheet-1': {
                            name: 'Sheet1',
                            cells: {
                                A1: { v: 5, f: '=SUM(A1:A1)', s: 'fmt-1' },
                                A2: { v: 0.05, f: '=A1/100', s: { n: { pattern: '0.00%' } } },
                            },
                        },
                    },
                    styles: { 'fmt-1': { n: { pattern: '0.00%' } } },
                },
            ),
        );
        const sheet = workbook.Sheets['Sheet1'];
        expect(sheet?.['A1']).toMatchObject({ t: 'n', f: 'SUM(A1:A1)', v: 5 });
        expect(sheet?.['A1']?.z).toBe('0.00%');
        // An inline style on a formula cell keeps its format too.
        expect(sheet?.['A2']?.z).toBe('0.00%');
    });

    it('keeps a formula written without a leading =', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot({
                sheets: {
                    'sheet-1': {
                        name: 'Sheet1',
                        cells: { A1: { v: 5, f: 'SUM(A1:A2)' } },
                    },
                },
            }),
        );
        expect(workbook.Sheets['Sheet1']?.['A1']?.f).toBe('SUM(A1:A2)');
    });

    it('ignores the number format on a string or boolean cell', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot(
                {
                    sheets: {
                        'sheet-1': {
                            name: 'Sheet1',
                            cells: {
                                A1: { v: 'hello', s: 'fmt-1' },
                                A2: { v: true, s: 'fmt-1' },
                            },
                        },
                    },
                    styles: { 'fmt-1': { n: { pattern: '0.00%' } } },
                },
            ),
        );
        const sheet = workbook.Sheets['Sheet1'];
        expect(sheet?.['A1']).toMatchObject({ t: 's', v: 'hello' });
        expect(sheet?.['A1']?.z).toBeUndefined();
        expect(sheet?.['A2']).toMatchObject({ t: 'b', v: true });
        expect(sheet?.['A2']?.z).toBeUndefined();
    });

    it('lets a formula win over a null value', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot({
                sheets: {
                    'sheet-1': {
                        name: 'Sheet1',
                        cells: { A1: { v: null, f: '=A1+1' } },
                    },
                },
            }),
        );
        const sheet = workbook.Sheets['Sheet1'];
        expect(sheet?.['A1']).toMatchObject({ t: 'n', f: 'A1+1' });
        expect(sheet?.['A1']?.v).toBeUndefined();
    });

    it('ignores a null formula and falls back to the value', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot({
                sheets: {
                    'sheet-1': {
                        name: 'Sheet1',
                        cells: { A1: { v: 5, f: null as unknown as string } },
                    },
                },
            }),
        );
        const sheet = workbook.Sheets['Sheet1'];
        expect(sheet?.['A1']).toMatchObject({ t: 'n', v: 5 });
        expect(sheet?.['A1']?.f).toBeUndefined();
    });

    it('exports a sheet with no cell data as empty with no used range', () => {
        const snapshot = makeSnapshot({
            sheets: { 'sheet-1': { name: 'Sheet1', cells: { A1: { v: 1 } } } },
        });
        const sheet = snapshot.sheets['sheet-1'] as { cellData: unknown };
        sheet.cellData = undefined;
        const workbook = snapshotToXlsxWorkbook(snapshot);
        expect(workbook.SheetNames).toEqual(['Sheet1']);
        expect(workbook.Sheets['Sheet1']?.['!ref']).toBeUndefined();
        expect(
            Object.keys(workbook.Sheets['Sheet1'] ?? {}).filter(
                (key) => !key.startsWith('!'),
            ),
        ).toEqual([]);
    });

    it('omits !cols when no column entry has a usable width', () => {
        const withoutWidth = (columnData: Record<string, { w?: number }>) =>
            snapshotToXlsxWorkbook(
                makeSnapshot({
                    sheets: {
                        'sheet-1': {
                            name: 'Sheet1',
                            cells: { A1: { v: 1 } },
                            columnData,
                        },
                    },
                }),
            ).Sheets['Sheet1']?.['!cols'];
        expect(withoutWidth({ '0': {} })).toBeUndefined();
        expect(
            withoutWidth({ '0': { w: '120' as unknown as number } }),
        ).toBeUndefined();
        expect(withoutWidth({})).toBeUndefined();
    });

    it('computes A1 for a single-cell sheet', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot({
                sheets: {
                    'sheet-1': { name: 'Sheet1', cells: { A1: { v: 1 } } },
                },
            }),
        );
        // encode_range renders a one-cell range as 'A1', not 'A1:A1'.
        expect(workbook.Sheets['Sheet1']?.['!ref']).toBe('A1');
    });

    it('still extends the used range for a cell with no usable value', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot({
                sheets: {
                    'sheet-1': { name: 'Sheet1', cells: { A1: { v: null } } },
                },
            }),
        );
        const sheet = workbook.Sheets['Sheet1'];
        expect(sheet?.['A1']).toBeUndefined();
        expect(sheet?.['!ref']).toBe('A1');
    });

    it('ignores empty row objects when computing the used range', () => {
        const snapshot = makeSnapshot({
            sheets: {
                'sheet-1': { name: 'Sheet1', cells: { A2: { v: 1 } } },
            },
        });
        const sheet = snapshot.sheets['sheet-1'] as { cellData: unknown };
        sheet.cellData = { '0': {}, '1': { '0': { v: 1 } } };
        const workbook = snapshotToXlsxWorkbook(snapshot);
        expect(workbook.Sheets['Sheet1']?.['!ref']).toBe('A1:A2');
        expect(workbook.Sheets['Sheet1']?.['A2']).toMatchObject({ t: 'n', v: 1 });

        const emptyRows = makeSnapshot({
            sheets: { 'sheet-1': { name: 'Sheet1', cells: {} } },
        });
        (emptyRows.sheets['sheet-1'] as { cellData: unknown }).cellData = { '0': {} };
        expect(snapshotToXlsxWorkbook(emptyRows).Sheets['Sheet1']?.['!ref']).toBeUndefined();
    });

    it('falls back to the sheet id when a sheet has no name', () => {
        const snapshot = makeSnapshot({
            sheets: { 'sheet-1': { name: 'Sheet1', cells: { A1: { v: 1 } } } },
        });
        (snapshot.sheets['sheet-1'] as { name: unknown }).name = undefined;
        expect(snapshotToXlsxWorkbook(snapshot).SheetNames).toEqual(['sheet-1']);
    });

    it('writes no defined names when parameters are given but there are no sheets', () => {
        const snapshot = makeSnapshot({
            sheets: { 'sheet-1': { name: 'Sheet1', cells: { A1: { v: 1 } } } },
        });
        snapshot.sheetOrder = [];
        const workbook = snapshotToXlsxWorkbook(snapshot, {
            objective: 'B1',
            goal: 'max',
            targetValue: '',
            changing: 'A1:A2',
            nonNegative: true,
            method: 'grg',
            constraints: [],
        });
        expect(workbook.SheetNames).toEqual([]);
        expect(workbook.Workbook?.Names).toBeUndefined();
    });

    it('names the first sheet id when the first sheet id has no sheet', () => {
        // firstSheetName falls back to the sheet id itself, not to
        // 'Sheet1': the 'Sheet1' default only fires when sheetOrder[0]
        // is undefined, which cannot happen once the length check above
        // has passed. Pinned as observed.
        const snapshot = makeSnapshot({
            sheets: { 'sheet-1': { name: 'Only', cells: {} } },
        });
        snapshot.sheetOrder = ['sheet-missing'];
        snapshot.sheets = {};
        const workbook = snapshotToXlsxWorkbook(snapshot, {
            objective: 'B1',
            goal: 'max',
            targetValue: '',
            changing: 'A1:A2',
            nonNegative: true,
            method: 'grg',
            constraints: [],
        });
        expect(workbook.SheetNames).toEqual([]);
        const byName = new Map(
            (workbook.Workbook?.Names ?? []).map((entry) => [entry.Name, entry.Ref]),
        );
        expect(byName.get('solver_opt')).toBe("'sheet-missing'!$B$1");
    });

    it('writes Solver names against the first sheet only', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot({
                sheets: {
                    'sheet-1': { name: 'First', cells: { A1: { v: 1 } } },
                    'sheet-2': { name: 'Second', cells: { A1: { v: 2 } } },
                },
            }),
            {
                objective: 'B1',
                goal: 'max',
                targetValue: '',
                changing: 'A1:A2',
                nonNegative: true,
                method: 'grg',
                constraints: [],
            },
        );
        const names = workbook.Workbook?.Names ?? [];
        expect(names.find((entry) => entry.Name === 'solver_opt')?.Ref).toBe(
            'First!$B$1',
        );
        expect(JSON.stringify(names)).not.toContain('Second');
    });

    it('writes a Value Of goal, non-negative off, and Evolutionary through the exporter', () => {
        const workbook = snapshotToXlsxWorkbook(
            makeSnapshot({
                sheets: {
                    'sheet-1': { name: 'My Sheet', cells: { A1: { v: 1 } } },
                },
            }),
            {
                objective: 'B1',
                goal: 'value',
                targetValue: '2.5',
                changing: 'A1:A2',
                nonNegative: false,
                method: 'evolutionary',
                constraints: [],
            },
        );
        const byName = new Map(
            (workbook.Workbook?.Names ?? []).map((entry) => [entry.Name, entry.Ref]),
        );
        expect(byName.get('solver_opt')).toBe("'My Sheet'!$B$1");
        expect(byName.get('solver_typ')).toBe('3');
        expect(byName.get('solver_val')).toBe('2.5');
        expect(byName.get('solver_neg')).toBe('0');
        expect(byName.get('solver_eng')).toBe('3');
    });

    it('writes Max and Simplex through the exporter', () => {
        const workbook = snapshotToXlsxWorkbook(buildBlankWorkbookSnapshot(), {
            objective: 'B1',
            goal: 'max',
            targetValue: '',
            changing: 'A1:A2',
            nonNegative: true,
            method: 'simplex',
            constraints: [],
        });
        const byName = new Map(
            (workbook.Workbook?.Names ?? []).map((entry) => [entry.Name, entry.Ref]),
        );
        expect(byName.get('solver_typ')).toBe('1');
        expect(byName.get('solver_val')).toBe('0');
        expect(byName.get('solver_neg')).toBe('1');
        expect(byName.get('solver_eng')).toBe('2');
    });
});

describe('saving everything: Solver state in the file (Dec 19, 2026)', () => {
    const params: SolverParams = {
        objective: 'B1',
        goal: 'max',
        targetValue: '',
        changing: 'A1:A2',
        nonNegative: true,
        method: 'grg',
        constraints: [{ left: 'A1:A2', operator: '<=', right: '1' }],
    };
    const models: SavedSolver[] = [
        { name: 'First', params },
        {
            name: 'Second',
            params: { ...params, objective: 'C1', goal: 'min', constraints: [] },
        },
    ];

    /** Write + read through real SheetJS bytes, the way the file travels. */
    function roundTrip(workbook: XLSX.WorkBook): XLSX.WorkBook {
        const bytes = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
        return XLSX.read(bytes, { type: 'array' });
    }

    it('saved models survive a real .xlsx write/read round-trip', () => {
        const workbook = roundTrip(
            snapshotToXlsxWorkbook(buildBlankWorkbookSnapshot(), params, models),
        );
        expect(extractSolverFileState(workbook.Workbook?.Names)?.models).toEqual(models);
        // The complete current model travels as Excel solver_* names,
        // and is not duplicated into the payload.
        expect(extractSolverParams(workbook)).toMatchObject({
            objective: 'B1',
            changing: 'A1:A2',
        });
        expect(extractSolverFileState(workbook.Workbook?.Names)?.current).toBeNull();
    });

    it('a half-filled current form travels in the payload, with no solver_* names', () => {
        const half: SolverParams = { ...params, changing: '' };
        const workbook = roundTrip(
            snapshotToXlsxWorkbook(buildBlankWorkbookSnapshot(), half, models),
        );
        expect(extractSolverParams(workbook)).toBeNull();
        const state = extractSolverFileState(workbook.Workbook?.Names);
        expect(state?.current).toEqual(half);
        expect(state?.models).toEqual(models);
    });

    it('an untouched blank form writes no Solver names at all', () => {
        const blank: SolverParams = {
            objective: '',
            goal: 'max',
            targetValue: '',
            changing: '',
            nonNegative: true,
            method: 'grg',
            constraints: [],
        };
        const workbook = snapshotToXlsxWorkbook(buildBlankWorkbookSnapshot(), blank, []);
        expect(workbook.Workbook?.Names).toBeUndefined();
    });

    it('scopes solver_* names to the active sheet passed by the app', () => {
        const workbook = snapshotToXlsxWorkbook(
            buildBlankWorkbookSnapshot(),
            params,
            [],
            'Data',
        );
        const byName = new Map(
            (workbook.Workbook?.Names ?? []).map((entry) => [entry.Name, entry.Ref]),
        );
        expect(byName.get('solver_opt')).toBe('Data!$B$1');
        expect(byName.get('solver_adj')).toBe('Data!$A$1:$A$2');
    });

    it('adds no visible sheet for the saved models', () => {
        const workbook = snapshotToXlsxWorkbook(
            buildBlankWorkbookSnapshot(),
            params,
            models,
        );
        expect(workbook.SheetNames).toEqual(['Sheet1']);
    });
});
