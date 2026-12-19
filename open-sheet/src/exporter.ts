/**
 * .xlsx export through SheetJS (the same bridge GridBook uses).
 * Input is a Univer workbook snapshot; output is a SheetJS workbook with
 * formulas preserved (so Excel recalculates) and the cached values kept.
 */
import type { IWorkbookData } from '@univerjs/core';
import * as XLSX from 'xlsx';
import { CONFIG } from './config';
import {
    solverParamsHasContent,
    solverParamsToDefinedNames,
    type SolverParams,
} from './solver/params';
import { solverStateToDefinedNames, type SavedSolver } from './solver/saved';

type SnapshotCell = {
    v?: number | string | boolean | null;
    f?: string | null;
    s?: string | Record<string, unknown> | null;
};

/**
 * Resolve a cell's number-format pattern from the workbook's style map.
 * A cell's style is usually a string id into the shared styles map, but
 * Univer may also return it inline (the cell's `s` is the style object
 * itself) — for example after a style was set through the API rather
 * than loaded from a file. Both forms carry the pattern under `n`,
 * and both must resolve, or the export silently drops the format and
 * the reopened file shows the raw value (a % cell comes back as a
 * small decimal in scientific notation). So the lookup accepts either.
 */
function stylePattern(
    styles: IWorkbookData['styles'],
    style: SnapshotCell['s'],
): string | undefined {
    if (typeof style === 'string') {
        const styleData = styles[style] as { n?: { pattern?: string } } | undefined;
        return styleData?.n?.pattern;
    }
    if (typeof style === 'object' && style !== null) {
        const inline = style as { n?: { pattern?: string } };
        return inline.n?.pattern;
    }
    return undefined;
}

/** Convert one Univer sheet's cell data into a SheetJS worksheet object. */
function snapshotSheetToWorksheet(
    sheet: IWorkbookData['sheets'][string],
    styles: IWorkbookData['styles'],
): XLSX.WorkSheet {
    const worksheet: XLSX.WorkSheet = {};
    const cellData = sheet.cellData ?? {};

    for (const [rowKey, row] of Object.entries(cellData)) {
        const rowIndex = Number(rowKey);
        for (const [colKey, cell] of Object.entries(row as Record<string, SnapshotCell>)) {
            const colIndex = Number(colKey);
            const address = XLSX.utils.encode_cell({ r: rowIndex, c: colIndex });
            const pattern = stylePattern(styles, cell.s);
            if (typeof cell.f === 'string' && cell.f.length > 0) {
                // A formula cell is always written t:'n': the cached value
                // is kept only when it is a number, because a string or
                // boolean cached value has no matching type to write
                // alongside a formula here — putting it under t:'n' would
                // misstate the type, so it is dropped and Excel
                // recalculates the formula on open.
                const formulaCell: XLSX.CellObject = {
                    t: 'n',
                    f: cell.f.replace(/^=/, ''),
                    v: typeof cell.v === 'number' ? cell.v : undefined,
                };
                if (pattern !== undefined) {
                    formulaCell.z = pattern;
                }
                worksheet[address] = formulaCell;
            } else if (typeof cell.v === 'number') {
                const numberCell: XLSX.CellObject = { t: 'n', v: cell.v };
                if (pattern !== undefined) {
                    numberCell.z = pattern;
                }
                worksheet[address] = numberCell;
            } else if (typeof cell.v === 'string') {
                worksheet[address] = { t: 's', v: cell.v };
            } else if (typeof cell.v === 'boolean') {
                worksheet[address] = { t: 'b', v: cell.v };
            }
        }
    }

    const columnData = sheet.columnData as
        | Record<string, { w?: number }>
        | undefined;
    if (columnData !== undefined) {
        const columns: XLSX.ColInfo[] = [];
        for (const [colKey, col] of Object.entries(columnData)) {
            if (typeof col.w === 'number') {
                columns[Number(colKey)] = { wpx: col.w };
            }
        }
        if (columns.length > 0) {
            worksheet['!cols'] = columns;
        }
    }

    const ref = computeRef(cellData);
    if (ref !== undefined) {
        worksheet['!ref'] = ref;
    }
    return worksheet;
}

/**
 * The used range of a sheet's cell data, as an A1 ref string. The range
 * always starts at A1, and it is computed from the raw cellData keys —
 * not from the cells actually written above. A cell skipped for having
 * no usable value (v:null) still extends !ref, because this function
 * never sees which cells were skipped; and the anchor is the origin
 * rather than the first written cell, so a lone cell at C3 still yields
 * A1:C3.
 */
function computeRef(
    cellData: IWorkbookData['sheets'][string]['cellData'],
): string | undefined {
    if (cellData === undefined) {
        return undefined;
    }
    let maxRow = -1;
    let maxCol = -1;
    for (const [rowKey, row] of Object.entries(cellData)) {
        for (const colKey of Object.keys(row as Record<string, unknown>)) {
            maxRow = Math.max(maxRow, Number(rowKey));
            maxCol = Math.max(maxCol, Number(colKey));
        }
    }
    if (maxRow < 0 || maxCol < 0) {
        return undefined;
    }
    return XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxRow, c: maxCol } });
}

/**
 * Convert a whole workbook snapshot into a SheetJS workbook. Saving a
 * file saves everything (Jeff, Dec 19, 2026): the cells, the current
 * Solver parameters, and the named saved Solver models.
 *
 * A complete current model is written as Excel's hidden solver_*
 * defined names scoped to the active sheet — the same names the importer
 * reads back — so the file round-trips here and prefills Excel's own
 * Solver. The saved models (which Excel has no place for) and a
 * half-filled current form (which solver_* names cannot describe)
 * travel as chunked hidden defined names instead (see
 * src/solver/saved.ts). A complete model is never duplicated into
 * that payload: solver_* stays authoritative, so if the file is
 * edited in Excel, Excel's model wins on re-import.
 */
export function snapshotToXlsxWorkbook(
    snapshot: IWorkbookData,
    solverParams: SolverParams | null = null,
    savedSolvers: SavedSolver[] = [],
    solverSheetName: string | null = null,
): XLSX.WorkBook {
    const workbook = XLSX.utils.book_new();
    for (const sheetId of snapshot.sheetOrder) {
        const sheet = snapshot.sheets[sheetId];
        if (sheet === undefined) {
            continue;
        }
        const worksheet = snapshotSheetToWorksheet(sheet, snapshot.styles);
        XLSX.utils.book_append_sheet(workbook, worksheet, sheet.name ?? sheetId);
    }
    if (snapshot.sheetOrder.length > 0) {
        const firstSheetId = snapshot.sheetOrder[0];
        const firstSheet =
            firstSheetId === undefined ? undefined : snapshot.sheets[firstSheetId];
        // The solver_* names are scoped to the tab active at export
        // (the app passes it), falling back to the first sheet. The
        // scope only matters to Excel: Open Sheet strips it on import
        // and runs the model on whichever tab is active at Solve time.
        const firstSheetName =
            solverSheetName ?? firstSheet?.name ?? firstSheetId ?? CONFIG.SHEET_NAME;
        const modelNames =
            solverParams === null
                ? []
                : solverParamsToDefinedNames(solverParams, firstSheetName);
        const stateNames = solverStateToDefinedNames({
            // Only a half-filled form rides the payload; a complete
            // model is fully described by the solver_* names above.
            current:
                solverParams !== null &&
                modelNames.length === 0 &&
                solverParamsHasContent(solverParams)
                    ? solverParams
                    : null,
            models: savedSolvers,
        });
        const names = [...modelNames, ...stateNames];
        if (names.length > 0) {
            workbook.Workbook = { Names: names };
        }
    }
    return workbook;
}

/** Write the snapshot out as the saved .xlsx file (browser download). */
export function exportSnapshotToXlsx(
    snapshot: IWorkbookData,
    solverParams: SolverParams | null = null,
    savedSolvers: SavedSolver[] = [],
    solverSheetName: string | null = null,
): void {
    const workbook = snapshotToXlsxWorkbook(
        snapshot,
        solverParams,
        savedSolvers,
        solverSheetName,
    );
    XLSX.writeFile(workbook, CONFIG.EXPORT_FILE_NAME);
}
