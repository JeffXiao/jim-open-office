/**
 * Solver parameters as stored data — the shape that travels with the
 * workbook, in IndexedDB and in exported .xlsx files.
 *
 * Excel stores a saved Solver model as hidden defined names (solver_opt,
 * solver_adj, solver_typ, solver_val, solver_num, solver_lhsN,
 * solver_relN, solver_rhsN, solver_neg, solver_eng); src/importer.ts
 * already reads them back (extractSolverParams). This module is the
 * write side: it turns the dialog's parameters into those names, and
 * validates parameters read back from storage (IndexedDB is a boundary —
 * a stored record may be stale or hand-edited, so nothing is trusted
 * until it passes validateStoredSolverParams).
 *
 * The dialog's in-memory parameters (#solverLastParams) and the imported
 * ones (ImportedSolverParams) are structurally the same shape; this is
 * the one canonical type for the persisted form.
 */
import type * as XLSX from 'xlsx';
import { CONFIG } from '../config';
import {
    indexToColumnLetters,
    parseCellAddress,
    parseConstraint,
    parseRange,
    rangeSize,
} from './model';

/** The Solver dialog's parameters, as saved with the workbook. */
export type SolverParams = {
    objective: string;
    goal: 'max' | 'min' | 'value';
    targetValue: string;
    changing: string;
    nonNegative: boolean;
    method: string;
    constraints: { left: string; operator: string; right: string }[];
};

/**
 * A defined name with Excel's hidden flag. SheetJS 0.20.3 writes and
 * reads Hidden at runtime (verified by round-trip), but its types do
 * not declare the field — so the writer's entries carry it through
 * this intersection, and the value still assigns to DefinedName[].
 */
export type HiddenDefinedName = XLSX.DefinedName & { Hidden: boolean };

/** Excel's solver_rel codes: 1 = <=, 2 = =, 3 = >=. */
const REL_CODES: Record<string, string> = { '<=': '1', '=': '2', '>=': '3' };

/** Excel's solver_typ codes: 1 = Max, 2 = Min, 3 = Value Of. */
const GOAL_CODES: Record<SolverParams['goal'], string> = { max: '1', min: '2', value: '3' };

/** Excel's solver_eng codes: 1 = GRG Nonlinear, 2 = Simplex LP, 3 = Evolutionary. */
const METHOD_CODES: Record<string, string> = { grg: '1', simplex: '2', evolutionary: '3' };

/**
 * A sheet name as it appears in a defined-name ref: quoted with single
 * quotes (doubled inside) unless it is a plain identifier, matching
 * Excel's own convention (Sheet1!$BM$60, 'My Sheet'!$A$1).
 */
function quoteSheetName(name: string): string {
    if (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(name)) {
        return name;
    }
    return `'${name.replace(/'/g, "''")}'`;
}

/** '$BM$60' for one cell, '$BM$31:$BM$49' for a range. */
function absoluteRange(text: string): string | null {
    const range = parseRange(text);
    if (range === null) {
        return null;
    }
    const cell = (row: number, col: number): string =>
        `$${indexToColumnLetters(col)}$${row + 1}`;
    const start = cell(range.start.row, range.start.col);
    if (range.start.row === range.end.row && range.start.col === range.end.col) {
        return start;
    }
    return `${start}:${cell(range.end.row, range.end.col)}`;
}

/**
 * The dialog's parameters as Excel hidden defined names, ready for a
 * SheetJS workbook's Workbook.Names. Returns [] when the parameters
 * cannot name a model — the objective or the changing range does not
 * parse (a half-filled form is worth remembering in the dialog, but
 * must not be written into a file as a broken model). A constraint
 * that does not parse is skipped, and solver_num counts only the
 * constraints actually written, so the names always describe a model
 * extractSolverParams can read back.
 */
export function solverParamsToDefinedNames(
    params: SolverParams,
    firstSheetName: string,
): HiddenDefinedName[] {
    if (
        params.goal !== 'max' &&
        params.goal !== 'min' &&
        params.goal !== 'value'
    ) {
        return [];
    }
    const objective = absoluteRange(params.objective);
    const changing = absoluteRange(params.changing);
    if (objective === null || changing === null) {
        return [];
    }
    // absoluteRange accepts a range, but the objective must be a
    // single cell — so the single-cell requirement needs this separate
    // check (a range objective writes no names at all).
    if (parseCellAddress(params.objective) === null) {
        return [];
    }
    const sheet = quoteSheetName(firstSheetName);
    const names: HiddenDefinedName[] = [
        { Name: 'solver_opt', Ref: `${sheet}!${objective}`, Hidden: true },
        { Name: 'solver_adj', Ref: `${sheet}!${changing}`, Hidden: true },
        { Name: 'solver_typ', Ref: GOAL_CODES[params.goal], Hidden: true },
        {
            Name: 'solver_val',
            Ref:
                params.goal === 'value' && Number.isFinite(Number(params.targetValue))
                    ? String(Number(params.targetValue))
                    : '0',
            Hidden: true,
        },
    ];
    const written: HiddenDefinedName[] = [];
    let writtenCount = 0;
    const constraints = params.constraints.slice(0, CONFIG.SOLVER_MAX_CONSTRAINTS);
    for (const constraint of constraints) {
        const parsed = parseConstraint(constraint.left, constraint.operator, constraint.right);
        if (parsed === null || rangeSize(parsed.left) > CONFIG.SOLVER_MAX_CONSTRAINT_CELLS) {
            continue;
        }
        const rel = REL_CODES[constraint.operator];
        if (rel === undefined) {
            continue;
        }
        const left = absoluteRange(constraint.left);
        if (left === null) {
            continue;
        }
        let right: string | null = null;
        if (parsed.right.kind === 'number') {
            right = String(parsed.right.value);
        } else {
            const cell = absoluteRange(
                `${indexToColumnLetters(parsed.right.ref.col)}${parsed.right.ref.row + 1}`,
            );
            right = cell === null ? null : `${sheet}!${cell}`;
        }
        if (right === null) {
            continue;
        }
        writtenCount += 1;
        written.push(
            { Name: `solver_lhs${writtenCount}`, Ref: `${sheet}!${left}`, Hidden: true },
            { Name: `solver_rel${writtenCount}`, Ref: rel, Hidden: true },
            { Name: `solver_rhs${writtenCount}`, Ref: right, Hidden: true },
        );
    }
    names.push(
        { Name: 'solver_num', Ref: String(writtenCount), Hidden: true },
        ...written,
        { Name: 'solver_neg', Ref: params.nonNegative ? '1' : '0', Hidden: true },
        {
            Name: 'solver_eng',
            Ref: METHOD_CODES[params.method] ?? '1',
            Hidden: true,
        },
    );
    return names;
}

/** True when the value is a plain object (not null, not an array). */
function isRecord(value: unknown): value is Record<string, unknown> {
    return typeof value === 'object' && value !== null && !Array.isArray(value);
}

/**
 * Validate parameters read back from storage (IndexedDB). Returns the
 * parameters, or null when the stored value is not usable at all — the
 * dialog then keeps its defaults instead of prefilling garbage. A
 * half-filled form (empty objective or changing) is still a legitimate
 * remembered state, so those are not required to parse; a constraint
 * that does not parse is dropped, and the count is capped, so a stored
 * record can never drive an unbounded loop or an oversized solve.
 */
export function validateStoredSolverParams(raw: unknown): SolverParams | null {
    if (!isRecord(raw)) {
        return null;
    }
    const { objective, goal, targetValue, changing, nonNegative, method, constraints } = raw;
    if (
        typeof objective !== 'string' ||
        typeof changing !== 'string' ||
        typeof targetValue !== 'string' ||
        typeof method !== 'string' ||
        typeof nonNegative !== 'boolean' ||
        (goal !== 'max' && goal !== 'min' && goal !== 'value') ||
        !Array.isArray(constraints) ||
        constraints.length > CONFIG.SOLVER_MAX_CONSTRAINTS
    ) {
        return null;
    }
    const kept: SolverParams['constraints'] = [];
    for (const entry of constraints) {
        if (!isRecord(entry)) {
            continue;
        }
        const { left, operator, right } = entry;
        if (
            typeof left !== 'string' ||
            typeof operator !== 'string' ||
            typeof right !== 'string'
        ) {
            continue;
        }
        const parsed = parseConstraint(left, operator, right);
        if (parsed === null || rangeSize(parsed.left) > CONFIG.SOLVER_MAX_CONSTRAINT_CELLS) {
            continue;
        }
        kept.push({ left, operator, right });
    }
    return {
        objective,
        goal,
        targetValue,
        changing,
        nonNegative,
        method:
            method === 'simplex' || method === 'evolutionary' || method === 'grg'
                ? method
                : 'grg',
        constraints: kept,
    };
}
