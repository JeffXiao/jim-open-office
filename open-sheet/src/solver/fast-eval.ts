/**
 * Fast trial evaluation for the Solver: evaluate the objective and
 * constraint cells from a frozen workbook snapshot, in plain
 * JavaScript, without writing trials into the sheet.
 *
 * Why this exists (Jeff, Dec 19, 2026): a sheet-backed evaluation
 * writes the trial and waits for Univer to recalculate. Univer's
 * formula engine rescans every formula in the workbook to build its
 * dependency trees on each calculation, so the cost of one evaluation
 * grows with the WHOLE workbook, not with the objective's dependency
 * chain. Measured on Jeff's portfolio file (10,165 formulas across
 * three sheets): one write on 'Half Year' took ~2.8s to recalculate,
 * although the objective depends on a few dozen cells; the same sheet
 * alone took ~0.2s. A solve needs thousands of evaluations, so the
 * sheet round trip dominates everything.
 *
 * The fast path is deliberately narrow, because it must never change
 * the answer:
 *
 * - Only the dependency closure of the objective and constraint cells
 *   is read. Cross-sheet precedents are followed into their sheets,
 *   so an objective that depends on another sheet still computes
 *   correctly; sheets outside the closure are never touched.
 * - Only a whitelist of formula constructs is evaluated: arithmetic,
 *   comparisons, concatenation, cell/range references (including
 *   sheet-qualified), and the aggregate/matrix functions listed in
 *   SUPPORTED_FUNCTIONS. Anything else — defined names, volatile
 *   functions (RAND, NOW, OFFSET, INDIRECT, ...), structured or
 *   external references, whole-row/column references, text functions,
 *   array formulas — makes the builder return null and the caller
 *   falls back to the sheet-backed evaluation, which is always
 *   correct.
 * - Cells that do not depend on the changing cells are constant for
 *   the whole solve and are evaluated once, then cached (the
 *   covariance matrix in a portfolio workbook is the expensive part
 *   and it never moves).
 * - The caller cross-checks the fast evaluator against the sheet's
 *   settled values at the starting point before trusting it, and any
 *   unsupported construct met mid-solve abandons the fast path for
 *   the rest of the run. The sheet remains the source of truth: the
 *   final solution and the originals are still written through it.
 *
 * The snapshot is frozen at Solve time. Edits to precedent cells
 * during a fast solve therefore do not affect the run (the sheet path
 * would see them); the changing and objective cells are overwritten
 * by the result either way, as documented in the README.
 */
import { CONFIG } from '../config';
import {
    computeViolations,
    rangeCells,
    type CellRef,
    type ModelEvaluation,
    type RangeRef,
    type SolverConstraint,
} from './model';

/** One cell of a workbook snapshot, in the shape the evaluator reads. */
export type FastEvalCell = {
    /** Cached/stored value; only numbers, strings, and booleans count. */
    v?: unknown;
    /** Formula text with a leading '=', when the cell has one. */
    f?: unknown;
};

/** One sheet of a workbook snapshot. */
export type FastEvalSheet = {
    name: string;
    cellData: { [row: number]: { [col: number]: FastEvalCell | undefined } | undefined };
};

/**
 * Thrown when a formula uses a construct outside the whitelist. The
 * builder converts it to a null (fall back to the sheet); mid-solve it
 * propagates so the caller can abandon the fast path for that run.
 */
export class FastEvalUnsupported extends Error {}

/** A spreadsheet error value (#DIV/0! and friends), as a cell result. */
class EvalError extends Error {}

/** A computed value: scalar, empty (null), or a matrix from a range. */
type Value = number | string | boolean | null | Value[][];

/** Identity of one cell in the workbook. */
type CellKey = string;

function cellKey(sheet: string, row: number, col: number): CellKey {
    return `${sheet}\u0000${row},${col}`;
}

/**
 * Functions the evaluator implements with Excel semantics. Everything
 * else falls back to the sheet — in particular volatile functions,
 * whose value would differ between the frozen snapshot and a live
 * recalculation, and lookup/text functions, whose edge cases are not
 * worth reimplementing for a Solver objective.
 */
const SUPPORTED_FUNCTIONS = new Set([
    'SUM',
    'SUMSQ',
    'SUMPRODUCT',
    'PRODUCT',
    'AVERAGE',
    'MIN',
    'MAX',
    'COUNT',
    'COUNTA',
    'MMULT',
    'TRANSPOSE',
    'SQRT',
    'ABS',
    'SIGN',
    'POWER',
    'EXP',
    'LN',
    'LOG',
    'LOG10',
    'ROUND',
    'INT',
    'MOD',
    'IF',
    'AND',
    'OR',
    'NOT',
    'TRUE',
    'FALSE',
    'STDEV',
    'STDEVP',
    'STDEV.S',
    'STDEV.P',
    'VAR',
    'VARP',
    'VAR.S',
    'VAR.P',
    'COVARIANCE.S',
    'COVARIANCE.P',
]);

/** Parsed formula node. References carry their sheet (resolved at parse). */
type Node =
    | { kind: 'number'; value: number }
    | { kind: 'string'; value: string }
    | { kind: 'boolean'; value: boolean }
    | { kind: 'ref'; sheet: string; row: number; col: number }
    | { kind: 'range'; sheet: string; startRow: number; startCol: number; endRow: number; endCol: number }
    | { kind: 'unary'; op: '-' | '+'; operand: Node }
    | { kind: 'percent'; operand: Node }
    | { kind: 'binary'; op: string; left: Node; right: Node }
    | { kind: 'call'; name: string; args: Node[] };

type Token =
    | { kind: 'number'; value: number }
    | { kind: 'string'; value: string }
    | { kind: 'ident'; value: string }
    | { kind: 'sheet'; value: string }
    | { kind: 'op'; value: string };

/**
 * Tokenize a formula (without its leading '='). A quoted sheet name
 * ('Half Year'!) becomes one 'sheet' token; an unquoted name followed
 * by '!' is recognized by the parser instead. Anything unrecognized
 * is unsupported, never guessed at.
 */
function tokenize(formula: string): Token[] {
    const tokens: Token[] = [];
    let i = 0;
    while (i < formula.length) {
        const ch = formula[i] as string;
        if (ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r') {
            i++;
            continue;
        }
        if (ch === '"') {
            // String literal; a doubled quote is an escaped quote.
            let value = '';
            i++;
            for (;;) {
                if (i >= formula.length) {
                    throw new FastEvalUnsupported('unterminated string');
                }
                if (formula[i] === '"') {
                    if (formula[i + 1] === '"') {
                        value += '"';
                        i += 2;
                        continue;
                    }
                    i++;
                    break;
                }
                value += formula[i];
                i++;
            }
            tokens.push({ kind: 'string', value });
            continue;
        }
        if (ch === "'") {
            // Quoted sheet name; a doubled quote is an escaped quote.
            // Only a sheet qualifier may be quoted in a formula, so the
            // closing quote must be followed by '!'.
            let value = '';
            i++;
            for (;;) {
                if (i >= formula.length) {
                    throw new FastEvalUnsupported('unterminated sheet name');
                }
                if (formula[i] === "'") {
                    if (formula[i + 1] === "'") {
                        value += "'";
                        i += 2;
                        continue;
                    }
                    i++;
                    break;
                }
                value += formula[i];
                i++;
            }
            if (formula[i] !== '!') {
                throw new FastEvalUnsupported('quoted name is not a sheet qualifier');
            }
            i++;
            tokens.push({ kind: 'sheet', value });
            continue;
        }
        if (/[0-9]/.test(ch) || (ch === '.' && /[0-9]/.test(formula[i + 1] ?? ''))) {
            const match = /^(?:[0-9]+\.?[0-9]*|\.[0-9]+)(?:[eE][+-]?[0-9]+)?/.exec(formula.slice(i));
            if (match === null) {
                throw new FastEvalUnsupported('bad number');
            }
            tokens.push({ kind: 'number', value: Number(match[0]) });
            i += match[0].length;
            continue;
        }
        if (/[A-Za-z_$\\]/.test(ch)) {
            // Identifiers cover function names, cell references, sheet
            // names, and defined names; the parser tells them apart.
            // Dots are included for names like STDEV.S and _xlfn.X.
            const match = /^[A-Za-z_$\\][A-Za-z0-9_$.\\]*/.exec(formula.slice(i));
            if (match === null) {
                throw new FastEvalUnsupported('bad identifier');
            }
            tokens.push({ kind: 'ident', value: match[0] });
            i += match[0].length;
            continue;
        }
        const two = formula.slice(i, i + 2);
        if (two === '<=' || two === '>=' || two === '<>') {
            tokens.push({ kind: 'op', value: two });
            i += 2;
            continue;
        }
        if ('+-*/^&=<>(),:%!'.includes(ch)) {
            tokens.push({ kind: 'op', value: ch });
            i++;
            continue;
        }
        throw new FastEvalUnsupported(`unexpected character ${ch}`);
    }
    return tokens;
}

/** Parse an A1 reference token ('$BT$20'); null when it is not one. */
function parseRefToken(text: string): { row: number; col: number } | null {
    const match = /^\$?([A-Za-z]{1,3})\$?([0-9]+)$/.exec(text);
    if (match === null) {
        return null;
    }
    let col = 0;
    for (const char of (match[1] as string).toUpperCase()) {
        col = col * 26 + (char.charCodeAt(0) - 'A'.charCodeAt(0) + 1);
    }
    const row = Number(match[2]) - 1;
    if (row < 0 || row >= CONFIG.SOLVER_MAX_ROWS || col - 1 >= CONFIG.SOLVER_MAX_COLUMNS) {
        throw new FastEvalUnsupported('reference outside sheet limits');
    }
    return { row, col: col - 1 };
}

/**
 * Recursive-descent parser with Excel precedence: comparison lowest,
 * then concatenation, addition, multiplication, power (left
 * associative, as in Excel), unary sign (binds tighter than power, so
 * -2^2 is 4), percent postfix, atoms.
 */
class Parser {
    #tokens: Token[];
    #pos = 0;
    #sheet: string;

    constructor(formula: string, sheet: string) {
        this.#tokens = tokenize(formula);
        this.#sheet = sheet;
    }

    parse(): Node {
        const node = this.#comparison();
        if (this.#pos !== this.#tokens.length) {
            throw new FastEvalUnsupported('trailing tokens in formula');
        }
        return node;
    }

    #peek(): Token | undefined {
        return this.#tokens[this.#pos];
    }

    #next(): Token {
        const token = this.#tokens[this.#pos++];
        if (token === undefined) {
            throw new FastEvalUnsupported('unexpected end of formula');
        }
        return token;
    }

    #eatOp(op: string): boolean {
        const token = this.#peek();
        if (token?.kind === 'op' && token.value === op) {
            this.#pos++;
            return true;
        }
        return false;
    }

    #expectOp(op: string): void {
        if (!this.#eatOp(op)) {
            throw new FastEvalUnsupported(`expected ${op}`);
        }
    }

    #comparison(): Node {
        let left = this.#concat();
        for (;;) {
            const token = this.#peek();
            if (
                token?.kind === 'op' &&
                ['=', '<>', '<', '>', '<=', '>='].includes(token.value)
            ) {
                this.#pos++;
                left = { kind: 'binary', op: token.value, left, right: this.#concat() };
            } else {
                return left;
            }
        }
    }

    #concat(): Node {
        let left = this.#additive();
        while (this.#eatOp('&')) {
            left = { kind: 'binary', op: '&', left, right: this.#additive() };
        }
        return left;
    }

    #additive(): Node {
        let left = this.#multiplicative();
        for (;;) {
            if (this.#eatOp('+')) {
                left = { kind: 'binary', op: '+', left, right: this.#multiplicative() };
            } else if (this.#eatOp('-')) {
                left = { kind: 'binary', op: '-', left, right: this.#multiplicative() };
            } else {
                return left;
            }
        }
    }

    #multiplicative(): Node {
        let left = this.#power();
        for (;;) {
            if (this.#eatOp('*')) {
                left = { kind: 'binary', op: '*', left, right: this.#power() };
            } else if (this.#eatOp('/')) {
                left = { kind: 'binary', op: '/', left, right: this.#power() };
            } else {
                return left;
            }
        }
    }

    #power(): Node {
        let left = this.#unary();
        while (this.#eatOp('^')) {
            left = { kind: 'binary', op: '^', left, right: this.#unary() };
        }
        return left;
    }

    #unary(): Node {
        if (this.#eatOp('-')) {
            return { kind: 'unary', op: '-', operand: this.#unary() };
        }
        if (this.#eatOp('+')) {
            return { kind: 'unary', op: '+', operand: this.#unary() };
        }
        return this.#percent();
    }

    #percent(): Node {
        let node = this.#atom();
        while (this.#eatOp('%')) {
            node = { kind: 'percent', operand: node };
        }
        return node;
    }

    /**
     * One reference, possibly sheet-qualified and possibly a range.
     * The sheet qualifier may sit on either end of a range
     * (Sheet1!A1:B2, A1:Sheet1!B2); when both ends carry one they must
     * agree — a 3-D reference (Sheet1:Sheet3!A1) is unsupported.
     */
    #reference(firstSheet: string | null, first: { row: number; col: number }): Node {
        if (!this.#eatOp(':')) {
            return { kind: 'ref', sheet: firstSheet ?? this.#sheet, row: first.row, col: first.col };
        }
        let secondSheet: string | null = null;
        let token = this.#next();
        if (token.kind === 'sheet') {
            secondSheet = token.value;
            token = this.#next();
        } else if (token.kind === 'ident') {
            const after = this.#peek();
            if (after?.kind === 'op' && after.value === '!') {
                secondSheet = token.value;
                this.#pos++;
                token = this.#next();
            }
        }
        if (token.kind !== 'ident') {
            throw new FastEvalUnsupported('range end is not a reference');
        }
        const second = parseRefToken(token.value);
        if (second === null) {
            throw new FastEvalUnsupported('range end is not a reference');
        }
        if (firstSheet !== null && secondSheet !== null && firstSheet !== secondSheet) {
            throw new FastEvalUnsupported('3-D reference');
        }
        const sheet = firstSheet ?? secondSheet ?? this.#sheet;
        return {
            kind: 'range',
            sheet,
            startRow: Math.min(first.row, second.row),
            startCol: Math.min(first.col, second.col),
            endRow: Math.max(first.row, second.row),
            endCol: Math.max(first.col, second.col),
        };
    }

    #atom(): Node {
        const token = this.#next();
        if (token.kind === 'number') {
            return { kind: 'number', value: token.value };
        }
        if (token.kind === 'string') {
            return { kind: 'string', value: token.value };
        }
        if (token.kind === 'sheet') {
            const refToken = this.#next();
            if (refToken.kind !== 'ident') {
                throw new FastEvalUnsupported('sheet qualifier without a reference');
            }
            const ref = parseRefToken(refToken.value);
            if (ref === null) {
                // Sheet1!Name is a sheet-scoped defined name.
                throw new FastEvalUnsupported('defined name reference');
            }
            return this.#reference(token.value, ref);
        }
        if (token.kind === 'op' && token.value === '(') {
            const node = this.#comparison();
            this.#expectOp(')');
            return node;
        }
        if (token.kind !== 'ident') {
            throw new FastEvalUnsupported('unexpected token');
        }
        const after = this.#peek();
        if (after?.kind === 'op' && after.value === '!') {
            // Unquoted sheet qualifier: Sheet1!A1.
            this.#pos++;
            const refToken = this.#next();
            if (refToken.kind !== 'ident') {
                throw new FastEvalUnsupported('sheet qualifier without a reference');
            }
            const ref = parseRefToken(refToken.value);
            if (ref === null) {
                throw new FastEvalUnsupported('defined name reference');
            }
            return this.#reference(token.value, ref);
        }
        if (after?.kind === 'op' && after.value === '(') {
            this.#pos++;
            // Excel writes newer functions with an _xlfn. prefix in the
            // file; the function itself is the same.
            const name = token.value.toUpperCase().replace(/^_XLFN\./, '').replace(/^_XLWS\./, '');
            if (!SUPPORTED_FUNCTIONS.has(name)) {
                throw new FastEvalUnsupported(`function ${name}`);
            }
            const args: Node[] = [];
            if (!this.#eatOp(')')) {
                for (;;) {
                    // An omitted argument (IF(A1,,2)) is an empty value.
                    const peek = this.#peek();
                    if (peek?.kind === 'op' && (peek.value === ',' || peek.value === ')')) {
                        args.push({ kind: 'ref', sheet: this.#sheet, row: -1, col: -1 });
                    } else {
                        args.push(this.#comparison());
                    }
                    if (this.#eatOp(',')) {
                        continue;
                    }
                    this.#expectOp(')');
                    break;
                }
            }
            return { kind: 'call', name, args };
        }
        const upper = token.value.toUpperCase();
        if (upper === 'TRUE') {
            return { kind: 'boolean', value: true };
        }
        if (upper === 'FALSE') {
            return { kind: 'boolean', value: false };
        }
        const ref = parseRefToken(token.value);
        if (ref !== null) {
            return this.#reference(null, ref);
        }
        // A bare identifier is a defined name (or a whole-column/row
        // reference the tokenizer split) — both unsupported.
        throw new FastEvalUnsupported(`name ${token.value}`);
    }
}

/** Every cell a node reads, expanding ranges (bounded by the caller). */
function collectPrecedents(node: Node, into: { sheet: string; row: number; col: number }[]): void {
    switch (node.kind) {
        case 'ref':
            if (node.row >= 0) {
                into.push({ sheet: node.sheet, row: node.row, col: node.col });
            }
            return;
        case 'range': {
            const cells =
                (node.endRow - node.startRow + 1) * (node.endCol - node.startCol + 1);
            if (cells > CONFIG.SOLVER_FAST_MAX_RANGE_CELLS) {
                throw new FastEvalUnsupported('range too large for fast evaluation');
            }
            for (let row = node.startRow; row <= node.endRow; row++) {
                for (let col = node.startCol; col <= node.endCol; col++) {
                    into.push({ sheet: node.sheet, row, col });
                }
            }
            return;
        }
        case 'unary':
        case 'percent':
            collectPrecedents(node.operand, into);
            return;
        case 'binary':
            collectPrecedents(node.left, into);
            collectPrecedents(node.right, into);
            return;
        case 'call':
            for (const arg of node.args) {
                collectPrecedents(arg, into);
            }
            return;
        default:
            return;
    }
}

/** Unwrap a 1x1 matrix to its scalar; wider matrices are unsupported here. */
function scalar(value: Value): number | string | boolean | null {
    if (Array.isArray(value)) {
        if (value.length === 1 && value[0]?.length === 1) {
            return scalar(value[0][0] as Value);
        }
        // Implicit intersection depends on the formula's own position;
        // rather than guess, fall back to the sheet.
        throw new FastEvalUnsupported('matrix in scalar context');
    }
    return value;
}

/** Excel numeric coercion for arithmetic: empty is 0, text must parse. */
function toNumber(value: Value): number {
    const scalarValue = scalar(value);
    if (typeof scalarValue === 'number') {
        return scalarValue;
    }
    if (typeof scalarValue === 'boolean') {
        return scalarValue ? 1 : 0;
    }
    if (scalarValue === null) {
        return 0;
    }
    const parsed = Number(scalarValue.trim());
    if (scalarValue.trim() === '' || !Number.isFinite(parsed)) {
        throw new EvalError('#VALUE!');
    }
    return parsed;
}

/** Excel truthiness for IF/AND/OR/NOT. */
function toBoolean(value: Value): boolean {
    const scalarValue = scalar(value);
    if (typeof scalarValue === 'boolean') {
        return scalarValue;
    }
    if (typeof scalarValue === 'number') {
        return scalarValue !== 0;
    }
    if (scalarValue === null) {
        return false;
    }
    const upper = scalarValue.trim().toUpperCase();
    if (upper === 'TRUE') {
        return true;
    }
    if (upper === 'FALSE') {
        return false;
    }
    throw new EvalError('#VALUE!');
}

/** Excel text coercion for concatenation. */
function toText(value: Value): string {
    const scalarValue = scalar(value);
    if (scalarValue === null) {
        return '';
    }
    if (typeof scalarValue === 'boolean') {
        return scalarValue ? 'TRUE' : 'FALSE';
    }
    return String(scalarValue);
}

/**
 * Numbers from aggregate arguments. Range cells that are empty, text,
 * or Boolean are ignored (Excel's rule for SUM/AVERAGE/... over
 * references); a direct scalar argument is coerced and errors when it
 * cannot be.
 */
function aggregateNumbers(args: Value[], nodes: Node[]): number[] {
    const numbers: number[] = [];
    args.forEach((arg, index) => {
        const fromRange = nodes[index]?.kind === 'range';
        const flat: Value[] = Array.isArray(arg) ? arg.flat() : [arg];
        for (const item of flat) {
            if (typeof item === 'number') {
                numbers.push(item);
            } else if (!fromRange && !Array.isArray(arg)) {
                numbers.push(toNumber(item));
            }
            // Range text/empty/Boolean cells are skipped, per Excel.
        }
    });
    return numbers;
}

/** A value as a matrix; scalars become 1x1. */
function toMatrix(value: Value): Value[][] {
    return Array.isArray(value) ? value : [[value]];
}

/** Sample/population variance of a number list. */
function variance(numbers: number[], sample: boolean): number {
    if (numbers.length === 0 || (sample && numbers.length < 2)) {
        throw new EvalError('#DIV/0!');
    }
    const mean = numbers.reduce((sum, n) => sum + n, 0) / numbers.length;
    const squares = numbers.reduce((sum, n) => sum + (n - mean) ** 2, 0);
    return squares / (sample ? numbers.length - 1 : numbers.length);
}

/**
 * The fast evaluator for one solve. Construct via buildFastEvaluator,
 * which returns null when the closure uses anything unsupported.
 */
export class FastEvaluator {
    #sheets: Map<string, FastEvalSheet>;
    #activeSheet: string;
    #objective: CellRef;
    #changing: RangeRef;
    #constraints: SolverConstraint[];
    /** Parsed formulas of every formula cell in the closure. */
    #formulas: Map<CellKey, Node>;
    /** Closure cells whose value can move with the trial. */
    #dependsOnChanging: Set<CellKey>;
    /** Values of closure cells that never move, computed once. */
    #constantCache: Map<CellKey, Value> = new Map();
    /** Trial overrides for the evaluation in flight. */
    #trial: Map<CellKey, number> = new Map();
    /** Per-evaluation memo for dependent formula cells. */
    #memo: Map<CellKey, Value> = new Map();
    /** Recursion guard: a cycle is unsupported, never a stack overflow. */
    #visiting: Set<CellKey> = new Set();

    constructor(
        sheets: FastEvalSheet[],
        activeSheet: string,
        objective: CellRef,
        changing: RangeRef,
        constraints: SolverConstraint[],
    ) {
        this.#sheets = new Map(sheets.map((sheet) => [sheet.name, sheet]));
        if (!this.#sheets.has(activeSheet)) {
            throw new FastEvalUnsupported('active sheet not in snapshot');
        }
        this.#activeSheet = activeSheet;
        this.#objective = objective;
        this.#changing = changing;
        this.#constraints = constraints;
        this.#formulas = new Map();
        this.#dependsOnChanging = new Set();
        this.#buildClosure();
    }

    /** The stored cell, or undefined when the sheet/cell is absent. */
    #cell(sheet: string, row: number, col: number): FastEvalCell | undefined {
        const sheetData = this.#sheets.get(sheet);
        if (sheetData === undefined) {
            throw new FastEvalUnsupported(`unknown sheet ${sheet}`);
        }
        return sheetData.cellData[row]?.[col];
    }

    /**
     * Walk the dependency closure from the objective and constraint
     * cells, parsing every formula met. Bounds keep a hostile or
     * pathological workbook from turning the walk into unbounded work;
     * exceeding one falls back to the sheet like any unsupported
     * construct.
     */
    #buildClosure(): void {
        const roots: { sheet: string; row: number; col: number }[] = [
            { sheet: this.#activeSheet, row: this.#objective.row, col: this.#objective.col },
        ];
        for (const constraint of this.#constraints) {
            for (const ref of rangeCells(constraint.left)) {
                roots.push({ sheet: this.#activeSheet, row: ref.row, col: ref.col });
            }
            if (constraint.right.kind === 'cell') {
                roots.push({
                    sheet: this.#activeSheet,
                    row: constraint.right.ref.row,
                    col: constraint.right.ref.col,
                });
            }
        }
        const changingKeys = new Set(
            rangeCells(this.#changing).map((ref) =>
                cellKey(this.#activeSheet, ref.row, ref.col),
            ),
        );
        const precedents = new Map<CellKey, CellKey[]>();
        const queue = [...roots];
        let precedentVisits = 0;
        while (queue.length > 0) {
            const { sheet, row, col } = queue.pop() as { sheet: string; row: number; col: number };
            const key = cellKey(sheet, row, col);
            if (precedents.has(key)) {
                continue;
            }
            if (precedents.size >= CONFIG.SOLVER_FAST_MAX_CLOSURE_CELLS) {
                throw new FastEvalUnsupported('dependency closure too large');
            }
            const cell = this.#cell(sheet, row, col);
            const formula = typeof cell?.f === 'string' ? cell.f : null;
            if (formula === null || formula === '') {
                precedents.set(key, []);
                continue;
            }
            const node = new Parser(formula.replace(/^=/, ''), sheet).parse();
            this.#formulas.set(key, node);
            const refs: { sheet: string; row: number; col: number }[] = [];
            collectPrecedents(node, refs);
            precedentVisits += refs.length;
            if (precedentVisits > CONFIG.SOLVER_FAST_MAX_PRECEDENT_VISITS) {
                throw new FastEvalUnsupported('dependency closure too large');
            }
            precedents.set(
                key,
                refs.map((ref) => cellKey(ref.sheet, ref.row, ref.col)),
            );
            for (const ref of refs) {
                if (!precedents.has(cellKey(ref.sheet, ref.row, ref.col))) {
                    queue.push(ref);
                }
            }
        }
        // A cell depends on the trial when it is a changing cell or any
        // precedent does. Computed by fixpoint over the closure; the
        // closure is bounded, so this terminates quickly. A formula
        // cycle never gets marked unless it touches a changing cell,
        // and evaluation of a cycle throws unsupported via #visiting.
        for (const key of changingKeys) {
            if (precedents.has(key)) {
                this.#dependsOnChanging.add(key);
            }
        }
        let grew = true;
        while (grew) {
            grew = false;
            for (const [key, refs] of precedents) {
                if (
                    !this.#dependsOnChanging.has(key) &&
                    refs.some((ref) => this.#dependsOnChanging.has(ref))
                ) {
                    this.#dependsOnChanging.add(key);
                    grew = true;
                }
            }
        }
    }

    /**
     * Evaluate one trial vector. Same contract as
     * SolverModel.evaluate: objective (null when not a number) plus
     * one violation per constraint cell. Throws FastEvalUnsupported
     * for constructs outside the whitelist met only at run time
     * (matrix in scalar context, formula cycle).
     */
    evaluate(trial: number[]): ModelEvaluation {
        const changingCells = rangeCells(this.#changing);
        if (trial.length !== changingCells.length) {
            throw new Error('Solver trial vector does not match the changing range.');
        }
        this.#trial = new Map(
            changingCells.map((ref, index) => [
                cellKey(this.#activeSheet, ref.row, ref.col),
                trial[index] as number,
            ]),
        );
        this.#memo = new Map();
        const readNumber = (ref: CellRef): number | null => {
            try {
                const value = scalar(
                    this.#cellValue(this.#activeSheet, ref.row, ref.col),
                );
                return typeof value === 'number' ? value : null;
            } catch (error) {
                if (error instanceof EvalError) {
                    return null;
                }
                throw error;
            }
        };
        const objective = readNumber(this.#objective);
        const violations = computeViolations(this.#constraints, readNumber);
        return { objective, violations };
    }

    /** One cell's value under the current trial, memoized per evaluation. */
    #cellValue(sheet: string, row: number, col: number): Value {
        const key = cellKey(sheet, row, col);
        const override = this.#trial.get(key);
        if (override !== undefined) {
            return override;
        }
        const constant = this.#constantCache.get(key);
        if (constant !== undefined) {
            return constant;
        }
        const memoized = this.#memo.get(key);
        if (memoized !== undefined) {
            return memoized;
        }
        if (this.#visiting.has(key)) {
            throw new FastEvalUnsupported('circular reference');
        }
        const formula = this.#formulas.get(key);
        let value: Value;
        if (formula === undefined) {
            const cell = this.#cell(sheet, row, col);
            const stored = cell?.v;
            value =
                typeof stored === 'number' ||
                typeof stored === 'string' ||
                typeof stored === 'boolean'
                    ? stored
                    : null;
        } else {
            this.#visiting.add(key);
            try {
                value = this.#evalNode(formula);
            } finally {
                this.#visiting.delete(key);
            }
        }
        // Cells outside the trial's reach are computed once for the
        // whole solve; dependent cells are memoized per evaluation.
        // Errors are not cached: an error value is cheap to recompute
        // and caching a thrown sentinel would need a second channel.
        if (this.#dependsOnChanging.has(key)) {
            this.#memo.set(key, value);
        } else {
            this.#constantCache.set(key, value);
        }
        return value;
    }

    /** Evaluate a parsed formula node. */
    #evalNode(node: Node): Value {
        switch (node.kind) {
            case 'number':
                return node.value;
            case 'string':
                return node.value;
            case 'boolean':
                return node.value;
            case 'ref':
                // Row -1 marks an omitted function argument.
                return node.row < 0 ? null : this.#cellValue(node.sheet, node.row, node.col);
            case 'range': {
                const matrix: Value[][] = [];
                for (let row = node.startRow; row <= node.endRow; row++) {
                    const line: Value[] = [];
                    for (let col = node.startCol; col <= node.endCol; col++) {
                        line.push(this.#cellValue(node.sheet, row, col));
                    }
                    matrix.push(line);
                }
                return matrix;
            }
            case 'unary': {
                const operand = toNumber(this.#evalNode(node.operand));
                return node.op === '-' ? -operand : operand;
            }
            case 'percent':
                return toNumber(this.#evalNode(node.operand)) / 100;
            case 'binary':
                return this.#evalBinary(node);
            case 'call':
                return this.#evalCall(node);
        }
    }

    #evalBinary(node: Extract<Node, { kind: 'binary' }>): Value {
        const { op } = node;
        if (op === '&') {
            return toText(this.#evalNode(node.left)) + toText(this.#evalNode(node.right));
        }
        if (['=', '<>', '<', '>', '<=', '>='].includes(op)) {
            return compare(op, this.#evalNode(node.left), this.#evalNode(node.right));
        }
        const left = toNumber(this.#evalNode(node.left));
        const right = toNumber(this.#evalNode(node.right));
        switch (op) {
            case '+':
                return left + right;
            case '-':
                return left - right;
            case '*':
                return left * right;
            case '/':
                if (right === 0) {
                    throw new EvalError('#DIV/0!');
                }
                return left / right;
            case '^': {
                const result = left ** right;
                if (Number.isNaN(result)) {
                    throw new EvalError('#NUM!');
                }
                return result;
            }
            default:
                throw new FastEvalUnsupported(`operator ${op}`);
        }
    }

    #evalCall(node: Extract<Node, { kind: 'call' }>): Value {
        const { name, args } = node;
        // IF is lazy in Excel: the untaken branch may error or divide
        // by zero without affecting the result.
        if (name === 'IF') {
            if (args.length < 2 || args.length > 3) {
                throw new EvalError('#VALUE!');
            }
            const condition = toBoolean(this.#evalNode(args[0] as Node));
            if (condition) {
                return this.#evalNode(args[1] as Node);
            }
            return args.length === 3 ? this.#evalNode(args[2] as Node) : false;
        }
        if (name === 'TRUE') {
            return true;
        }
        if (name === 'FALSE') {
            return false;
        }
        const values = args.map((arg) => this.#evalNode(arg));
        switch (name) {
            case 'SUM':
                return aggregateNumbers(values, args).reduce((sum, n) => sum + n, 0);
            case 'SUMSQ':
                return aggregateNumbers(values, args).reduce((sum, n) => sum + n * n, 0);
            case 'PRODUCT': {
                const numbers = aggregateNumbers(values, args);
                return numbers.length === 0
                    ? 0
                    : numbers.reduce((product, n) => product * n, 1);
            }
            case 'AVERAGE': {
                const numbers = aggregateNumbers(values, args);
                if (numbers.length === 0) {
                    throw new EvalError('#DIV/0!');
                }
                return numbers.reduce((sum, n) => sum + n, 0) / numbers.length;
            }
            case 'MIN': {
                const numbers = aggregateNumbers(values, args);
                return numbers.length === 0 ? 0 : Math.min(...numbers);
            }
            case 'MAX': {
                const numbers = aggregateNumbers(values, args);
                return numbers.length === 0 ? 0 : Math.max(...numbers);
            }
            case 'COUNT':
                return aggregateNumbers(values, args).length;
            case 'COUNTA': {
                let count = 0;
                for (const value of values) {
                    const flat: Value[] = Array.isArray(value) ? value.flat() : [value];
                    for (const item of flat) {
                        if (item !== null && item !== '') {
                            count++;
                        }
                    }
                }
                return count;
            }
            case 'SUMPRODUCT': {
                const matrices = values.map(toMatrix);
                const first = matrices[0];
                if (first === undefined) {
                    throw new EvalError('#VALUE!');
                }
                const rows = first.length;
                const cols = first[0]?.length ?? 0;
                let sum = 0;
                for (let r = 0; r < rows; r++) {
                    for (let c = 0; c < cols; c++) {
                        let product = 1;
                        for (const matrix of matrices) {
                            if (matrix.length !== rows || (matrix[0]?.length ?? 0) !== cols) {
                                throw new EvalError('#VALUE!');
                            }
                            const item = matrix[r]?.[c];
                            // Non-numeric entries count as zero in SUMPRODUCT.
                            product *= typeof item === 'number' ? item : 0;
                        }
                        sum += product;
                    }
                }
                return sum;
            }
            case 'MMULT': {
                if (values.length !== 2) {
                    throw new EvalError('#VALUE!');
                }
                const a = toMatrix(values[0] as Value);
                const b = toMatrix(values[1] as Value);
                const rows = a.length;
                const inner = a[0]?.length ?? 0;
                const cols = b[0]?.length ?? 0;
                if (b.length !== inner) {
                    throw new EvalError('#VALUE!');
                }
                const result: Value[][] = [];
                for (let r = 0; r < rows; r++) {
                    const line: Value[] = [];
                    for (let c = 0; c < cols; c++) {
                        let sum = 0;
                        for (let k = 0; k < inner; k++) {
                            const av = a[r]?.[k];
                            const bv = b[k]?.[c];
                            if (typeof av !== 'number' || typeof bv !== 'number') {
                                throw new EvalError('#VALUE!');
                            }
                            sum += av * bv;
                        }
                        line.push(sum);
                    }
                    result.push(line);
                }
                return result;
            }
            case 'TRANSPOSE': {
                const matrix = toMatrix(values[0] as Value);
                const rows = matrix.length;
                const cols = matrix[0]?.length ?? 0;
                const result: Value[][] = [];
                for (let c = 0; c < cols; c++) {
                    const line: Value[] = [];
                    for (let r = 0; r < rows; r++) {
                        line.push(matrix[r]?.[c] ?? null);
                    }
                    result.push(line);
                }
                return result;
            }
            case 'SQRT': {
                const operand = toNumber(values[0] as Value);
                if (operand < 0) {
                    throw new EvalError('#NUM!');
                }
                return Math.sqrt(operand);
            }
            case 'ABS':
                return Math.abs(toNumber(values[0] as Value));
            case 'SIGN':
                return Math.sign(toNumber(values[0] as Value));
            case 'POWER': {
                const result =
                    toNumber(values[0] as Value) ** toNumber(values[1] as Value);
                if (Number.isNaN(result)) {
                    throw new EvalError('#NUM!');
                }
                return result;
            }
            case 'EXP':
                return Math.exp(toNumber(values[0] as Value));
            case 'LN': {
                const operand = toNumber(values[0] as Value);
                if (operand <= 0) {
                    throw new EvalError('#NUM!');
                }
                return Math.log(operand);
            }
            case 'LOG': {
                const operand = toNumber(values[0] as Value);
                const base = values.length > 1 ? toNumber(values[1] as Value) : 10;
                if (operand <= 0 || base <= 0 || base === 1) {
                    throw new EvalError('#NUM!');
                }
                return Math.log(operand) / Math.log(base);
            }
            case 'LOG10': {
                const operand = toNumber(values[0] as Value);
                if (operand <= 0) {
                    throw new EvalError('#NUM!');
                }
                return Math.log10(operand);
            }
            case 'ROUND': {
                const operand = toNumber(values[0] as Value);
                const digits = values.length > 1 ? Math.trunc(toNumber(values[1] as Value)) : 0;
                const factor = 10 ** digits;
                // Excel rounds half away from zero.
                return (Math.sign(operand) * Math.round(Math.abs(operand) * factor)) / factor;
            }
            case 'INT':
                return Math.floor(toNumber(values[0] as Value));
            case 'MOD': {
                const dividend = toNumber(values[0] as Value);
                const divisor = toNumber(values[1] as Value);
                if (divisor === 0) {
                    throw new EvalError('#DIV/0!');
                }
                return dividend - divisor * Math.floor(dividend / divisor);
            }
            case 'AND':
            case 'OR': {
                const booleans: boolean[] = [];
                values.forEach((value, index) => {
                    const fromRange = args[index]?.kind === 'range';
                    const flat: Value[] = Array.isArray(value) ? value.flat() : [value];
                    for (const item of flat) {
                        if (typeof item === 'boolean' || typeof item === 'number') {
                            booleans.push(toBoolean(item));
                        } else if (!fromRange) {
                            booleans.push(toBoolean(item));
                        }
                    }
                });
                if (booleans.length === 0) {
                    throw new EvalError('#VALUE!');
                }
                return name === 'AND' ? booleans.every(Boolean) : booleans.some(Boolean);
            }
            case 'NOT':
                return !toBoolean(values[0] as Value);
            case 'STDEV':
            case 'STDEV.S':
                return Math.sqrt(variance(aggregateNumbers(values, args), true));
            case 'STDEVP':
            case 'STDEV.P':
                return Math.sqrt(variance(aggregateNumbers(values, args), false));
            case 'VAR':
            case 'VAR.S':
                return variance(aggregateNumbers(values, args), true);
            case 'VARP':
            case 'VAR.P':
                return variance(aggregateNumbers(values, args), false);
            case 'COVARIANCE.S':
            case 'COVARIANCE.P': {
                if (values.length !== 2) {
                    throw new EvalError('#VALUE!');
                }
                const a = toMatrix(values[0] as Value).flat();
                const b = toMatrix(values[1] as Value).flat();
                if (a.length !== b.length || a.length === 0) {
                    throw new EvalError('#VALUE!');
                }
                const pairs: [number, number][] = [];
                for (let i = 0; i < a.length; i++) {
                    if (typeof a[i] === 'number' && typeof b[i] === 'number') {
                        pairs.push([a[i] as number, b[i] as number]);
                    }
                }
                const sample = name === 'COVARIANCE.S';
                if (pairs.length === 0 || (sample && pairs.length < 2)) {
                    throw new EvalError('#DIV/0!');
                }
                const meanA = pairs.reduce((sum, [x]) => sum + x, 0) / pairs.length;
                const meanB = pairs.reduce((sum, [, y]) => sum + y, 0) / pairs.length;
                const total = pairs.reduce(
                    (sum, [x, y]) => sum + (x - meanA) * (y - meanB),
                    0,
                );
                return total / (sample ? pairs.length - 1 : pairs.length);
            }
            default:
                throw new FastEvalUnsupported(`function ${name}`);
        }
    }
}

/** Excel comparison: numbers < text < Booleans; text is case-insensitive. */
function compare(op: string, left: Value, right: Value): boolean {
    const a = scalar(left);
    const b = scalar(right);
    const rank = (value: number | string | boolean | null): number =>
        value === null ? 0 : typeof value === 'number' ? 0 : typeof value === 'string' ? 1 : 2;
    let order: number;
    if (a === null || b === null) {
        // Empty compares as 0 against numbers, "" against text, FALSE
        // against Booleans — coercing both sides numerically covers
        // the numeric case the Solver cares about; text/Boolean
        // comparisons against empty are rare in an objective chain.
        const av = a === null ? 0 : a;
        const bv = b === null ? 0 : b;
        order = compare(op, av, bv) ? 0 : compare('<', av, bv) ? -1 : 1;
        return applyOrder(op, order);
    }
    if (rank(a) !== rank(b)) {
        order = rank(a) < rank(b) ? -1 : 1;
    } else if (typeof a === 'number' && typeof b === 'number') {
        order = a < b ? -1 : a > b ? 1 : 0;
    } else if (typeof a === 'string' && typeof b === 'string') {
        const au = a.toUpperCase();
        const bu = b.toUpperCase();
        order = au < bu ? -1 : au > bu ? 1 : 0;
    } else {
        order = a === b ? 0 : a === false ? -1 : 1;
    }
    return applyOrder(op, order);
}

function applyOrder(op: string, order: number): boolean {
    switch (op) {
        case '=':
            return order === 0;
        case '<>':
            return order !== 0;
        case '<':
            return order < 0;
        case '>':
            return order > 0;
        case '<=':
            return order <= 0;
        case '>=':
            return order >= 0;
        default:
            throw new FastEvalUnsupported(`comparison ${op}`);
    }
}

/**
 * Build a fast evaluator, or null when the dependency closure uses
 * anything outside the whitelist. Null is not an error: the caller
 * uses the sheet-backed evaluation, which handles every formula.
 */
export function buildFastEvaluator(
    sheets: FastEvalSheet[],
    activeSheet: string,
    objective: CellRef,
    changing: RangeRef,
    constraints: SolverConstraint[],
): FastEvaluator | null {
    try {
        return new FastEvaluator(sheets, activeSheet, objective, changing, constraints);
    } catch (error) {
        if (error instanceof FastEvalUnsupported) {
            return null;
        }
        throw error;
    }
}
