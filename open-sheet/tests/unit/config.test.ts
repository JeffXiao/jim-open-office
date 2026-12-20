/**
 * Unit tests for the frozen app config (src/config.ts).
 * Guards the web-development rule that every number lives in one frozen
 * config object, and pins the ids the workbook and export share.
 */
import { describe, expect, it } from 'vitest';
import { CONFIG } from '../../src/config';

describe('CONFIG', () => {
    it('is frozen, so no module can mutate it at runtime', () => {
        expect(Object.isFrozen(CONFIG)).toBe(true);
    });

    it('pins the Univer version the package.json pins', () => {
        expect(CONFIG.UNIVER_VERSION).toBe('1.5.2');
    });

    it('carries the app version shown in the footer, as a dotted number', () => {
        // The footer shows it as "v" + this value; bump it on each release.
        expect(CONFIG.APP_VERSION).toMatch(/^\d+\.\d+$/);
    });

    it('names the Univer mount point', () => {
        expect(CONFIG.UNIVER_CONTAINER_ID).toBe('univer-container');
    });

    it('names the legacy IndexedDB database deleted at startup', () => {
        // The app saves nothing to the browser any more (Dec 19, 2026);
        // the name survives only so startup can delete the stale
        // autosave record older builds left behind.
        expect(CONFIG.IDB_DB_NAME).toBe('jim-open-office');
    });

    it('names the workbook and its single sheet', () => {
        expect(CONFIG.WORKBOOK_ID).toBe('open-sheet-workbook');
        expect(CONFIG.WORKBOOK_NAME).toBe('Untitled');
        expect(CONFIG.SHEET_ID).toBe('sheet-1');
        expect(CONFIG.SHEET_NAME).toBe('Sheet1');
    });

    it('exports as workbook.xlsx', () => {
        expect(CONFIG.EXPORT_FILE_NAME).toBe('workbook.xlsx');
    });

    it('has no Google client ID yet, so sign-in is unconfigured', () => {
        expect(CONFIG.GOOGLE_CLIENT_ID).toBe('');
    });

    it('keeps the signed-in identity under its own sessionStorage key', () => {
        expect(CONFIG.AUTH_STORAGE_KEY).toBe('open-sheet-auth');
    });

    it('has a non-empty status message for every state', () => {
        const messages = [
            CONFIG.STATUS_LOADING,
            CONFIG.STATUS_READY,
            CONFIG.STATUS_EXPORTED,
            CONFIG.STATUS_EXPORT_FAILED,
            CONFIG.STATUS_RESET,
            CONFIG.STATUS_OPEN_FAILED,
            CONFIG.STATUS_OPEN_TOO_LARGE,
            CONFIG.STATUS_SIGN_IN_NOT_SET_UP,
            CONFIG.STATUS_SIGN_IN_UNAVAILABLE,
            CONFIG.STATUS_SIGN_IN_FAILED,
            CONFIG.STATUS_SIGNED_OUT,
            CONFIG.STATUS_SOLVER_INVALID,
            CONFIG.STATUS_SOLVER_CANCELLED,
            CONFIG.STATUS_SOLVER_INFEASIBLE,
            CONFIG.STATUS_SOLVER_RESTORED,
            CONFIG.STATUS_CF_OPEN_FAILED,
        ];
        expect(messages).toHaveLength(16);
        for (const message of messages) {
            expect(typeof message).toBe('string');
            expect(message.length).toBeGreaterThan(0);
        }
    });

    it('pins the exact wording of the solver, open, and formatting statuses', () => {
        expect(CONFIG.STATUS_OPEN_FAILED).toBe(
            'Couldn’t open that file — it may not be a valid spreadsheet file.',
        );
        expect(CONFIG.STATUS_OPEN_TOO_LARGE).toBe(
            'That spreadsheet is over the 50 MiB import limit.',
        );
        expect(CONFIG.STATUS_SOLVER_INVALID).toBe(
            'Solver parameters are not valid — check the dialog.',
        );
        expect(CONFIG.STATUS_SOLVER_CANCELLED).toBe(
            'Solver cancelled — original values restored.',
        );
        expect(CONFIG.STATUS_SOLVER_INFEASIBLE).toBe(
            'Solver could not find a feasible solution — original values restored.',
        );
        expect(CONFIG.STATUS_SOLVER_RESTORED).toBe(
            'Solver solution discarded — original values restored.',
        );
        expect(CONFIG.STATUS_CF_OPEN_FAILED).toBe(
            'Conditional formatting could not open — see the browser console.',
        );
    });

    it('caps the solver problem size', () => {
        expect(CONFIG.SOLVER_MAX_VARIABLES).toBe(100);
        expect(CONFIG.SOLVER_MAX_CONSTRAINTS).toBe(100);
        expect(CONFIG.SOLVER_MAX_CONSTRAINT_CELLS).toBe(1000);
    });

    it('caps the sheet to Excel limits', () => {
        expect(CONFIG.SOLVER_MAX_COLUMNS).toBe(16384);
        expect(CONFIG.SOLVER_MAX_ROWS).toBe(1048576);
    });

    it('refuses uploads over 50 MiB before allocating them', () => {
        expect(CONFIG.OPEN_MAX_FILE_BYTES).toBe(50 * 1024 * 1024);
    });

    it('accepts only spreadsheet files in the Open picker', () => {
        expect(CONFIG.OPEN_ACCEPT).toBe('.xlsx,.xls');
    });

    it('waits 5 s for the Google sign-in script, polling every 100 ms', () => {
        expect(CONFIG.GIS_WAIT_TIMEOUT_MS).toBe(5000);
        expect(CONFIG.GIS_POLL_INTERVAL_MS).toBe(100);
    });

    it('pins the solver tuning values', () => {
        expect(CONFIG.SOLVER_MAX_ITERATIONS).toBe(10000);
        expect(CONFIG.SOLVER_TOLERANCE).toBe(1e-6);
        expect(CONFIG.SOLVER_GRAD_STEP).toBe(1e-6);
        expect(CONFIG.SOLVER_GRAD_TOLERANCE).toBe(1e-6);
        expect(CONFIG.SOLVER_GRAD_RESIDUAL_TOLERANCE).toBe(1e-5);
        expect(CONFIG.SOLVER_LBFGS_MEMORY).toBe(5);
        expect(CONFIG.SOLVER_LINE_SEARCH_MAX_TRIALS).toBe(20);
        expect(CONFIG.SOLVER_LINE_SEARCH_MAX_EXPANSIONS).toBe(10);
        expect(CONFIG.SOLVER_LINE_SEARCH_C1).toBe(1e-4);
        expect(CONFIG.SOLVER_LINE_SEARCH_MAX_STEP).toBe(0.15);
        expect(CONFIG.SOLVER_STAGNATION_LIMIT).toBe(5000);
        expect(CONFIG.SOLVER_FEASIBILITY_TOLERANCE).toBe(1e-6);
        expect(CONFIG.SOLVER_PROJECTION_ROUNDS).toBe(3);
        expect(CONFIG.SOLVER_INITIAL_PENALTY).toBe(1);
        expect(CONFIG.SOLVER_PENALTY_GROWTH).toBe(10);
        expect(CONFIG.SOLVER_MAX_OUTER_ROUNDS).toBe(8);
        expect(CONFIG.SOLVER_INFEASIBLE_INNER_ITERATION_LIMIT).toBe(200);
        expect(CONFIG.SOLVER_GRADIENT_ROUND_ITERATION_LIMIT).toBe(400);
        expect(CONFIG.SOLVER_MIN_OUTER_ROUNDS_BEFORE_POLISH).toBe(4);
        expect(CONFIG.SOLVER_SETTLE_ATTEMPTS).toBe(10);
        expect(CONFIG.SOLVER_DISPLAY_WRITE_INTERVAL_MS).toBe(2500);
        expect(CONFIG.SOLVER_POLISH_MAX_EVALUATIONS).toBe(6000);
        expect(CONFIG.SOLVER_POLISH_PAIRS_PER_STEP).toBe(10);
        expect(CONFIG.SOLVER_POLISH_STEP_FLOOR).toBe(2.5e-4);
        expect(CONFIG.SOLVER_STEP_FRACTION).toBe(0.1);
        expect(CONFIG.SOLVER_STEP_FALLBACK).toBe(0.1);
        expect(CONFIG.SOLVER_STEPS_PER_SLICE).toBe(10);
        expect(CONFIG.SOLVER_NON_FINITE_PENALTY).toBe(1e15);
        expect(CONFIG.SOLVER_MAX_VIOLATION).toBe(1e6);
        expect(CONFIG.SOLVER_UNBOUNDED_VALUE).toBe(1e10);
        expect(CONFIG.SOLVER_NM_REFLECTION).toBe(1);
        expect(CONFIG.SOLVER_NM_EXPANSION).toBe(2);
        expect(CONFIG.SOLVER_NM_CONTRACTION).toBe(0.5);
        expect(CONFIG.SOLVER_NM_SHRINK).toBe(0.5);
    });

    it('is frozen deeply enough: every value is a primitive, so a shallow freeze suffices', () => {
        for (const value of Object.values(CONFIG)) {
            expect(['string', 'number'].includes(typeof value)).toBe(true);
        }
        // A mutation attempt is a no-op (or throws in strict mode) and the
        // value stays put either way — nothing nested exists to mutate.
        try {
            (CONFIG as Record<string, unknown>).SOLVER_MAX_VARIABLES = 999;
            (CONFIG as Record<string, unknown>).STATUS_READY = 'hacked';
        } catch {
            // Strict mode throws on a frozen assignment; that is also fine.
        }
        expect(CONFIG.SOLVER_MAX_VARIABLES).toBe(100);
        expect(CONFIG.STATUS_READY).toBe('Ready — blank workbook.');
    });
});
