/**
 * Named Solver models saved with the workbook.
 *
 * The dialog's "Saved model" menu lists these by name; picking one loads
 * its parameters into the dialog. They live only in IndexedDB, next to
 * the workbook snapshot — the .xlsx export still writes solver_* names
 * for the current/last-used parameters only (see src/exporter.ts), so a
 * saved model never travels in an exported file.
 *
 * The list is stored oldest first (save order). Names are unique
 * case-insensitively: saving under an existing name overwrites it. All
 * of this module is pure (no IndexedDB, no DOM) so it is unit-testable;
 * the storage boundary lives in src/storage.ts.
 */
import { CONFIG } from '../config';
import { validateStoredSolverParams, type SolverParams } from './params';

/** A Solver setup saved under a name, listed in the dialog's Saved model menu. */
export type SavedSolver = {
    name: string;
    params: SolverParams;
};

/** Plain-object check for entries read back from storage (same shape as params.ts). */
function isRecord(value: unknown): value is Record<string, unknown> {
    return typeof value === 'object' && value !== null && !Array.isArray(value);
}

/**
 * Validate a stored saved-models list (IndexedDB boundary — never trust
 * what is read back). Anything that is not an array, or an entry whose
 * name is not a non-empty string (after trimming) or is longer than the
 * name cap, or whose parameters fail validateStoredSolverParams, is
 * dropped. Duplicates (case-insensitive name) keep the first entry. The
 * result is capped at SOLVER_MAX_SAVED_MODELS; extras beyond the cap
 * are dropped, oldest-first order preserved.
 */
export function validateStoredSavedSolvers(raw: unknown): SavedSolver[] {
    if (!Array.isArray(raw)) {
        return [];
    }
    const kept: SavedSolver[] = [];
    const seen = new Set<string>();
    for (const entry of raw) {
        // Stop once the cap is reached: later entries are dropped, even
        // if they are valid — the cap bounds the stored record.
        if (kept.length >= CONFIG.SOLVER_MAX_SAVED_MODELS) {
            break;
        }
        if (!isRecord(entry)) {
            continue;
        }
        const { name, params } = entry;
        if (typeof name !== 'string') {
            continue;
        }
        const trimmed = name.trim();
        if (trimmed === '' || trimmed.length > CONFIG.SOLVER_MAX_SAVED_NAME_LENGTH) {
            continue;
        }
        const key = trimmed.toLowerCase();
        if (seen.has(key)) {
            continue;
        }
        const valid = validateStoredSolverParams(params);
        if (valid === null) {
            continue;
        }
        seen.add(key);
        kept.push({ name: trimmed, params: valid });
    }
    return kept;
}

/**
 * Save (or overwrite) a model. The name is trimmed; a case-insensitive
 * match is replaced in place, otherwise the model is appended. The
 * count cap is enforced by dropping the oldest entries beyond it — a
 * replace never grows the list, so this only ever drops at most the
 * oldest one entry on an append. The parameters are copied so later
 * edits to the caller's object cannot mutate the stored list. A blank
 * name is a no-op (the dialog rejects it before calling this).
 */
export function upsertSavedSolver(list: SavedSolver[], name: string, params: SolverParams): SavedSolver[] {
    const trimmed = name.trim();
    if (trimmed === '') {
        return [...list];
    }
    const saved: SavedSolver = {
        name: trimmed,
        params: {
            ...params,
            constraints: params.constraints.map((constraint) => ({ ...constraint })),
        },
    };
    const next = [...list];
    const index = next.findIndex((entry) => entry.name.toLowerCase() === trimmed.toLowerCase());
    if (index >= 0) {
        next[index] = saved;
    } else {
        next.push(saved);
    }
    while (next.length > CONFIG.SOLVER_MAX_SAVED_MODELS) {
        next.shift();
    }
    return next;
}

/** Remove a model by name (case-insensitive); a missing name leaves the list unchanged. */
export function removeSavedSolver(list: SavedSolver[], name: string): SavedSolver[] {
    const key = name.trim().toLowerCase();
    return list.filter((entry) => entry.name.toLowerCase() !== key);
}

/** Find a model by name (case-insensitive); undefined when there is no match. */
export function findSavedSolver(list: SavedSolver[], name: string): SavedSolver | undefined {
    const key = name.trim().toLowerCase();
    return list.find((entry) => entry.name.toLowerCase() === key);
}
