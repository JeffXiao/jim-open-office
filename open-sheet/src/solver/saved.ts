/**
 * Named Solver models saved with the workbook.
 *
 * The dialog's "Saved model" menu lists these by name; picking one loads
 * its parameters into the dialog. They travel in the exported .xlsx
 * file (Jeff, Dec 19, 2026: saving a file saves everything, and the
 * site starts empty — nothing is kept in the browser). Excel has no
 * place for named Solver models, so they ride as hidden defined names
 * carrying chunked base64url JSON (see solverStateToDefinedNames
 * below); the current/last-used parameters additionally travel as
 * Excel's own solver_* names (src/exporter.ts) so Excel itself sees
 * the active model.
 *
 * The list is stored oldest first (save order). Names are unique
 * case-insensitively: saving under an existing name overwrites it. All
 * of this module is pure (no DOM) so it is unit-testable; the file
 * boundary lives in src/exporter.ts / src/importer.ts.
 */
import { CONFIG } from '../config';
import {
    validateStoredSolverParams,
    type HiddenDefinedName,
    type SolverParams,
} from './params';

/** A Solver setup saved under a name, listed in the dialog's Saved model menu. */
export type SavedSolver = {
    name: string;
    params: SolverParams;
};

/** Plain-object check for entries read back from a file (same shape as params.ts). */
function isRecord(value: unknown): value is Record<string, unknown> {
    return typeof value === 'object' && value !== null && !Array.isArray(value);
}

/**
 * Validate a saved-models list read from a file (file boundary — never
 * trust what is read back). Anything that is not an array, or an entry whose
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
        // if they are valid — the cap bounds the file payload.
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
 * edits to the caller's object cannot mutate the saved list. A blank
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

/**
 * The Solver state that travels in the file beyond Excel's solver_*
 * names: the saved-models list, plus the current parameters when they
 * are half-filled (a complete model travels as solver_* names and is
 * authoritative on import, so `current` is only carried when those
 * names cannot describe it — see src/exporter.ts). `current` is null
 * when there is nothing extra to carry.
 */
export type SolverFileState = {
    current: SolverParams | null;
    models: SavedSolver[];
};

/** Defined-name prefix for the chunked payload; deliberately not solver_*, which is Excel's namespace. */
const STATE_NAME_PREFIX = 'opensheet_solver_state_';
/** Name holding the chunk count, as a bare number like Excel's solver_num. */
const STATE_COUNT_NAME = `${STATE_NAME_PREFIX}num`;
/** Payload format version, so a future shape can be told apart on import. */
const STATE_PAYLOAD_VERSION = 1;

/** UTF-8 bytes as base64url (no padding): safe inside a quoted defined-name constant, no escaping anywhere. */
function bytesToBase64Url(bytes: Uint8Array): string {
    // btoa takes a binary string; building it in slices keeps the
    // argument count of String.fromCharCode bounded on large payloads.
    let binary = '';
    const sliceSize = 8192;
    for (let offset = 0; offset < bytes.length; offset += sliceSize) {
        binary += String.fromCharCode(...bytes.subarray(offset, offset + sliceSize));
    }
    return btoa(binary).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

/** Inverse of bytesToBase64Url; null on any character outside the alphabet. */
function base64UrlToBytes(text: string): Uint8Array | null {
    if (!/^[A-Za-z0-9_-]*$/.test(text)) {
        return null;
    }
    const base64 = text.replace(/-/g, '+').replace(/_/g, '/');
    const padded = base64 + '='.repeat((4 - (base64.length % 4)) % 4);
    let binary: string;
    try {
        binary = atob(padded);
    } catch {
        return null;
    }
    const bytes = new Uint8Array(binary.length);
    for (let index = 0; index < binary.length; index++) {
        bytes[index] = binary.charCodeAt(index);
    }
    return bytes;
}

/**
 * The Solver file state as hidden defined names, ready for a SheetJS
 * workbook's Workbook.Names. Returns [] when there is nothing to carry
 * (no saved models and no half-filled current parameters), so a plain
 * export stays a plain Excel file.
 *
 * Why defined names: they are workbook-level metadata Excel preserves
 * across its own saves, they are hidden from the Name Manager list
 * view a user browses, and they add no visible sheet (a veryHidden
 * sheet would also work, but SheetJS support for sheet state is
 * thinner and the sheet would need filtering back out on import).
 * Each chunk is a quoted string constant — a legal defined-name
 * formula — holding base64url, so model names in any language survive
 * without quote-escaping rules.
 *
 * Size: the payload is capped at SOLVER_STATE_MAX_CHUNKS chunks. A
 * state that somehow exceeds it (fifty models with a hundred maximal
 * constraints each) drops its oldest models until it fits — the file
 * stays valid and the newest work is kept, the same policy as the
 * 50-model cap. A half-filled `current` is never dropped: it is one
 * parameter set, far below the cap on its own.
 */
export function solverStateToDefinedNames(state: SolverFileState): HiddenDefinedName[] {
    if (state.current === null && state.models.length === 0) {
        return [];
    }
    let models = state.models.slice(0, CONFIG.SOLVER_MAX_SAVED_MODELS);
    for (;;) {
        const payload = JSON.stringify({
            v: STATE_PAYLOAD_VERSION,
            current: state.current,
            models,
        });
        const encoded = bytesToBase64Url(new TextEncoder().encode(payload));
        const chunkCount = Math.ceil(encoded.length / CONFIG.SOLVER_STATE_CHUNK_CHARS);
        if (chunkCount <= CONFIG.SOLVER_STATE_MAX_CHUNKS) {
            const names: HiddenDefinedName[] = [
                { Name: STATE_COUNT_NAME, Ref: String(chunkCount), Hidden: true },
            ];
            for (let index = 0; index < chunkCount; index++) {
                const chunk = encoded.slice(
                    index * CONFIG.SOLVER_STATE_CHUNK_CHARS,
                    (index + 1) * CONFIG.SOLVER_STATE_CHUNK_CHARS,
                );
                names.push({
                    Name: `${STATE_NAME_PREFIX}${index + 1}`,
                    Ref: `"${chunk}"`,
                    Hidden: true,
                });
            }
            return names;
        }
        if (models.length === 0) {
            // Unreachable in practice (one parameter set cannot reach
            // the cap once string lengths are bounded), but never emit
            // an over-cap payload: no names beats a broken file.
            return [];
        }
        models = models.slice(1);
    }
}

/**
 * Read the Solver file state back from a workbook's defined names.
 * Returns null when the file carries no payload (an Excel-created or
 * older Open Sheet file) or when the payload fails any check — the
 * importer then falls back to Excel's solver_* names alone. Every
 * bound is checked before the work it bounds: the chunk count is a
 * safe integer within the cap before any chunk is read, each chunk
 * matches the base64url alphabet before decoding, and the decoded
 * JSON passes the same validators as any other file data, so a
 * hostile file cannot inject unbounded or malformed models.
 */
export function extractSolverFileState(
    names: readonly { Name?: unknown; Ref?: unknown }[] | undefined,
): SolverFileState | null {
    if (names === undefined || names.length === 0) {
        return null;
    }
    const byName = new Map<string, string>();
    for (const entry of names) {
        if (typeof entry.Name === 'string' && typeof entry.Ref === 'string') {
            byName.set(entry.Name.toLowerCase(), entry.Ref);
        }
    }
    const countRef = byName.get(STATE_COUNT_NAME);
    if (countRef === undefined) {
        return null;
    }
    const count = Number(countRef);
    if (
        !Number.isSafeInteger(count) ||
        count < 1 ||
        count > CONFIG.SOLVER_STATE_MAX_CHUNKS
    ) {
        return null;
    }
    let encoded = '';
    for (let index = 1; index <= count; index++) {
        const ref = byName.get(`${STATE_NAME_PREFIX}${index}`);
        // Chunks are quoted string constants; anything else (a cell
        // ref, a formula) is not our payload and rejects the whole
        // state rather than guessing at a partial decode.
        if (ref === undefined || ref.length < 2 || !ref.startsWith('"') || !ref.endsWith('"')) {
            return null;
        }
        const chunk = ref.slice(1, -1);
        if (chunk.length > CONFIG.SOLVER_STATE_CHUNK_CHARS) {
            return null;
        }
        encoded += chunk;
    }
    const bytes = base64UrlToBytes(encoded);
    if (bytes === null) {
        return null;
    }
    let payload: unknown;
    try {
        payload = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes));
    } catch {
        return null;
    }
    if (!isRecord(payload) || payload.v !== STATE_PAYLOAD_VERSION) {
        return null;
    }
    return {
        current: validateStoredSolverParams(payload.current),
        models: validateStoredSavedSolvers(payload.models),
    };
}
