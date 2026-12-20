/**
 * Throttled display write-back for fast Solver runs (Jeff, Dec 19,
 * 2026: "When it is running, the cells numbers used to change but
 * not any more").
 *
 * The fast evaluator (src/solver/fast-eval.ts) evaluates trials from
 * a frozen snapshot without touching the sheet, so the changing
 * cells sat at their original values for the whole solve — correct,
 * but the sheet looked frozen. Writing every trial back would
 * restore the movement and destroy the speedup: one sheet write
 * triggers a whole-workbook recalculation (measured ~1.2–2.8s on a
 * three-sheet portfolio file), while the fast path evaluates
 * thousands of trials per second.
 *
 * The compromise is cosmetic only: every
 * CONFIG.SOLVER_DISPLAY_WRITE_INTERVAL_MS, the app writes the
 * engine's current best point (best feasible, else least violating)
 * into the changing cells so the user sees the search move. The
 * write is never awaited, never read back, and cannot feed into
 * evaluation — the fast evaluator's snapshot was frozen and
 * cross-checked before the run started. End states stay exact
 * because Keep writes the final solution and Cancel/Close/restore
 * write the originals over whatever the display last showed.
 *
 * This module is the pure decision seam (when is a display write
 * due?) so the throttle can be unit-tested without a browser; the
 * app owns the actual write and its failure handling.
 */

/** Inputs to the display-write decision, all plain values. */
export type DisplayWriteDecision = {
    /** Current time in milliseconds (performance.now() in the app). */
    now: number;
    /** When the last display write happened (run start counts). */
    lastWriteAt: number;
    /** The point last shown in the changing cells (initially the start). */
    lastWritten: readonly number[];
    /** The engine's current best point, candidate for display. */
    next: readonly number[];
    /** Minimum milliseconds between display writes. */
    intervalMs: number;
};

/**
 * True when two points are identical element-wise. Exact equality,
 * not a tolerance: the display exists to show movement, and a best
 * point that changed at all — even in the last decimal — is
 * movement worth showing once the interval has elapsed. (The
 * interval, not an epsilon, is what bounds the write rate.)
 */
export function sameDisplayPoint(
    a: readonly number[],
    b: readonly number[],
): boolean {
    if (a.length !== b.length) {
        return false;
    }
    for (let index = 0; index < a.length; index++) {
        if (a[index] !== b[index]) {
            return false;
        }
    }
    return true;
}

/**
 * Decide whether a display write is due. All three conditions:
 * there is a point to show, the throttle interval has elapsed since
 * the last write (or the run start, so a solve that finishes
 * quickly never writes at all — the final Keep/restore write is
 * the only one), and the best point actually moved since it was
 * last shown (rewriting identical values would trigger a pointless
 * whole-workbook recalculation).
 */
export function shouldWriteDisplay(decision: DisplayWriteDecision): boolean {
    if (decision.next.length === 0) {
        return false;
    }
    if (decision.now - decision.lastWriteAt < decision.intervalMs) {
        return false;
    }
    return !sameDisplayPoint(decision.lastWritten, decision.next);
}
