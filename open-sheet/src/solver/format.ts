/**
 * Number formatting for the Solver's progress line and results view.
 *
 * Kept in its own module (rather than in app.ts) so it can be unit-tested:
 * app.ts pulls in Univer and the DOM, this file pulls in nothing.
 */

/**
 * Format a solver number for display ('—' when there is none).
 *
 * Large and tiny magnitudes use exponential notation so the results view
 * stays readable (a Sharpe of 1234567 or a tolerance of 0.0000001 would
 * otherwise run off the row); ordinary values are rounded to 4 decimal
 * places, which is finer than the solver's own tolerance (1e-6) but
 * coarser than the full double-precision noise.
 */
export function formatSolverNumber(value: number | null): string {
    if (value === null || !Number.isFinite(value)) {
        return '—';
    }
    if (value !== 0 && (Math.abs(value) >= 1e6 || Math.abs(value) < 1e-4)) {
        return value.toExponential(3);
    }
    return String(Math.round(value * 10000) / 10000);
}
