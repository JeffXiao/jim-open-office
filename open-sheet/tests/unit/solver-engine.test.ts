/**
 * Unit tests for the Solver engine (src/solver/engine.ts).
 * Pure optimizer — no Univer, no DOM. Every problem here has a known
 * answer, checked against the answer itself or an independent grid search.
 * The risk-adjusted return test uses a ratio objective, not any
 * app-visible content: the word for that ratio never appears in the app.
 */
import { describe, expect, it } from 'vitest';
import { CONFIG } from '../../src/config';
import { createSolver, numericalGradient } from '../../src/solver/engine';
import type { SolverEvaluation } from '../../src/solver/engine';

/** Drive a solver to completion (safety cap guards against a hung engine). */
async function runToCompletion(solver: Awaited<ReturnType<typeof createSolver>>): Promise<void> {
    for (let i = 0; i < 50000; i++) {
        if (await solver.step()) {
            return;
        }
    }
    throw new Error('Solver did not finish within 50000 steps.');
}

const NO_BOUNDS: (number | null)[] = [null, null];

describe('createSolver', () => {
    it('minimizes Rosenbrock to (1, 1)', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]: number[]): SolverEvaluation => ({
                objective: (1 - x) ** 2 + 100 * (y - x * x) ** 2,
                violations: [],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestObjective ?? Number.NaN).toBeLessThan(1e-6);
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(1, 3);
        expect(state.bestX[1] ?? Number.NaN).toBeCloseTo(1, 3);
    });

    it('minimizes a quadratic to (3, -2)', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]: number[]): SolverEvaluation => ({
                objective: (x - 3) ** 2 + (y + 2) ** 2,
                violations: [],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(3, 3);
        expect(state.bestX[1] ?? Number.NaN).toBeCloseTo(-2, 3);
    });

    it('solves a constrained problem: min x^2+y^2 s.t. x+y>=1 is (0.5, 0.5)', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]: number[]): SolverEvaluation => ({
                objective: x * x + y * y,
                violations: [Math.max(0, 1 - (x + y))],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestViolation).toBeLessThanOrEqual(1e-6);
        // The objective is flat near the optimum (quadratic), so the
        // coordinates land within ~1e-3 while the objective is exact.
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(0.5, 2);
        expect(state.bestX[1] ?? Number.NaN).toBeCloseTo(0.5, 2);
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(0.5, 3);
    });

    it('respects bounds: min (x+1)^2 with x>=0 stops at the boundary 0', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [2],
            lowerBounds: [0],
            upperBounds: [null],
            evaluate: ([x = 0]: number[]): SolverEvaluation => ({
                objective: (x + 1) ** 2,
                violations: [],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(0, 3);
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(1, 3);
    });

    it('clamps a start outside the bounds into the box', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [-5],
            lowerBounds: [0],
            upperBounds: [null],
            evaluate: ([x = 0]: number[]): SolverEvaluation => ({
                objective: (x - 1) ** 2,
                violations: [],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(1, 3);
    });

    it('solves a single-variable problem', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]: number[]): SolverEvaluation => ({
                objective: (x - 4) ** 2,
                violations: [],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(4, 3);
    });

    it('reports infeasible when the constraints cannot all hold', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]: number[]): SolverEvaluation => ({
                objective: x,
                violations: [Math.max(0, 1 - x), Math.max(0, x - 0)],
            }),
        });
        await runToCompletion(solver);
        expect(solver.getState().status).toBe('infeasible');
    });

    it('reports max-iterations when the budget runs out', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]: number[]): SolverEvaluation => ({
                objective: (1 - x) ** 2 + 100 * (y - x * x) ** 2,
                violations: [],
            }),
            maxIterations: 5,
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('max-iterations');
        expect(state.iterations).toBeLessThanOrEqual(5);
    });

    it('reports unbounded when the objective runs away', async () => {
        const solver = await createSolver({
            goal: 'max',
            initial: [0],
            lowerBounds: [0],
            upperBounds: [null],
            evaluate: ([x = 0]: number[]): SolverEvaluation => ({
                objective: x,
                violations: [],
            }),
        });
        await runToCompletion(solver);
        expect(solver.getState().status).toBe('unbounded');
    });

    it('survives non-finite objective values without crashing', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [1],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]: number[]): SolverEvaluation => ({
                // Unevaluable left of zero; a clean minimum at x = 2.
                objective: x < 0 ? null : (x - 2) ** 2,
                violations: [],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(2, 3);
    });

    it('cancels mid-run and reports cancelled', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]: number[]): SolverEvaluation => ({
                objective: (1 - x) ** 2 + 100 * (y - x * x) ** 2,
                violations: [],
            }),
        });
        expect(solver.getState().status).toBe('running');
        expect(await solver.step()).toBe(false);
        solver.cancel();
        expect(await solver.step()).toBe(true);
        expect(solver.getState().status).toBe('cancelled');
    });

    it('maximizes a two-asset risk-adjusted return ratio, matching a grid search', async () => {
        const returns = [0.1, 0.06];
        const volatilities = [0.15, 0.1];
        const riskFree = 0.02;
        const ratio = (w: number): number => {
            const ret = w * (returns[0] ?? 0) + (1 - w) * (returns[1] ?? 0);
            const risk = Math.sqrt(
                (w * (volatilities[0] ?? 0)) ** 2 + ((1 - w) * (volatilities[1] ?? 0)) ** 2,
            );
            return (ret - riskFree) / risk;
        };
        // Independent oracle: a fine grid over w in [0, 1].
        let gridBestW = 0;
        let gridBestRatio = Number.NEGATIVE_INFINITY;
        for (let i = 0; i <= 2000; i++) {
            const w = i / 2000;
            const value = ratio(w);
            if (value > gridBestRatio) {
                gridBestRatio = value;
                gridBestW = w;
            }
        }
        const solver = await createSolver({
            goal: 'max',
            initial: [0.5],
            lowerBounds: [0],
            upperBounds: [1],
            evaluate: ([w = 0]: number[]): SolverEvaluation => ({
                objective: ratio(w),
                violations: [],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(gridBestRatio, 3);
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(gridBestW, 2);
    });

    it('maximizes a 19-variable ratio with a sum constraint and a per-variable cap', async () => {
        // Nineteen identical assets: the optimum splits evenly (1/19 each),
        // sum 1, each under the 0.2 cap. Same shape as the real problem:
        // the optimum sits on the sum boundary, where the simplex alone
        // stalls and the transfer polish has to finish the job.
        const n = 19;
        const ratio = (w: number[]): number => {
            const sum = w.reduce((a, b) => a + b, 0);
            const squares = w.reduce((a, b) => a + b * b, 0);
            return (0.08 * sum - 0.02) / (0.2 * Math.sqrt(squares));
        };
        const solver = await createSolver({
            goal: 'max',
            initial: Array.from({ length: n }, () => 0.05),
            lowerBounds: Array.from({ length: n }, () => 0),
            upperBounds: Array.from({ length: n }, () => null),
            evaluate: (w: number[]): SolverEvaluation => ({
                objective: ratio(w),
                violations: [
                    Math.max(0, w.reduce((a, b) => a + b, 0) - 1),
                    ...w.map((v) => Math.max(0, v - 0.2)),
                ],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(0.3 * Math.sqrt(19), 3);
        for (const weight of state.bestX) {
            expect(weight).toBeCloseTo(1 / 19, 2);
        }
    });

    it('maximizes a ratio with a sum constraint and a per-variable cap', async () => {
        // Three identical assets: the optimum splits evenly (1/3 each),
        // sum 1, each under the 0.5 cap. Same shape as the real problem.
        const ratio = (w: number[]): number => {
            const sum = w[0] + w[1] + w[2];
            const squares = w[0] ** 2 + w[1] ** 2 + w[2] ** 2;
            return (0.08 * sum - 0.02) / (0.2 * Math.sqrt(squares));
        };
        const solver = await createSolver({
            goal: 'max',
            initial: [0.1, 0.1, 0.1],
            lowerBounds: [0, 0, 0],
            upperBounds: [null, null, null],
            evaluate: (w: number[]): SolverEvaluation => ({
                objective: ratio(w),
                violations: [
                    Math.max(0, (w[0] ?? 0) + (w[1] ?? 0) + (w[2] ?? 0) - 1),
                    Math.max(0, (w[0] ?? 0) - 0.5),
                    Math.max(0, (w[1] ?? 0) - 0.5),
                    Math.max(0, (w[2] ?? 0) - 0.5),
                ],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestViolation).toBeLessThanOrEqual(1e-6);
        for (const weight of state.bestX) {
            expect(weight).toBeCloseTo(1 / 3, 2);
        }
    });

    it('maximizes an asymmetric three-asset ratio with a projector, matching a grid search', async () => {
        // Regression for the projector gradient bias: three assets
        // with different returns, volatilities and correlations, so
        // the optimum is asymmetric (0.356, 0.274, 0.370 — the
        // tangency portfolio) and sits on the sum boundary. The
        // symmetric problems mask the bias — at their optima the
        // projected-gradient mapping vanishes by symmetry — but here
        // a biased gradient stalls short of the optimum (the pre-fix
        // engine stopped at 3.6593 on the real file's asymmetric
        // optimum instead of 3.6605). The oracle is a fine grid over
        // the 2-simplex.
        const mu = [0.12, 0.08, 0.05];
        const sigma = [0.2, 0.15, 0.1];
        const rho = [
            [1, 0.3, 0.1],
            [0.3, 1, 0.2],
            [0.1, 0.2, 1],
        ];
        const riskFree = 0.02;
        const ratio = (w: number[]): number => {
            const ret =
                (w[0] ?? 0) * (mu[0] ?? 0) +
                (w[1] ?? 0) * (mu[1] ?? 0) +
                (w[2] ?? 0) * (mu[2] ?? 0);
            let variance = 0;
            for (let i = 0; i < 3; i++) {
                for (let j = 0; j < 3; j++) {
                    variance +=
                        (w[i] ?? 0) *
                        (w[j] ?? 0) *
                        (sigma[i] ?? 0) *
                        (sigma[j] ?? 0) *
                        (rho[i]?.[j] ?? 0);
                }
            }
            return (ret - riskFree) / Math.sqrt(variance);
        };
        // Independent oracle: a fine grid over the 2-simplex
        // (w0, w1, w2 = 1 - w0 - w1).
        let gridBestW: number[] = [0, 0, 1];
        let gridBestRatio = Number.NEGATIVE_INFINITY;
        const step = 0.002;
        for (let i = 0; i <= 1 / step; i++) {
            for (let j = 0; j <= 1 / step - i; j++) {
                const w = [i * step, j * step, 1 - i * step - j * step];
                const value = ratio(w);
                if (value > gridBestRatio) {
                    gridBestRatio = value;
                    gridBestW = w;
                }
            }
        }
        const project = (point: number[]): number[] => {
            const capped = point.map((value) => Math.min(0.6, Math.max(0, value)));
            const sum = capped.reduce((a, b) => a + b, 0);
            if (sum <= 1) {
                return capped;
            }
            const factor = 1 / sum;
            return capped.map((value) => value * factor);
        };
        const solver = await createSolver({
            goal: 'max',
            initial: [0.3, 0.3, 0.3],
            lowerBounds: [0, 0, 0],
            upperBounds: [null, null, null],
            evaluate: (w: number[]): SolverEvaluation => ({
                objective: ratio(w),
                violations: [
                    Math.max(0, (w[0] ?? 0) + (w[1] ?? 0) + (w[2] ?? 0) - 1),
                    Math.max(0, (w[0] ?? 0) - 0.6),
                    Math.max(0, (w[1] ?? 0) - 0.6),
                    Math.max(0, (w[2] ?? 0) - 0.6),
                ],
            }),
            project,
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(gridBestRatio, 3);
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(gridBestW[0] ?? 0, 2);
        expect(state.bestX[1] ?? Number.NaN).toBeCloseTo(gridBestW[1] ?? 0, 2);
        expect(state.bestX[2] ?? Number.NaN).toBeCloseTo(gridBestW[2] ?? 0, 2);
        expect(state.bestX.reduce((a, b) => a + b, 0)).toBeCloseTo(1, 3);
    });

    it('stops a flat problem early via the stagnation limit, keeping the answer', async () => {
        // 19-variable shallow quadratic: the total improvement
        // available (19e-8) is below the convergence tolerance, so no
        // improvement is ever "meaningful" and the gradient is already
        // below the stationarity threshold at the start — the gradient
        // engine converges there in a couple of iterations, with or
        // without the stagnation limit. The regression this guards is
        // the old Nelder-Mead behaviour: a flat 19-variable portfolio
        // problem found its best at step 60 and then ground 9940
        // iterations without improving it; the stop ended that run at
        // ~5060 iterations with the identical answer. The assertions
        // that survive the engine change: both runs report optimal
        // with the same (near-zero) answer, and the limited run ends
        // early — the gradient engine converges directly, so the
        // unlimited run is fast too (it used to grind past 1000
        // iterations).
        const n = 19;
        const objective = (x: number[]): number =>
            1e-8 * x.reduce((a, v) => a + (v - 1) ** 2, 0);
        const run = async (stagnationLimit: number) => {
            const solver = await createSolver({
                goal: 'min',
                initial: Array.from({ length: n }, () => 0),
                lowerBounds: Array.from({ length: n }, () => null),
                upperBounds: Array.from({ length: n }, () => null),
                evaluate: (x: number[]): SolverEvaluation => ({
                    objective: objective(x),
                    violations: [],
                }),
                stagnationLimit,
            });
            await runToCompletion(solver);
            return solver.getState();
        };
        const limited = await run(100);
        expect(limited.status).toBe('optimal');
        expect(limited.iterations).toBeLessThanOrEqual(150);
        expect(limited.bestObjective ?? Number.NaN).toBeLessThan(1e-6);
        const full = await run(100000);
        expect(full.status).toBe('optimal');
        expect(full.iterations).toBeLessThanOrEqual(150);
        expect(limited.bestObjective ?? Number.NaN).toBeCloseTo(
            full.bestObjective ?? Number.NaN,
            6,
        );
    });

    it('never evaluates an infeasible point when a projector is supplied', async () => {
        // Maximize -(x-0.7)^2-(y-0.7)^2 subject to x+y<=1, x,y>=0.
        // The unconstrained optimum (0.7, 0.7) sums to 1.4, so the
        // simplex's expansions would probe totals over 1 — the live
        // report was a total of 112.14% mid-solve. With the projector
        // every evaluated point is feasible, and the answer is still
        // the boundary optimum (0.5, 0.5), objective -0.08.
        const seen: number[][] = [];
        const project = (point: number[]): number[] => {
            const clamped = point.map((value) => Math.max(0, value));
            const sum = (clamped[0] ?? 0) + (clamped[1] ?? 0);
            if (sum <= 1) {
                return clamped;
            }
            const factor = 1 / sum;
            return clamped.map((value) => value * factor);
        };
        const solver = await createSolver({
            goal: 'max',
            initial: [0.4, 0.4],
            lowerBounds: [0, 0],
            upperBounds: [null, null],
            evaluate: ([x = 0, y = 0]: number[]): SolverEvaluation => {
                seen.push([x, y]);
                return {
                    objective: -((x - 0.7) ** 2 + (y - 0.7) ** 2),
                    violations: [Math.max(0, x + y - 1)],
                };
            },
            project,
        });
        await runToCompletion(solver);
        expect(seen.length).toBeGreaterThan(0);
        for (const [x = 0, y = 0] of seen) {
            expect(x).toBeGreaterThanOrEqual(0);
            expect(y).toBeGreaterThanOrEqual(0);
            expect(x + y).toBeLessThanOrEqual(1 + 1e-9);
        }
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(-0.08, 3);
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(0.5, 2);
        expect(state.bestX[1] ?? Number.NaN).toBeCloseTo(0.5, 2);
    });

    it('reports optimal (not max-iterations) for a projected 19-variable ratio', async () => {
        // Same 19-variable ratio as above, but with the projector
        // applied: every trial is clamped to >= 0, capped at 0.2 and
        // scaled so the sum never exceeds 1 — the live Problem 2
        // shape. The gradient engine reaches the boundary optimum in
        // a single iteration (the first line search jumps there) and
        // finishes in 3 iterations / 118 evaluations; the old
        // Nelder-Mead run used the full iteration budget before the
        // cap-time polish, which is why this test used to need longer
        // than the default timeout.
        const n = 19;
        const seen: number[][] = [];
        const ratio = (w: number[]): number => {
            const sum = w.reduce((a, b) => a + b, 0);
            const squares = w.reduce((a, b) => a + b * b, 0);
            return (0.08 * sum - 0.02) / (0.2 * Math.sqrt(squares));
        };
        const project = (point: number[]): number[] => {
            const capped = point.map((value) => Math.min(0.2, Math.max(0, value)));
            const sum = capped.reduce((a, b) => a + b, 0);
            if (sum <= 1) {
                return capped;
            }
            const factor = 1 / sum;
            return capped.map((value) => value * factor);
        };
        const solver = await createSolver({
            goal: 'max',
            initial: Array.from({ length: n }, () => 0.05),
            lowerBounds: Array.from({ length: n }, () => 0),
            upperBounds: Array.from({ length: n }, () => null),
            evaluate: (w: number[]): SolverEvaluation => {
                seen.push([...w]);
                return {
                    objective: ratio(w),
                    violations: [
                        Math.max(0, w.reduce((a, b) => a + b, 0) - 1),
                        ...w.map((v) => Math.max(0, v - 0.2)),
                    ],
                };
            },
            project,
        });
        await runToCompletion(solver);
        expect(seen.length).toBeGreaterThan(0);
        for (const w of seen) {
            expect(w.reduce((a, b) => a + b, 0)).toBeLessThanOrEqual(1 + 1e-9);
            for (const value of w) {
                expect(value).toBeGreaterThanOrEqual(0);
                expect(value).toBeLessThanOrEqual(0.2 + 1e-9);
            }
        }
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(0.3 * Math.sqrt(19), 3);
        for (const weight of state.bestX) {
            expect(weight).toBeCloseTo(1 / 19, 2);
        }
    }, 60000);

    it('matches an analytic gradient (central differences)', async () => {
        // f(x, y) = (x - 1)^2 + 3(y + 2)^2: analytic gradient
        // (2(x - 1), 6(y + 2)). The finite-difference gradient must
        // agree to ~1e-5 at an ordinary point, and the one-sided
        // fallback must stay small where the function is unevaluable
        // on one side (f(x) = x^2 for x >= 0, null below: the true
        // derivative at 0 is 0, the one-sided difference gives h).
        const fn = ([x = 0, y = 0]: number[]): number | null =>
            (x - 1) ** 2 + 3 * (y + 2) ** 2;
        const gradient = numericalGradient(fn, [0.5, 1], fn([0.5, 1]), CONFIG.SOLVER_GRAD_STEP);
        expect(gradient[0] ?? Number.NaN).toBeCloseTo(-1, 5);
        expect(gradient[1] ?? Number.NaN).toBeCloseTo(18, 5);
        const oneSided = numericalGradient(
            ([x = 0]: number[]): number | null => (x < 0 ? null : x * x),
            [0],
            0,
            CONFIG.SOLVER_GRAD_STEP,
        );
        expect(Math.abs(oneSided[0] ?? Number.NaN)).toBeLessThan(1e-3);
    });

    it('reaches the 19-variable ratio optimum in a handful of gradient iterations', async () => {
        // Headline regression: Nelder-Mead took 10,000 iterations /
        // 18,625 evaluations for this problem (reaching the optimum's
        // neighbourhood at iteration 147 from the 0.05 start and 3195
        // from the 0.8764/19 start). The gradient engine reaches it in
        // 1 iteration and finishes in 3, with 118 evaluations. The
        // bounds below have wide headroom over the measured 3/118.
        const n = 19;
        const ratio = (w: number[]): number => {
            const sum = w.reduce((a, b) => a + b, 0);
            const squares = w.reduce((a, b) => a + b * b, 0);
            return (0.08 * sum - 0.02) / (0.2 * Math.sqrt(squares));
        };
        const project = (point: number[]): number[] => {
            const capped = point.map((value) => Math.min(0.2, Math.max(0, value)));
            const sum = capped.reduce((a, b) => a + b, 0);
            if (sum <= 1) {
                return capped;
            }
            const factor = 1 / sum;
            return capped.map((value) => value * factor);
        };
        for (const start of [0.05, 0.8764 / 19]) {
            const solver = await createSolver({
                goal: 'max',
                initial: Array.from({ length: n }, () => start),
                lowerBounds: Array.from({ length: n }, () => 0),
                upperBounds: Array.from({ length: n }, () => null),
                evaluate: (w: number[]): SolverEvaluation => ({
                    objective: ratio(w),
                    violations: [
                        Math.max(0, w.reduce((a, b) => a + b, 0) - 1),
                        ...w.map((v) => Math.max(0, v - 0.2)),
                    ],
                }),
                project,
            });
            await runToCompletion(solver);
            const state = solver.getState();
            expect(state.status).toBe('optimal');
            expect(state.iterations).toBeLessThanOrEqual(20);
            expect(state.evaluations).toBeLessThanOrEqual(500);
            expect(state.bestObjective ?? Number.NaN).toBeCloseTo(0.3 * Math.sqrt(19), 3);
            for (const weight of state.bestX) {
                expect(weight).toBeCloseTo(1 / 19, 2);
            }
        }
    });

    it('Nelder-Mead fallback still solves the 19-variable ratio', async () => {
        // The fallback path (method 'nelder-mead') keeps the old
        // engine available: same problem, same answer, slower.
        const n = 19;
        const ratio = (w: number[]): number => {
            const sum = w.reduce((a, b) => a + b, 0);
            const squares = w.reduce((a, b) => a + b * b, 0);
            return (0.08 * sum - 0.02) / (0.2 * Math.sqrt(squares));
        };
        const solver = await createSolver({
            goal: 'max',
            initial: Array.from({ length: n }, () => 0.05),
            lowerBounds: Array.from({ length: n }, () => 0),
            upperBounds: Array.from({ length: n }, () => null),
            evaluate: (w: number[]): SolverEvaluation => ({
                objective: ratio(w),
                violations: [
                    Math.max(0, w.reduce((a, b) => a + b, 0) - 1),
                    ...w.map((v) => Math.max(0, v - 0.2)),
                ],
            }),
            method: 'nelder-mead',
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(0.3 * Math.sqrt(19), 3);
        for (const weight of state.bestX) {
            expect(weight).toBeCloseTo(1 / 19, 2);
        }
    }, 60000);

    it('evaluates infeasible points without a projector (negative control)', async () => {
        // The same problem, no projector: the simplex must probe
        // totals over 1 on its way to the boundary optimum. This is
        // the control proving the test above would catch the old
        // behaviour — it is not a failure of the penalty method,
        // which still finds the answer.
        const seen: number[][] = [];
        const solver = await createSolver({
            goal: 'max',
            initial: [0.4, 0.4],
            lowerBounds: [0, 0],
            upperBounds: [null, null],
            evaluate: ([x = 0, y = 0]: number[]): SolverEvaluation => {
                seen.push([x, y]);
                return {
                    objective: -((x - 0.7) ** 2 + (y - 0.7) ** 2),
                    violations: [Math.max(0, x + y - 1)],
                };
            },
        });
        await runToCompletion(solver);
        expect(seen.some(([x = 0, y = 0]) => x + y > 1)).toBe(true);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(-0.08, 3);
    });

    it('reports infeasible (not max-iterations) when no feasible point exists', async () => {
        // Maximize x subject to x <= -1 with x >= 0: no point satisfies
        // both. The iteration cap is the one path that could report
        // max-iterations with no feasible point saved — and the caller
        // writes the saved best back on max-iterations, so that would
        // put an infeasible "solution" in the sheet. The saved best
        // must only ever hold a feasible allocation, so the run is
        // infeasible instead and the caller restores the originals.
        // maxIterations 1 forces the cap path deterministically: the
        // first step cannot converge the simplex, so the second step
        // hits the cap.
        const solver = await createSolver({
            goal: 'max',
            initial: [0],
            lowerBounds: [0],
            upperBounds: [null],
            evaluate: ([x = 0]: number[]): SolverEvaluation => ({
                objective: x,
                violations: [Math.max(0, x + 1)],
            }),
            maxIterations: 1,
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('infeasible');
        expect(state.bestViolation).toBeGreaterThan(1e-6);
    });
});

/**
 * Gap coverage for the engine internals (audit follow-up).
 *
 * The engine only exports createSolver and numericalGradient, so the
 * internals (penalized, gradientAt, lineSearch, polish, ...) are
 * probed black-box: through exact evaluation/iteration counts,
 * recorded trial points, and forced paths (maxIterations,
 * stagnationLimit, tolerance, async/cancelling evaluates). Where a
 * count is asserted exactly it is a deliberate regression pin for
 * that path — the numbers were measured from the current engine,
 * not derived by hand. Gaps that cannot be isolated black-box are
 * noted in the test comments rather than asserted weakly.
 */

/** Drive a solver exactly n steps, returning the state after each step. */
async function driveSteps(
    solver: Awaited<ReturnType<typeof createSolver>>,
    n: number,
): Promise<ReturnType<Awaited<ReturnType<typeof createSolver>>['getState']>[]> {
    const states: ReturnType<typeof solver.getState>[] = [];
    for (let i = 0; i < n; i++) {
        await solver.step();
        states.push(solver.getState());
    }
    return states;
}

/** (x - 3)^2 + (y + 2)^2, no constraints. */
const QUAD_2D = (x: number[]): SolverEvaluation => ({
    objective: (x[0]! - 3) ** 2 + (x[1]! + 2) ** 2,
    violations: [],
});

/** Two identical assets: optimum splits evenly, sum 1. */
const ratio2 = (w: number[]): number => {
    const sum = w[0]! + w[1]!;
    const squares = Math.sqrt(w[0]! ** 2 + w[1]! ** 2);
    return (0.08 * sum - 0.02) / (0.2 * squares);
};
const RATIO_2D_EVAL = (w: number[]): SolverEvaluation => ({
    objective: ratio2(w),
    violations: [
        Math.max(0, w[0]! + w[1]! - 1),
        Math.max(0, w[0]! - 0.6),
        Math.max(0, w[1]! - 0.6),
    ],
});

describe('createSolver validation', () => {
    it('rejects an empty initial point', async () => {
        await expect(
            createSolver({
                goal: 'min',
                initial: [],
                lowerBounds: [],
                upperBounds: [],
                evaluate: () => ({ objective: 0, violations: [] }),
            }),
        ).rejects.toThrow('Solver needs at least one changing cell.');
    });

    it('rejects bounds whose length does not match the initial point', async () => {
        await expect(
            createSolver({
                goal: 'min',
                initial: [0, 0],
                lowerBounds: [null],
                upperBounds: [null, null],
                evaluate: () => ({ objective: 0, violations: [] }),
            }),
        ).rejects.toThrow('Solver bounds must match the number of changing cells.');
        await expect(
            createSolver({
                goal: 'min',
                initial: [0, 0],
                lowerBounds: [null, null],
                upperBounds: [null],
                evaluate: () => ({ objective: 0, violations: [] }),
            }),
        ).rejects.toThrow('Solver bounds must match the number of changing cells.');
    });

    it('rejects a lower bound above the upper bound, but allows them equal', async () => {
        await expect(
            createSolver({
                goal: 'min',
                initial: [1],
                lowerBounds: [2],
                upperBounds: [1],
                evaluate: ([x = 0]) => ({ objective: (x - 2) ** 2, violations: [] }),
            }),
        ).rejects.toThrow('Solver lower bound is above the upper bound.');
        // Equal bounds pin the variable: the optimum of (x - 2)^2
        // over x == 1 is x = 1, objective 1.
        const solver = await createSolver({
            goal: 'min',
            initial: [1],
            lowerBounds: [1],
            upperBounds: [1],
            evaluate: ([x = 0]) => ({ objective: (x - 2) ** 2, violations: [] }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestX[0]).toBe(1);
        expect(state.bestObjective).toBe(1);
        expect(state.iterations).toBe(5);
        expect(state.evaluations).toBe(15);
    });

    it('a looser tolerance converges earlier (and less accurately)', async () => {
        const run = async (tolerance: number) => {
            const solver = await createSolver({
                goal: 'min',
                initial: [0, 0],
                lowerBounds: NO_BOUNDS,
                upperBounds: NO_BOUNDS,
                evaluate: ([x = 0, y = 0]: number[]): SolverEvaluation => ({
                    objective: (1 - x) ** 2 + 100 * (y - x * x) ** 2,
                    violations: [],
                }),
                tolerance,
            });
            await runToCompletion(solver);
            return solver.getState();
        };
        // Tolerance scales both the stationarity test and the
        // microscopic-step test, so a loose tolerance stops the
        // Rosenbrock run far from (1, 1) while a tight one lands on it.
        const loose = await run(0.1);
        expect(loose.status).toBe('optimal');
        expect(loose.iterations).toBe(10);
        expect(loose.evaluations).toBe(104);
        expect(loose.bestObjective ?? Number.NaN).toBeCloseTo(0.2325, 3);
        const tight = await run(1e-9);
        expect(tight.status).toBe('optimal');
        expect(tight.iterations).toBe(30);
        expect(tight.evaluations).toBe(198);
        expect(tight.bestObjective ?? Number.NaN).toBeLessThan(1e-12);
    });

    it('an async evaluate runs strictly one at a time, in order', async () => {
        let inFlight = 0;
        let maxInFlight = 0;
        let nextId = 0;
        const order: number[] = [];
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: async ([x = 0, y = 0]: number[]): Promise<SolverEvaluation> => {
                const id = nextId;
                nextId += 1;
                inFlight += 1;
                maxInFlight = Math.max(maxInFlight, inFlight);
                order.push(id);
                // Yield so a second concurrent evaluation would overlap.
                await new Promise((resolve) => setTimeout(resolve, 0));
                inFlight -= 1;
                return {
                    objective: (1 - x) ** 2 + 100 * (y - x * x) ** 2,
                    violations: [],
                };
            },
        });
        await runToCompletion(solver);
        expect(maxInFlight).toBe(1);
        expect(order.every((id, i) => id === i)).toBe(true);
        expect(solver.getState().status).toBe('optimal');
    });

    it('a throwing evaluate rejects at creation (sync and async)', async () => {
        // The engine has no try/catch around evaluate: the rejection
        // propagates out of createSolver (the initial evaluation)
        // instead of being swallowed into a penalty.
        await expect(
            createSolver({
                goal: 'min',
                initial: [0],
                lowerBounds: [null],
                upperBounds: [null],
                evaluate: (): SolverEvaluation => {
                    throw new Error('boom');
                },
            }),
        ).rejects.toThrow('boom');
        await expect(
            createSolver({
                goal: 'min',
                initial: [0],
                lowerBounds: [null],
                upperBounds: [null],
                evaluate: async (): Promise<SolverEvaluation> => {
                    throw new Error('async boom');
                },
            }),
        ).rejects.toThrow('async boom');
    });

    it('a throwing evaluate mid-run rejects from step() and leaves the run live', async () => {
        let calls = 0;
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]: number[]): SolverEvaluation => {
                calls += 1;
                if (calls > 3) {
                    throw new Error('mid boom');
                }
                return {
                    objective: (1 - x) ** 2 + 100 * (y - x * x) ** 2,
                    violations: [],
                };
            },
        });
        await expect(solver.step()).rejects.toThrow('mid boom');
        // No try/catch also means no finish(): the run is still
        // 'running' with the state it had before the throw.
        const state = solver.getState();
        expect(state.status).toBe('running');
        expect(state.iterations).toBe(1);
        expect(state.evaluations).toBe(4);
    });
});

describe('penalized', () => {
    it('treats exactly ±SOLVER_UNBOUNDED_VALUE as unbounded', async () => {
        const max = await createSolver({
            goal: 'max',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: () => ({
                objective: CONFIG.SOLVER_UNBOUNDED_VALUE,
                violations: [],
            }),
        });
        await runToCompletion(max);
        expect(max.getState().status).toBe('unbounded');
        const min = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: () => ({
                objective: -CONFIG.SOLVER_UNBOUNDED_VALUE,
                violations: [],
            }),
        });
        await runToCompletion(min);
        expect(min.getState().status).toBe('unbounded');
    });

    it('does not treat just below ±SOLVER_UNBOUNDED_VALUE as unbounded', async () => {
        const max = await createSolver({
            goal: 'max',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: () => ({
                objective: CONFIG.SOLVER_UNBOUNDED_VALUE - 1,
                violations: [],
            }),
        });
        await runToCompletion(max);
        const maxState = max.getState();
        expect(maxState.status).toBe('optimal');
        expect(maxState.bestObjective).toBe(CONFIG.SOLVER_UNBOUNDED_VALUE - 1);
        expect(maxState.iterations).toBe(5);
        expect(maxState.evaluations).toBe(15);
        const min = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: () => ({
                objective: -CONFIG.SOLVER_UNBOUNDED_VALUE + 1,
                violations: [],
            }),
        });
        await runToCompletion(min);
        const minState = min.getState();
        expect(minState.status).toBe('optimal');
        expect(minState.bestObjective).toBe(-CONFIG.SOLVER_UNBOUNDED_VALUE + 1);
    });

    it('turns NaN/Infinity objectives into the non-finite penalty', async () => {
        // Every evaluation is unevaluable, so no candidate is ever
        // recorded: the run ends infeasible with the "could not be
        // evaluated" message. The 1-variable counts pin the outer
        // rounds (8 rounds x (restart + 1 singular probe) + initial).
        for (const bad of [Number.NaN, Number.POSITIVE_INFINITY]) {
            const solver = await createSolver({
                goal: 'min',
                initial: [1],
                lowerBounds: [null],
                upperBounds: [null],
                evaluate: () => ({ objective: bad, violations: [] }),
            });
            await runToCompletion(solver);
            const state = solver.getState();
            expect(state.status).toBe('infeasible');
            expect(state.bestObjective).toBeNull();
            expect(state.bestViolation).toBe(Number.POSITIVE_INFINITY);
            expect(state.bestX).toEqual([1]);
            expect(state.message).toBe(
                'The objective could not be evaluated at any tried point.',
            );
            expect(state.iterations).toBe(0);
            expect(state.evaluations).toBe(16);
        }
    });

    it('clamps a negative violation to 0 (feasible)', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]) => ({
                objective: (x - 3) ** 2,
                violations: [-5],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestViolation).toBe(0);
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(3, 3);
    });

    it('turns a non-finite violation into SOLVER_MAX_VIOLATION', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]) => ({
                objective: (x - 3) ** 2,
                violations: [Number.POSITIVE_INFINITY],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('infeasible');
        expect(state.bestViolation).toBe(CONFIG.SOLVER_MAX_VIOLATION);
        // The penalty is ~rho * 1e12, so the residual tolerance
        // (which scales with |penalized value|) swallows the
        // gradient and the search converges almost at once.
        expect(state.iterations).toBeLessThanOrEqual(5);
    });

    it('bestInfeasible prefers a smaller violation over a better objective', async () => {
        // No point is ever feasible (violation is always >= 0.1).
        // The best objective sits at x = 0 (objective 0, violation
        // 5.1); the smallest violation sits at x = 5 (violation
        // 0.1, objective 25). The saved best must be the latter.
        const solver = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]) => ({
                objective: x * x,
                violations: [Math.max(0, 5 - x) + 0.1],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('infeasible');
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(5, 1);
        expect(state.bestViolation).toBeCloseTo(0.1, 6);
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(25, 1);
        expect(state.iterations).toBe(48);
        expect(state.evaluations).toBe(293);
    });

    it('bestInfeasible breaks an equal-violation tie on the objective', async () => {
        // Every point violates by exactly 1, so the least-violating
        // point is the one with the best objective: x = 3. The
        // restart point for the outer rounds is that best
        // infeasible point, which is why the search stays at 3.
        const solver = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]) => ({
                objective: (x - 3) ** 2,
                violations: [1],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('infeasible');
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(3, 6);
        expect(state.bestObjective ?? Number.NaN).toBeLessThan(1e-20);
        expect(state.bestViolation).toBe(1);
        expect(state.iterations).toBe(28);
        expect(state.evaluations).toBe(84);
    });

    it('reports the all-unevaluable run (bestObjective null, bestViolation Infinity)', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [1, 2],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: () => ({ objective: null, violations: [] }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('infeasible');
        expect(state.bestObjective).toBeNull();
        expect(state.bestViolation).toBe(Number.POSITIVE_INFINITY);
        // The initial point is the fallback bestX (never evaluated
        // successfully, so nothing better exists to report).
        expect(state.bestX).toEqual([1, 2]);
        expect(state.message).toBe(
            'The objective could not be evaluated at any tried point.',
        );
        // No gradient iteration ever ran: every step went
        // singular -> outer round (8 rounds x (restart + 2 probes)
        // + the initial evaluation = 24).
        expect(state.iterations).toBe(0);
        expect(state.evaluations).toBe(24);
    });

    it('pins exact evaluation/iteration counts on small quadratics', async () => {
        // One-variable (x - 4)^2 from 0: the initial evaluation,
        // then one gradient (2 probes) plus one line-search trial
        // per iteration — the deferred curvature update costs one
        // gradient per iteration, not two — and a final
        // gradient-only step that converges.
        let evals = 0;
        const one = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]) => {
                evals += 1;
                return { objective: (x - 4) ** 2, violations: [] };
            },
        });
        expect(one.getState().evaluations).toBe(1);
        expect(one.getState().bestObjective).toBe(16);
        const steps = await driveSteps(one, 6);
        expect(steps.map((s) => `${s.iterations}/${s.evaluations}`)).toEqual([
            '1/6',
            '2/9',
            '3/12',
            '4/15',
            '5/18',
            '6/20',
        ]);
        expect(evals).toBe(20);
        expect(one.getState().status).toBe('optimal');
        expect(one.getState().bestX[0] ?? Number.NaN).toBeCloseTo(4, 6);
        // Two variables: 6 iterations, 32 evaluations.
        const two = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: QUAD_2D,
        });
        await runToCompletion(two);
        expect(two.getState().iterations).toBe(6);
        expect(two.getState().evaluations).toBe(32);
        expect(two.getState().bestX[0] ?? Number.NaN).toBeCloseTo(3, 6);
        expect(two.getState().bestX[1] ?? Number.NaN).toBeCloseTo(-2, 6);
    });
});

describe('finish and getState', () => {
    it('step() and cancel() after finish are no-ops', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]: number[]): SolverEvaluation => ({
                objective: (1 - x) ** 2 + 100 * (y - x * x) ** 2,
                violations: [],
            }),
        });
        await runToCompletion(solver);
        const finished = solver.getState();
        expect(finished.status).toBe('optimal');
        expect(await solver.step()).toBe(true);
        solver.cancel();
        expect(await solver.step()).toBe(true);
        expect(solver.getState()).toEqual(finished);
    });

    it('cancels before any step, twice, and reports cancelled', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: QUAD_2D,
        });
        solver.cancel();
        solver.cancel();
        expect(await solver.step()).toBe(true);
        const state = solver.getState();
        expect(state.status).toBe('cancelled');
        expect(state.message).toBe('Solver cancelled.');
        // Only the initial evaluation ran; the cancelled step added none.
        expect(state.iterations).toBe(0);
        expect(state.evaluations).toBe(1);
        expect(await solver.step()).toBe(true);
        expect(solver.getState().evaluations).toBe(1);
    });

    it('reports max-iterations (not optimal) for a capped GRG run', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]: number[]): SolverEvaluation => ({
                objective: (1 - x) ** 2 + 100 * (y - x * x) ** 2,
                violations: [],
            }),
            maxIterations: 5,
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('max-iterations');
        expect(state.message).toBe(
            'Solver stopped at the iteration limit — the result may not be optimal.',
        );
        expect(state.iterations).toBe(5);
        expect(state.evaluations).toBe(65);
    });

    it('maxIterations 0 and negative behave the same (polish from the start)', async () => {
        // iterations (0) is already >= the cap, so the first step
        // starts the forced polish from the initial best; the GRG
        // path never converts a capped run to optimal, so the
        // status stays max-iterations.
        for (const maxIterations of [0, -1]) {
            const solver = await createSolver({
                goal: 'min',
                initial: [0, 0],
                lowerBounds: NO_BOUNDS,
                upperBounds: NO_BOUNDS,
                evaluate: QUAD_2D,
                maxIterations,
            });
            expect(await solver.step()).toBe(false);
            await runToCompletion(solver);
            const state = solver.getState();
            expect(state.status).toBe('max-iterations');
            expect(state.iterations).toBe(0);
            expect(state.evaluations).toBe(69);
            expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(2.5, 6);
            expect(state.bestX[1] ?? Number.NaN).toBeCloseTo(-2.5, 6);
            expect(state.bestObjective ?? Number.NaN).toBeCloseTo(0.5, 6);
        }
    });

    it('asserts every terminal status message', async () => {
        const optimal = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: QUAD_2D,
        });
        await runToCompletion(optimal);
        expect(optimal.getState().message).toBe('Solver found a solution.');
        const capped = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: QUAD_2D,
            maxIterations: 1,
        });
        await runToCompletion(capped);
        expect(capped.getState().message).toBe(
            'Solver stopped at the iteration limit — the result may not be optimal.',
        );
        const infeasible = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]) => ({
                objective: (x - 3) ** 2,
                violations: [1],
            }),
        });
        await runToCompletion(infeasible);
        expect(infeasible.getState().message).toBe('No feasible solution was found.');
        const unbounded = await createSolver({
            goal: 'max',
            initial: [0],
            lowerBounds: [0],
            upperBounds: [null],
            evaluate: ([x = 0]) => ({ objective: x, violations: [] }),
        });
        await runToCompletion(unbounded);
        expect(unbounded.getState().message).toBe(
            'The objective improves without bound — no optimum exists.',
        );
    });

    it('mid-run getState reports the best so far (running, empty message)', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]) => ({ objective: (x - 4) ** 2, violations: [] }),
        });
        const atStart = solver.getState();
        expect(atStart.status).toBe('running');
        expect(atStart.message).toBe('');
        expect(atStart.iterations).toBe(0);
        expect(atStart.evaluations).toBe(1);
        expect(atStart.bestX).toEqual([0]);
        expect(atStart.bestObjective).toBe(16);
        expect(atStart.bestViolation).toBe(0);
        expect(await solver.step()).toBe(false);
        const afterOne = solver.getState();
        expect(afterOne.status).toBe('running');
        expect(afterOne.iterations).toBe(1);
        expect(afterOne.bestObjective ?? Number.POSITIVE_INFINITY).toBeLessThan(16);
        expect(afterOne.bestX[0] ?? Number.NaN).toBeGreaterThan(0);
    });
});

describe('clamp, buildSimplex, converged', () => {
    it('clamps a start above the upper bound into the box', async () => {
        const seen: number[][] = [];
        const solver = await createSolver({
            goal: 'min',
            initial: [99],
            lowerBounds: [0],
            upperBounds: [5],
            evaluate: ([x = 0]) => {
                seen.push([x]);
                return { objective: (x - 1) ** 2, violations: [] };
            },
        });
        expect(seen[0]).toEqual([5]);
        await runToCompletion(solver);
        expect(solver.getState().bestX[0] ?? Number.NaN).toBeCloseTo(1, 3);
    });

    it('clamps both bounds (below the lower, above the upper)', async () => {
        for (const [initial, expected] of [
            [-5, 0],
            [99, 5],
        ] as const) {
            const seen: number[][] = [];
            const solver = await createSolver({
                goal: 'min',
                initial: [initial],
                lowerBounds: [0],
                upperBounds: [5],
                evaluate: ([x = 0]) => {
                    seen.push([x]);
                    return { objective: (x - 1) ** 2, violations: [] };
                },
            });
            expect(seen[0]).toEqual([expected]);
            await runToCompletion(solver);
            expect(solver.getState().bestX[0] ?? Number.NaN).toBeCloseTo(1, 3);
        }
    });

    it('treats an undefined bound entry as no bound', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [-5],
            lowerBounds: [undefined as unknown as null],
            upperBounds: [null],
            evaluate: ([x = 0]) => ({ objective: (x - 1) ** 2, violations: [] }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(1, 3);
    });

    it('buildSimplex uses the 0.1 fallback step for a zero base', async () => {
        // Nelder-Mead evaluates its simplex at creation: the centre
        // plus one vertex per axis, 10% steps — and 0.1 when the
        // base coordinate is 0 (10% of 0 would not move at all).
        const seen: number[][] = [];
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: (x) => {
                seen.push([...x]);
                return { objective: QUAD_2D(x).objective ?? 0, violations: [] };
            },
            method: 'nelder-mead',
        });
        expect(seen).toEqual([
            [0, 0],
            [0.1, 0],
            [0, 0.1],
        ]);
        await runToCompletion(solver);
        expect(solver.getState().status).toBe('optimal');
    });

    it('stepOffSingularPoint uses the 0.1 fallback for a zero base', async () => {
        // A ratio with all-zero weights has a zero denominator, so
        // the start is unevaluable (penalized value 1e15) and the
        // singular-point probes step 0.1 off each zero coordinate.
        // The best probe wins: [0.1, 0] beats [0, 0.1] here, and
        // the next gradient's probes sit around [0.1, 0].
        const seen: number[][] = [];
        const solver = await createSolver({
            goal: 'max',
            initial: [0, 0],
            lowerBounds: [0, 0],
            upperBounds: [null, null],
            evaluate: (w) => {
                seen.push([...w]);
                return { objective: ratio2(w), violations: [Math.max(0, w[0]! + w[1]! - 1)] };
            },
        });
        // The first step is the singular move, not a finish.
        expect(await solver.step()).toBe(false);
        expect(solver.getState().status).toBe('running');
        expect(seen[1]).toEqual([0.1, 0]);
        expect(seen[2]).toEqual([0, 0.1]);
        // The second step gradients around the chosen probe:
        // its first probe sits next to [0.1, 0], not [0, 0.1] —
        // the [0.1, 0] probe won the best-probe selection.
        expect(await solver.step()).toBe(false);
        expect(seen[3]?.[0] ?? Number.NaN).toBeCloseTo(0.1, 4);
        expect(seen[3]?.[1] ?? Number.NaN).toBeCloseTo(0, 4);
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(0.42426, 2);
        expect(state.iterations).toBe(18);
        expect(state.evaluations).toBe(294);
    });

    it('solves a single-variable problem with Nelder-Mead', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]) => ({ objective: (x - 4) ** 2, violations: [] }),
            method: 'nelder-mead',
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(4, 6);
        expect(state.iterations).toBe(102);
        expect(state.evaluations).toBe(214);
    });

    it('converged() needs both value spread and simplex diameter small', async () => {
        // Constant objective: the values agree (spread 0) from the
        // first step, yet the run takes 85 iterations — the diameter
        // must shrink to tolerance too, or the simplex would stop
        // while still spanning a wide region.
        const flat = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: () => ({ objective: 0, violations: [] }),
            method: 'nelder-mead',
        });
        await runToCompletion(flat);
        expect(flat.getState().status).toBe('optimal');
        expect(flat.getState().iterations).toBe(85);
        expect(flat.getState().evaluations).toBe(355);
        // Steep objective (1e6 x the quadratic): the diameter
        // shrinks fast, yet the run takes 210 iterations — the
        // values must agree to tolerance too, or it would stop
        // with a large objective error. (Nelder-Mead is
        // scale-invariant here, so the iteration count matches
        // the unscaled quadratic; the final objective is what
        // the spread test controls.)
        const steep = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]) => ({
                objective: 1e6 * ((x - 3) ** 2 + (y + 2) ** 2),
                violations: [],
            }),
            method: 'nelder-mead',
        });
        await runToCompletion(steep);
        expect(steep.getState().status).toBe('optimal');
        expect(steep.getState().iterations).toBe(210);
        expect(steep.getState().bestObjective ?? Number.POSITIVE_INFINITY).toBeLessThan(1e-6);
    });
});

describe('transfer polish', () => {
    it('startPolish does nothing when no infeasible point exists (gate)', async () => {
        // Nelder-Mead with stagnationLimit 0: after the first
        // simplex step the stagnation stop fires and startPolish
        // is called — but no point was ever infeasible, so the
        // gate finishes at once and the polish adds zero
        // evaluations (5 = 3 simplex + 2 step-1 trials).
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: QUAD_2D,
            method: 'nelder-mead',
            stagnationLimit: 0,
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.iterations).toBe(1);
        expect(state.evaluations).toBe(5);
        expect(state.bestX).toEqual([0.15000000000000002, -0.2]);
        expect(state.bestObjective).toBeCloseTo(11.3625, 4);
    });

    it('startPolish does not run when the infeasible point is not better (gate)', async () => {
        // The infeasible probes (x < 0, violation 10|x|) all have
        // worse objectives than the feasible best, so the gate
        // blocks the polish: 25 iterations / 125 evaluations with
        // no polish trials. The control below has an infeasible
        // point that IS better by more than the tolerance, so the
        // polish runs and the run takes longer (36 / 182).
        const gated = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]) => ({
                objective: (x - 3) ** 2 + (y + 2) ** 2,
                violations: [Math.max(0, -x) * 10],
            }),
        });
        await runToCompletion(gated);
        expect(gated.getState().status).toBe('optimal');
        expect(gated.getState().iterations).toBe(25);
        expect(gated.getState().evaluations).toBe(125);
        expect(gated.getState().bestX[0] ?? Number.NaN).toBeCloseTo(3, 3);
        const control = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]) => ({
                objective: (x - 3) ** 2 + (y + 2) ** 2,
                violations: [Math.max(0, 2.9 - x) * 10],
            }),
        });
        await runToCompletion(control);
        expect(control.getState().status).toBe('optimal');
        expect(control.getState().iterations).toBe(36);
        expect(control.getState().evaluations).toBe(182);
    });

    it('forced polish finishes a stalled projected gradient run', async () => {
        // Asymmetric 3-asset ratio with a projector: the gradient
        // search stalls (line search / microscopic step) after 7
        // iterations at ratio 0.60121, short of the optimum. Under
        // a projector every trial is feasible, so bestInfeasible is
        // null and the UNFORCED polish gate (which needs a better
        // infeasible point) would block the polish entirely — the
        // run only improves because advanceOuterRound FORCES the
        // polish for a stalled gradient search with a projector.
        // The polish then runs stepwise (iterations frozen at 7,
        // 10 evaluations per step) and lifts the ratio to 0.60151,
        // the grid-search optimum (0.356, 0.274, 0.370).
        const mu = [0.12, 0.08, 0.05];
        const sigma = [0.2, 0.15, 0.1];
        const rho = [
            [1, 0.3, 0.1],
            [0.3, 1, 0.2],
            [0.1, 0.2, 1],
        ];
        const riskFree = 0.02;
        const ratio = (w: number[]): number => {
            const ret =
                (w[0] ?? 0) * (mu[0] ?? 0) +
                (w[1] ?? 0) * (mu[1] ?? 0) +
                (w[2] ?? 0) * (mu[2] ?? 0);
            let variance = 0;
            for (let i = 0; i < 3; i++) {
                for (let j = 0; j < 3; j++) {
                    variance +=
                        (w[i] ?? 0) *
                        (w[j] ?? 0) *
                        (sigma[i] ?? 0) *
                        (sigma[j] ?? 0) *
                        (rho[i]?.[j] ?? 0);
                }
            }
            return (ret - riskFree) / Math.sqrt(variance);
        };
        const project = (point: number[]): number[] => {
            const capped = point.map((value) => Math.min(0.6, Math.max(0, value)));
            const sum = capped.reduce((a, b) => a + b, 0);
            return sum <= 1 ? capped : capped.map((value) => value / sum);
        };
        const solver = await createSolver({
            goal: 'max',
            initial: [0.3, 0.3, 0.3],
            lowerBounds: [0, 0, 0],
            upperBounds: [null, null, null],
            evaluate: (w) => ({
                objective: ratio(w),
                violations: [
                    Math.max(0, (w[0] ?? 0) + (w[1] ?? 0) + (w[2] ?? 0) - 1),
                    Math.max(0, (w[0] ?? 0) - 0.6),
                    Math.max(0, (w[1] ?? 0) - 0.6),
                    Math.max(0, (w[2] ?? 0) - 0.6),
                ],
            }),
            project,
        });
        const states = await driveSteps(solver, 7);
        const prePolish = states[6]!;
        expect(prePolish.iterations).toBe(7);
        expect(prePolish.evaluations).toBe(121);
        expect(prePolish.bestObjective ?? Number.NaN).toBeCloseTo(0.60121, 4);
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.iterations).toBe(7);
        expect(state.evaluations).toBe(223);
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(0.60151, 4);
        expect(state.bestObjective ?? 0).toBeGreaterThan(prePolish.bestObjective ?? 0);
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(0.356, 2);
        expect(state.bestX[1] ?? Number.NaN).toBeCloseTo(0.274, 2);
        expect(state.bestX[2] ?? Number.NaN).toBeCloseTo(0.37, 2);
    });

    it('finishPolish converts a capped Nelder-Mead run to optimal when the polish cannot improve', async () => {
        // 1-variable quadratic, NM, maxIterations 20: the simplex
        // is already at the optimum when the cap hits, so the
        // forced polish improves nothing by a meaningful amount
        // and the run reports optimal, not max-iterations. The
        // GRG path has no such heuristic: the same cap on
        // Rosenbrock stays max-iterations.
        const nm = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]) => ({ objective: (x - 4) ** 2, violations: [] }),
            method: 'nelder-mead',
            maxIterations: 20,
        });
        await runToCompletion(nm);
        expect(nm.getState().status).toBe('optimal');
        expect(nm.getState().iterations).toBe(20);
        expect(nm.getState().evaluations).toBe(42);
        expect(nm.getState().bestX[0] ?? Number.NaN).toBeCloseTo(4, 6);
        const grg = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]: number[]): SolverEvaluation => ({
                objective: (1 - x) ** 2 + 100 * (y - x * x) ** 2,
                violations: [],
            }),
            maxIterations: 5,
        });
        await runToCompletion(grg);
        expect(grg.getState().status).toBe('max-iterations');
        expect(grg.getState().iterations).toBe(5);
    });

    it('polish steps process PAIRS_PER_STEP evaluated pairs and freeze iterations', async () => {
        // NM 2-asset ratio, maxIterations 3: the first three steps
        // are simplex steps (2 evaluations each), the fourth step
        // starts the forced polish (0 evaluations), then each
        // polish step evaluates exactly SOLVER_POLISH_PAIRS_PER_STEP
        // pairs — diagonal pairs are skipped and do not count —
        // until the step floor ends the polish (0 evaluations).
        // Iterations stay frozen at 3 throughout the polish.
        expect(CONFIG.SOLVER_POLISH_PAIRS_PER_STEP).toBe(10);
        expect(CONFIG.SOLVER_POLISH_STEP_FLOOR).toBe(2.5e-4);
        const solver = await createSolver({
            goal: 'max',
            initial: [0.9, 0.1],
            lowerBounds: [0, 0],
            upperBounds: [null, null],
            evaluate: RATIO_2D_EVAL,
            method: 'nelder-mead',
            maxIterations: 3,
        });
        const evalDeltas: number[] = [];
        const iterations: number[] = [];
        let previous = solver.getState().evaluations;
        for (let i = 0; i < 20; i++) {
            const done = await solver.step();
            const state = solver.getState();
            evalDeltas.push(state.evaluations - previous);
            iterations.push(state.iterations);
            previous = state.evaluations;
            if (done) {
                break;
            }
        }
        expect(evalDeltas).toEqual([2, 2, 2, 0, 10, 10, 10, 0]);
        expect(iterations).toEqual([1, 2, 3, 3, 3, 3, 3, 3]);
        const state = solver.getState();
        expect(state.status).toBe('max-iterations');
        expect(state.evaluations).toBe(39);
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(0.36275, 4);
    });

    it('transfer amounts respect the destination upper cap', async () => {
        // Upper bounds of 0.52 on both weights: the polish cannot
        // transfer more into a weight than fits below its cap, and
        // the final answer sits at the cap (0.52, 0.48) with the
        // ratio just below the uncapped optimum 0.42426.
        const solver = await createSolver({
            goal: 'max',
            initial: [0.52, 0.1],
            lowerBounds: [0, 0],
            upperBounds: [0.52, 0.52],
            evaluate: (w) => ({
                objective: ratio2(w),
                violations: [Math.max(0, w[0]! + w[1]! - 1)],
            }),
            method: 'nelder-mead',
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestX[0] ?? Number.NaN).toBeLessThanOrEqual(0.52 + 1e-9);
        expect(state.bestX[1] ?? Number.NaN).toBeLessThanOrEqual(0.52 + 1e-9);
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(0.52, 2);
        expect(state.bestObjective ?? Number.NaN).toBeGreaterThan(0.423);
        expect(state.iterations).toBe(132);
        expect(state.evaluations).toBe(291);
    });

    it('polish bypasses penalized: a huge trial objective is not unbounded', async () => {
        // maxIterations 0 starts the forced polish at once, so no
        // gradient step ever evaluates the region x > 2.4, y < -2.4
        // — only polish trials do. There the objective is -1e12,
        // far past the unbounded threshold for a min goal; had the
        // polish gone through penalized() the run would finish
        // 'unbounded'. Instead the polish accepts it as a feasible
        // improvement and the run ends max-iterations.
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]) => ({
                objective:
                    x > 2.4 && y < -2.4 ? -1e12 : (x - 3) ** 2 + (y + 2) ** 2,
                violations: [],
            }),
            maxIterations: 0,
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('max-iterations');
        expect(state.iterations).toBe(0);
        // Polish evaluations are still counted.
        expect(state.evaluations).toBe(67);
        expect(state.bestObjective ?? Number.POSITIVE_INFINITY).toBeLessThanOrEqual(-1e12);
        expect(state.bestViolation).toBe(0);
    });

    it('polish rejects null-objective and violating trials', async () => {
        // NM 2-asset ratio, maxIterations 3: the polish probes a
        // transfer to x0 = 0.314 (below 0.32) in its first sweep.
        // In one variant that trial violates (violation 1), in the
        // other its objective is null; either way the polish must
        // not accept it — the final best stays at x0 >= 0.32 with
        // zero violation, and the run still ends max-iterations.
        const seen: number[][] = [];
        const run = async (mode: 'viol' | 'null') => {
            seen.length = 0;
            const solver = await createSolver({
                goal: 'max',
                initial: [0.9, 0.1],
                lowerBounds: [0, 0],
                upperBounds: [null, null],
                evaluate: (w) => {
                    seen.push([...w]);
                    return mode === 'viol'
                        ? {
                              objective: ratio2(w),
                              violations: [
                                  Math.max(0, w[0]! + w[1]! - 1),
                                  Math.max(0, w[0]! - 0.6),
                                  Math.max(0, w[1]! - 0.6),
                                  w[0]! < 0.32 ? 1 : 0,
                              ],
                          }
                        : {
                              objective: w[0]! < 0.32 ? null : ratio2(w),
                              violations: [
                                  Math.max(0, w[0]! + w[1]! - 1),
                                  Math.max(0, w[0]! - 0.6),
                                  Math.max(0, w[1]! - 0.6),
                              ],
                          };
                },
                method: 'nelder-mead',
                maxIterations: 3,
            });
            await runToCompletion(solver);
            return solver.getState();
        };
        const viol = await run('viol');
        expect(seen.some((p) => (p[0] ?? 1) < 0.32)).toBe(true);
        expect(viol.status).toBe('max-iterations');
        expect(viol.bestX[0] ?? Number.NaN).toBeGreaterThanOrEqual(0.32);
        expect(viol.bestViolation).toBe(0);
        expect(viol.evaluations).toBe(39);
        const nul = await run('null');
        expect(seen.some((p) => (p[0] ?? 1) < 0.32)).toBe(true);
        expect(nul.status).toBe('max-iterations');
        expect(nul.bestX[0] ?? Number.NaN).toBeGreaterThanOrEqual(0.32);
        expect(nul.bestViolation).toBe(0);
        expect(nul.evaluations).toBe(39);
    });

    it('1-variable polish evaluates nothing (only the diagonal pair exists)', async () => {
        // With one variable the only pair is (0, 0), which is
        // skipped, so each sweep just halves the step until the
        // floor ends the polish — zero evaluations. The polish
        // cannot improve the point, so the NM heuristic reports
        // optimal even though the run was capped at 0 iterations.
        const solver = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]) => ({ objective: (x - 4) ** 2, violations: [] }),
            method: 'nelder-mead',
            maxIterations: 0,
        });
        const evalDeltas: number[] = [];
        let previous = solver.getState().evaluations;
        for (let i = 0; i < 20; i++) {
            const done = await solver.step();
            const state = solver.getState();
            evalDeltas.push(state.evaluations - previous);
            previous = state.evaluations;
            if (done) {
                break;
            }
        }
        expect(evalDeltas).toEqual([0, 0]);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.iterations).toBe(0);
        expect(state.evaluations).toBe(2);
        expect(state.bestX).toEqual([0.1]);
    });

    it('only a transfer improves the 2-asset ratio (isolated polish improvement)', async () => {
        // NM capped at 50 iterations: the simplex best is
        // (0.537, 0.437) at ratio 0.41834 — still unequal weights
        // on a sub-optimal sum. The forced polish then slides
        // weight between the two variables (the move the simplex
        // cannot make from the boundary) and improves the ratio to
        // 0.42052, proving the improvement came from the polish,
        // not from further simplex steps.
        const make = () =>
            createSolver({
                goal: 'max',
                initial: [0.9, 0.1],
                lowerBounds: [0, 0],
                upperBounds: [null, null],
                evaluate: RATIO_2D_EVAL,
                method: 'nelder-mead',
                maxIterations: 50,
            });
        const solver = await make();
        for (let i = 0; i < 50; i++) {
            await solver.step();
        }
        const prePolish = solver.getState();
        expect(prePolish.iterations).toBe(50);
        expect(prePolish.evaluations).toBe(100);
        expect(prePolish.bestObjective ?? Number.NaN).toBeCloseTo(0.41834, 4);
        await runToCompletion(solver);
        const postPolish = solver.getState();
        expect(postPolish.status).toBe('max-iterations');
        expect(postPolish.evaluations).toBe(126);
        expect(postPolish.bestObjective ?? Number.NaN).toBeCloseTo(0.42052, 4);
        expect(postPolish.bestObjective ?? 0).toBeGreaterThan(
            prePolish.bestObjective ?? 0,
        );
    });

    it('NM heuristic boundary: a polish improvement below the threshold still reports optimal', async () => {
        // Same problem capped at 150 iterations: the simplex is
        // already at ratio 0.42425995 and the polish improves it
        // by only ~1.4e-6 — below tolerance * (1 + |objective|) —
        // so finishPolish treats the simplex as having already
        // reached the optimum and reports optimal.
        const solver = await createSolver({
            goal: 'max',
            initial: [0.9, 0.1],
            lowerBounds: [0, 0],
            upperBounds: [null, null],
            evaluate: RATIO_2D_EVAL,
            method: 'nelder-mead',
            maxIterations: 150,
        });
        for (let i = 0; i < 150; i++) {
            await solver.step();
        }
        const prePolish = solver.getState();
        expect(prePolish.bestObjective ?? Number.NaN).toBeCloseTo(0.42426, 4);
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.iterations).toBe(150);
        expect(state.evaluations).toBe(320);
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(0.42426, 4);
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(0.5, 3);
        expect(state.bestX[1] ?? Number.NaN).toBeCloseTo(0.5, 3);
    });
});

describe('advanceOuterRound', () => {
    it('without a projector the penalty needs at least MIN_OUTER_ROUNDS_BEFORE_POLISH rounds', async () => {
        // Min (x-1)^2 + (y-1)^2 subject to x + y >= 3; the optimum
        // is (1.5, 1.5). Without a projector the penalty method
        // needs several rounds before the feasible optimum wins,
        // so a non-improving round before round 4 does not end the
        // solve: 27 iterations. With a projector every point is
        // feasible, the guard does not apply, and the same problem
        // finishes in 2 iterations.
        expect(CONFIG.SOLVER_MIN_OUTER_ROUNDS_BEFORE_POLISH).toBe(4);
        const evaluate = ([x = 0, y = 0]: number[]): SolverEvaluation => ({
            objective: (x - 1) ** 2 + (y - 1) ** 2,
            violations: [Math.max(0, 3 - (x + y))],
        });
        const noProjector = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate,
        });
        await runToCompletion(noProjector);
        expect(noProjector.getState().status).toBe('optimal');
        expect(noProjector.getState().iterations).toBe(27);
        expect(noProjector.getState().evaluations).toBe(329);
        expect(noProjector.getState().bestX[0] ?? Number.NaN).toBeCloseTo(1.5, 2);
        expect(noProjector.getState().bestX[1] ?? Number.NaN).toBeCloseTo(1.5, 2);
        const project = (p: number[]): number[] => {
            const capped = p.map((v) => Math.max(0, v));
            const sum = capped[0]! + capped[1]!;
            if (sum >= 3) {
                return capped;
            }
            if (sum === 0) {
                return [1.5, 1.5];
            }
            return capped.map((v) => (v * 3) / sum);
        };
        const projected = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate,
            project,
        });
        await runToCompletion(projected);
        expect(projected.getState().status).toBe('optimal');
        expect(projected.getState().iterations).toBe(2);
        expect(projected.getState().evaluations).toBe(72);
        expect(projected.getState().bestX).toEqual([1.5, 1.5]);
        expect(projected.getState().bestObjective).toBe(0.5);
    });

    it('the outer-round cap is 8 (all-unevaluable run)', async () => {
        // The all-unevaluable run never converges and never
        // improves, so it runs out the outer rounds: 8 rounds.
        // (Counts pinned in the penalized all-unevaluable test:
        // 0 iterations, 24 evaluations.)
        expect(CONFIG.SOLVER_MAX_OUTER_ROUNDS).toBe(8);
        const solver = await createSolver({
            goal: 'min',
            initial: [1, 2],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: () => ({ objective: null, violations: [] }),
        });
        await runToCompletion(solver);
        expect(solver.getState().status).toBe('infeasible');
        expect(solver.getState().iterations).toBe(0);
        expect(solver.getState().evaluations).toBe(24);
    });

    it('forcePolish needs GRG + stalled + projector (each missing conjunct changes the run)', async () => {
        // GRG + stalled + projector: the projected 2-asset ratio
        // finishes optimal via the forced polish (see the transfer
        // polish suite). GRG + stalled WITHOUT a projector does
        // not force the polish — the outer rounds keep growing rho
        // instead (27 iterations on the sum-constraint problem
        // above). GRG + projector WITHOUT a stall converges
        // cleanly on its KKT residual and finishes in 4 iterations
        // with no polish needed (bestInfeasible is null, so the
        // unforced gate would finish at once anyway).
        const project = (p: number[]): number[] => {
            const capped = p.map((v) => Math.max(0, v));
            const sum = capped[0]! + capped[1]!;
            return sum <= 1 ? capped : capped.map((v) => v / sum);
        };
        const clean = await createSolver({
            goal: 'max',
            initial: [0.1, 0.1],
            lowerBounds: [0, 0],
            upperBounds: [null, null],
            evaluate: ([x = 0, y = 0]) => ({
                objective: -((x - 0.3) ** 2 + (y - 0.3) ** 2),
                violations: [Math.max(0, x + y - 1)],
            }),
            project,
        });
        await runToCompletion(clean);
        const cleanState = clean.getState();
        expect(cleanState.status).toBe('optimal');
        expect(cleanState.iterations).toBe(4);
        expect(cleanState.evaluations).toBe(25);
        expect(cleanState.bestX[0] ?? Number.NaN).toBeCloseTo(0.3, 3);
        expect(cleanState.bestX[1] ?? Number.NaN).toBeCloseTo(0.3, 3);
    });
});

describe('gradientAt', () => {
    it('a minus-only gradient still moves the search (plus probe unevaluable)', async () => {
        // f(x) = (x - 2)^2 for x <= 0, null above: every plus
        // probe is unevaluable, so the gradient comes from the
        // minus side alone. The line search then exhausts its 20
        // halvings every round (every trial lands where f is
        // null), and after the minimum outer rounds the run
        // finishes optimal at the boundary x = 0.
        const solver = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]) => ({
                objective: x > 0 ? null : (x - 2) ** 2,
                violations: [],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestX).toEqual([0]);
        expect(state.bestObjective).toBe(4);
        expect(state.iterations).toBe(5);
        expect(state.evaluations).toBe(115);
    });

    it('a neither-finite component is 0, and the singular probes escape the band', async () => {
        // f is null for |x| < 0.1, so both x-probes at the start
        // are unevaluable and the x-gradient is 0 — only y moves
        // at first. Once the point is singular (penalized 1e15),
        // the axis probes step 0.1 off and land outside the band,
        // so the search then finds (2, -2).
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]) => ({
                objective:
                    Math.abs(x) < 0.1 ? null : (x - 2) ** 2 + (y + 2) ** 2,
                violations: [],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(2, 3);
        expect(state.bestX[1] ?? Number.NaN).toBeCloseTo(-2, 3);
        expect(state.iterations).toBe(6);
        expect(state.evaluations).toBe(36);
    });

    it('finite() treats ~5e14 differently from ~6e14 (half the non-finite penalty)', async () => {
        // The gradient's finite() threshold is
        // SOLVER_NON_FINITE_PENALTY / 2 = 5e14. At a base of 4e14
        // the probes are finite, but the residual tolerance scales
        // with |base| (~4e8), so the gradient (~6) reads as
        // stationary and the run converges at the start after the
        // minimum outer rounds (5 iterations). At 6e14 the probes
        // are non-finite, so the gradient is 0 and every step is a
        // singular step (0 iterations).
        expect(CONFIG.SOLVER_NON_FINITE_PENALTY / 2).toBe(5e14);
        const four = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]) => ({ objective: 4e14 + (x - 3) ** 2, violations: [] }),
        });
        await runToCompletion(four);
        expect(four.getState().status).toBe('optimal');
        expect(four.getState().iterations).toBe(5);
        expect(four.getState().evaluations).toBe(15);
        expect(four.getState().bestX).toEqual([0]);
        const six = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]) => ({ objective: 6e14 + (x - 3) ** 2, violations: [] }),
        });
        await runToCompletion(six);
        expect(six.getState().status).toBe('optimal');
        expect(six.getState().iterations).toBe(0);
        expect(six.getState().evaluations).toBe(10);
        expect(six.getState().bestX).toEqual([0.1]);
    });

    it('tolerance scales with |base|: a flat problem is stationary at the start', async () => {
        // 1e-12 * (x - 3)^2: the gradient at the start is ~6e-12,
        // far below the residual tolerance (~1e-6), so the engine
        // (correctly, by its convergence test) treats the start as
        // stationary and finishes there after the minimum outer
        // rounds — it never travels to x = 3.
        const solver = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]) => ({ objective: 1e-12 * (x - 3) ** 2, violations: [] }),
            stagnationLimit: 2,
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.iterations).toBe(5);
        expect(state.evaluations).toBe(15);
        expect(state.bestX[0] ?? Number.NaN).toBeLessThan(1e-4);
    });

    it('a zero weight stays zero at the optimum (forward difference for zero weights)', async () => {
        // Three assets where the third returns 0.01, below the
        // 0.02 risk-free rate: the optimum puts nothing in it.
        // The projected gradient uses the one-sided forward
        // difference for a zero weight (its central difference is
        // polluted by the clamp on the minus probe), so the search
        // must leave that weight exactly at 0.
        const mu = [0.12, 0.08, 0.01];
        const sigma = [0.2, 0.15, 0.1];
        const rho = [
            [1, 0.3, 0.1],
            [0.3, 1, 0.2],
            [0.1, 0.2, 1],
        ];
        const riskFree = 0.02;
        const ratio = (w: number[]): number => {
            const ret =
                (w[0] ?? 0) * (mu[0] ?? 0) +
                (w[1] ?? 0) * (mu[1] ?? 0) +
                (w[2] ?? 0) * (mu[2] ?? 0);
            let variance = 0;
            for (let i = 0; i < 3; i++) {
                for (let j = 0; j < 3; j++) {
                    variance +=
                        (w[i] ?? 0) *
                        (w[j] ?? 0) *
                        (sigma[i] ?? 0) *
                        (sigma[j] ?? 0) *
                        (rho[i]?.[j] ?? 0);
                }
            }
            return (ret - riskFree) / Math.sqrt(variance);
        };
        const project = (point: number[]): number[] => {
            const capped = point.map((value) => Math.min(0.6, Math.max(0, value)));
            const sum = capped.reduce((a, b) => a + b, 0);
            return sum <= 1 ? capped : capped.map((value) => value / sum);
        };
        const solver = await createSolver({
            goal: 'max',
            initial: [0.3, 0.3, 0.3],
            lowerBounds: [0, 0, 0],
            upperBounds: [null, null, null],
            evaluate: (w) => ({
                objective: ratio(w),
                violations: [
                    Math.max(0, (w[0] ?? 0) + (w[1] ?? 0) + (w[2] ?? 0) - 1),
                    Math.max(0, (w[0] ?? 0) - 0.6),
                    Math.max(0, (w[1] ?? 0) - 0.6),
                    Math.max(0, (w[2] ?? 0) - 0.6),
                ],
            }),
            project,
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestX[2]).toBe(0);
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(0.533, 2);
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(0.56452, 4);
        expect(state.iterations).toBe(11);
        expect(state.evaluations).toBe(251);
    });

    it('a non-finite radial probe is tolerated (radial = 0)', async () => {
        // Projected 2-asset ratio where the objective is null
        // below a sum of 0.5: from the (0.25, 0.25) start the
        // radial down-probe (1 - h) * x lands below 0.5 and is
        // unevaluable, so radial contributes 0 — and the search
        // still reaches the (0.5, 0.5) optimum.
        const project = (p: number[]): number[] => {
            const capped = p.map((v) => Math.max(0, v));
            const sum = capped[0]! + capped[1]!;
            return sum <= 1 ? capped : capped.map((v) => v / sum);
        };
        const solver = await createSolver({
            goal: 'max',
            initial: [0.25, 0.25],
            lowerBounds: [0, 0],
            upperBounds: [null, null],
            evaluate: (w) => ({
                objective: w[0]! + w[1]! < 0.5 ? null : ratio2(w),
                violations: [Math.max(0, w[0]! + w[1]! - 1)],
            }),
            project,
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(0.42426, 3);
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(0.5, 2);
        expect(state.bestX[1] ?? Number.NaN).toBeCloseTo(0.5, 2);
        expect(state.iterations).toBe(4);
        expect(state.evaluations).toBe(24);
    });

    it('canIncrease is true below the sum cap and the optimum is interior', async () => {
        // Maximize -(x-0.3)^2-(y-0.3)^2 with sum <= 1: the optimum
        // (0.3, 0.3) sums to 0.6, below the cap, so the sum can
        // still grow and the radial part of the KKT residual is
        // max(0, -radial). The search must not be pulled to the
        // sum boundary.
        const project = (p: number[]): number[] => {
            const capped = p.map((v) => Math.max(0, v));
            const sum = capped[0]! + capped[1]!;
            return sum <= 1 ? capped : capped.map((v) => v / sum);
        };
        const solver = await createSolver({
            goal: 'max',
            initial: [0.1, 0.1],
            lowerBounds: [0, 0],
            upperBounds: [null, null],
            evaluate: ([x = 0, y = 0]) => ({
                objective: -((x - 0.3) ** 2 + (y - 0.3) ** 2),
                violations: [Math.max(0, x + y - 1)],
            }),
            project,
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(0.3, 3);
        expect(state.bestX[1] ?? Number.NaN).toBeCloseTo(0.3, 3);
        expect(state.iterations).toBe(4);
        expect(state.evaluations).toBe(25);
    });

    it('cancelling mid-gradient finishes cancelled', async () => {
        // Cancel from inside an async evaluate during the first
        // gradient: gradientAt returns null, the step finishes
        // cancelled, and no further evaluation runs.
        let solverRef: Awaited<ReturnType<typeof createSolver>> | null = null;
        let calls = 0;
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: async ([x = 0, y = 0]) => {
                calls += 1;
                await new Promise((resolve) => setTimeout(resolve, 0));
                if (calls === 5) {
                    solverRef?.cancel();
                }
                return {
                    objective: (1 - x) ** 2 + 100 * (y - x * x) ** 2,
                    violations: [],
                };
            },
        });
        solverRef = solver;
        expect(await solver.step()).toBe(true);
        expect(calls).toBe(5);
        const state = solver.getState();
        expect(state.status).toBe('cancelled');
        expect(state.message).toBe('Solver cancelled.');
        expect(state.evaluations).toBe(5);
    });

    it('finishing mid-gradient (unbounded probe) ends the run unbounded', async () => {
        // The plus probe of the first gradient crosses into a
        // region whose objective is 1e11 (max goal): penalized()
        // finishes 'unbounded' mid-gradient, gradientAt returns
        // null, and the step ends the run.
        const solver = await createSolver({
            goal: 'max',
            initial: [4.999999],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]) => ({
                objective: x > 5 ? 1e11 : -((x - 3) ** 2),
                violations: [],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('unbounded');
        expect(state.iterations).toBe(1);
        expect(state.evaluations).toBe(2);
        expect(state.bestX).toEqual([4.999999]);
    });
});

describe('gradient mapping and L-BFGS', () => {
    it('an ill-conditioned quadratic converges in 112 iterations (L-BFGS, not steepest descent)', async () => {
        // (x-3)^2 + 100(y+2)^2 has condition number 100: plain
        // steepest descent shrinks the error by ~0.96 per
        // iteration and needs several hundred iterations to reach
        // 1e-6, while the L-BFGS curvature memory cuts that to
        // 112. The exact counts pin the memory working (5 pairs
        // kept, evicted as the run passes 27+ iterations elsewhere
        // — see the Rosenbrock pin below).
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]) => ({
                objective: (x - 3) ** 2 + 100 * (y + 2) ** 2,
                violations: [],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.iterations).toBe(112);
        expect(state.evaluations).toBe(783);
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(3, 3);
        expect(state.bestX[1] ?? Number.NaN).toBeCloseTo(-2, 3);
    });

    it('a 27-iteration Rosenbrock run converges with only 5 curvature pairs kept', async () => {
        // The L-BFGS memory cap is 5 pairs; a 27-iteration run
        // evicts pairs constantly and still converges, and the
        // evaluation count pins the deferred curvature update
        // (one gradient per iteration, not two).
        expect(CONFIG.SOLVER_LBFGS_MEMORY).toBe(5);
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]: number[]): SolverEvaluation => ({
                objective: (1 - x) ** 2 + 100 * (y - x * x) ** 2,
                violations: [],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.iterations).toBe(27);
        expect(state.evaluations).toBe(226);
    });

    it('a kinked objective still solves (steepest-descent fallback path)', async () => {
        // |x - 3| + (y + 2)^2 is non-smooth at x = 3: the
        // curvature pairs go stale across the kink, and the
        // fallback to steepest descent keeps the search moving
        // instead of following an ascent direction.
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]) => ({
                objective: Math.abs(x - 3) + (y + 2) ** 2,
                violations: [],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(3, 3);
        expect(state.bestX[1] ?? Number.NaN).toBeCloseTo(-2, 3);
        expect(state.iterations).toBe(22);
        expect(state.evaluations).toBe(222);
    });

    it('GRG stagnation stops early on a small stagnationLimit', async () => {
        // Rosenbrock with stagnationLimit 2 finishes in 21
        // iterations instead of 27: once the best has not improved
        // meaningfully for 2 iterations the stagnation clock fires
        // (micro-improvements below the tolerance do not reset it)
        // and the polish/finish path ends the run — with the same
        // answer to ~1e-11.
        const limited = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]: number[]): SolverEvaluation => ({
                objective: (1 - x) ** 2 + 100 * (y - x * x) ** 2,
                violations: [],
            }),
            stagnationLimit: 2,
        });
        await runToCompletion(limited);
        expect(limited.getState().status).toBe('optimal');
        expect(limited.getState().iterations).toBe(21);
        expect(limited.getState().evaluations).toBe(150);
        expect(limited.getState().bestObjective ?? Number.NaN).toBeLessThan(1e-10);
        const full = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]: number[]): SolverEvaluation => ({
                objective: (1 - x) ** 2 + 100 * (y - x * x) ** 2,
                violations: [],
            }),
        });
        await runToCompletion(full);
        expect(full.getState().iterations).toBe(27);
        expect(limited.getState().bestObjective ?? Number.NaN).toBeCloseTo(
            full.getState().bestObjective ?? Number.NaN,
            10,
        );
    });

    it('finds a feasible optimum from an infeasible start (ratio objective, volatility cap violated)', async () => {
        // Regression for Jeff's Dec 19, 2026 report: a 19-variable
        // risk-adjusted-return maximization whose start violates
        // the volatility cap (22.4% vs 20%) ended "Infeasible"
        // after 10,000 iterations / 579,938 evaluations, best
        // violation still 0.00048. Root cause: at rho = 1 the
        // squared-penalty gradient for a small violation is
        // negligible next to the objective gradient, so the inner
        // search improved the objective along the infeasible
        // ridge and the outer round (rho growth) never advanced.
        // The infeasible inner-iteration cap forces rho to grow.
        // This synthetic analogue uses obviously fake returns: a
        // one-factor covariance, equal-weight start summing to 1
        // with volatility above the 20% cap. Scaling the start
        // down is trivially feasible, so a feasible optimum
        // certainly exists and must be found, quickly.
        const n = 19;
        const mu = Array.from({ length: n }, (_v, i) => 0.0004 + 0.00006 * ((i * 7) % 11));
        const sigma = Array.from({ length: n }, (_v, i) => 0.009 + 0.0011 * ((i * 5) % 13));
        const beta = Array.from({ length: n }, (_v, i) => 0.6 + 0.07 * ((i * 3) % 9));
        const evaluate = (x: number[]): SolverEvaluation => {
            const annualReturn = x.reduce((sum, v, i) => sum + v * (mu[i] ?? 0), 0) * 365;
            let variance = 0;
            for (let i = 0; i < n; i++) {
                for (let j = 0; j < n; j++) {
                    const covariance =
                        (beta[i] ?? 0) * (beta[j] ?? 0) * 0.0002 +
                        (i === j ? (sigma[i] ?? 0) ** 2 : 0);
                    variance += (x[i] ?? 0) * covariance * (x[j] ?? 0);
                }
            }
            const volatility = Math.sqrt(Math.max(variance, 0)) * Math.sqrt(365);
            return {
                objective: (annualReturn - 0.04) / volatility,
                violations: [
                    ...x.map((v) => Math.max(0, -v)),
                    Math.max(0, x.reduce((a, b) => a + b, 0) - 1),
                    Math.max(0, volatility - 0.2),
                ],
            };
        };
        const initial = Array.from({ length: n }, () => 1 / n);
        const start = evaluate(initial);
        // The start really is infeasible on the volatility cap,
        // and scaling it to 80% really is feasible — the two
        // facts that make "Infeasible" a wrong answer here.
        expect(Math.max(...start.violations)).toBeGreaterThan(0.005);
        const scaled = evaluate(initial.map((v) => v * 0.8));
        expect(Math.max(...scaled.violations)).toBe(0);
        const solver = await createSolver({
            goal: 'max',
            initial,
            lowerBounds: initial.map(() => 0),
            upperBounds: initial.map(() => null),
            evaluate,
            project: (x: number[]) => {
                const clamped = x.map((v) => Math.max(0, v));
                const sum = clamped.reduce((a, b) => a + b, 0);
                return sum > 1 ? clamped.map((v) => v / sum) : clamped;
            },
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).not.toBe('infeasible');
        expect(state.bestViolation).toBeLessThanOrEqual(CONFIG.SOLVER_FEASIBILITY_TOLERANCE);
        // Better than the trivially scaled-down start, and found
        // without burning the iteration budget.
        expect(state.bestObjective ?? Number.NaN).toBeGreaterThan(scaled.objective ?? Number.NaN);
        expect(state.iterations).toBeLessThan(2000);
    });
});

describe('line search', () => {
    it('caps trial displacement at 0.15 per variable when constraints exist', async () => {
        // With a violation present the line search caps alpha so
        // no single trial moves a variable more than
        // SOLVER_LINE_SEARCH_MAX_STEP (0.15): consecutive evaluated
        // points never jump further than the cap (plus a gradient
        // probe's 1e-6).
        expect(CONFIG.SOLVER_LINE_SEARCH_MAX_STEP).toBe(0.15);
        const seen: number[][] = [];
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]) => {
                seen.push([x, y]);
                return {
                    objective: 100 * (x - 10) ** 2 + (y - 10) ** 2,
                    violations: [Math.max(0, 1 - (x + y))],
                };
            },
        });
        await runToCompletion(solver);
        expect(solver.getState().status).toBe('optimal');
        expect(solver.getState().iterations).toBe(111);
        expect(solver.getState().evaluations).toBe(559);
        let maxJump = 0;
        for (let i = 1; i < seen.length; i++) {
            for (let j = 0; j < 2; j++) {
                maxJump = Math.max(
                    maxJump,
                    Math.abs((seen[i]![j] ?? 0) - (seen[i - 1]![j] ?? 0)),
                );
            }
        }
        expect(maxJump).toBeLessThanOrEqual(0.151);
    });

    it('does not cap displacement without constraints (expansion jumps far)', async () => {
        // The same objective with no violations: the first line
        // search takes the full quasi-Newton step and jumps to
        // x ≈ 2000 — no 0.15 cap applies, and the run still ends
        // optimal in 69 iterations / 482 evaluations (the count
        // pins the expansion/return-accepted behaviour: accepted
        // trials are doubled up to the expansion cap, and a failed
        // doubling returns the previously accepted trial).
        const seen: number[][] = [];
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]) => {
                seen.push([x, y]);
                return {
                    objective: 100 * (x - 10) ** 2 + (y - 10) ** 2,
                    violations: [],
                };
            },
        });
        await runToCompletion(solver);
        expect(solver.getState().status).toBe('optimal');
        expect(solver.getState().iterations).toBe(69);
        expect(solver.getState().evaluations).toBe(482);
        let maxJump = 0;
        for (let i = 1; i < seen.length; i++) {
            for (let j = 0; j < 2; j++) {
                maxJump = Math.max(
                    maxJump,
                    Math.abs((seen[i]![j] ?? 0) - (seen[i - 1]![j] ?? 0)),
                );
            }
        }
        expect(maxJump).toBeGreaterThan(100);
        expect(seen.some(([x = 0]) => Math.abs(x) > 100)).toBe(true);
    });

    it('never accepts a step that makes feasibility strictly worse', async () => {
        // Min x^2 + y^2 subject to x + y >= 1, starting feasible
        // at (1, 1): the objective pulls toward (0, 0), so line
        // search trials past the boundary would improve the
        // objective while worsening the violation — the
        // feasibility rule rejects them and the run lands on the
        // boundary optimum (0.5, 0.5) with zero violation.
        const solver = await createSolver({
            goal: 'min',
            initial: [1, 1],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: ([x = 0, y = 0]) => ({
                objective: x * x + y * y,
                violations: [Math.max(0, 1 - (x + y))],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestViolation).toBeLessThanOrEqual(1e-6);
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(0.5, 2);
        expect(state.bestX[1] ?? Number.NaN).toBeCloseTo(0.5, 2);
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(0.5, 3);
    });

    it('a clamped expansion collapses onto the accepted point (isNew)', async () => {
        // Min (x - 10)^2 with x <= 5: the first line search
        // accepts x = 5, and doubling alpha maps back to the same
        // clamped point — isNew is false, so the expansion stops
        // at once instead of burning evaluations on identical
        // trials. The total (19 evaluations over 6 iterations)
        // pins the collapse.
        const solver = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [5],
            evaluate: ([x = 0]) => ({ objective: (x - 10) ** 2, violations: [] }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestX).toEqual([5]);
        expect(state.bestObjective).toBe(25);
        expect(state.iterations).toBe(6);
        expect(state.evaluations).toBe(19);
    });

    it('exhausts its 20 halvings when every trial is worse (line-search stall)', async () => {
        // f(x) = (x - 3)^2 below 1e-5, plus 100 above it: the
        // gradient points right, but every halved trial still
        // lands past the cliff (the narrowest trial step is still
        // wider than the cheap region), so all 20 trials fail and
        // the step stalls. Each round costs 2 gradient probes +
        // 20 line-search trials; after the minimum outer rounds
        // the run finishes optimal at the best probed point.
        expect(CONFIG.SOLVER_LINE_SEARCH_MAX_TRIALS).toBe(20);
        const solver = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]) => ({
                objective: x < 1e-5 ? (x - 3) ** 2 : (x - 3) ** 2 + 100,
                violations: [],
            }),
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.iterations).toBe(5);
        expect(state.evaluations).toBe(115);
        expect(state.bestX[0] ?? Number.NaN).toBeLessThan(1e-4);
    });
});

describe('Nelder-Mead steps', () => {
    it('reflection then expansion, expansion accepted', async () => {
        // (x-3)^2 + (y+2)^2 from (0, 0): the first step reflects
        // the worst vertex to (0.1, -0.1) (value 12.02, better
        // than the best 12.41) and expands to (0.15, -0.2)
        // (11.36, better still), so the expansion replaces the
        // worst vertex.
        const seen: number[][] = [];
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: (x) => {
                seen.push([...x]);
                return { objective: QUAD_2D(x).objective ?? 0, violations: [] };
            },
            method: 'nelder-mead',
        });
        await solver.step();
        expect(seen[3]).toEqual([0.1, -0.1]);
        expect(seen[4]).toEqual([0.15000000000000002, -0.2]);
        expect(solver.getState().evaluations).toBe(5);
        expect(solver.getState().bestX).toEqual([0.15000000000000002, -0.2]);
    });

    it('reflection then expansion, expansion rejected (reflection kept)', async () => {
        // From (2.8, -1.8): the reflection (3.08, -1.98) is 0.0068
        // (better than the best 0.0464) but the expansion
        // (3.22, -2.16) is 0.074 (worse than the reflection), so
        // the reflected point replaces the worst vertex.
        const seen: number[][] = [];
        const solver = await createSolver({
            goal: 'min',
            initial: [2.8, -1.8],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: (x) => {
                seen.push([...x]);
                return { objective: QUAD_2D(x).objective ?? 0, violations: [] };
            },
            method: 'nelder-mead',
        });
        await solver.step();
        expect(seen[3]?.[0] ?? Number.NaN).toBeCloseTo(3.08, 10);
        expect(seen[3]?.[1] ?? Number.NaN).toBeCloseTo(-1.98, 10);
        expect(seen[4]?.[0] ?? Number.NaN).toBeCloseTo(3.22, 10);
        expect(seen[4]?.[1] ?? Number.NaN).toBeCloseTo(-2.16, 10);
        expect(solver.getState().evaluations).toBe(5);
        expect(solver.getState().bestX[0] ?? Number.NaN).toBeCloseTo(3.08, 10);
        expect(solver.getState().bestX[1] ?? Number.NaN).toBeCloseTo(-1.98, 10);
    });

    it('reflection accepted as-is (between best and second-worst)', async () => {
        // From (2.9, -1.9): the reflection (3.19, -2.09) is 0.0442
        // — worse than the best (0.02) but better than the
        // second-worst (0.0461) — so it replaces the worst vertex
        // with no expansion and no contraction: one evaluation.
        const seen: number[][] = [];
        const solver = await createSolver({
            goal: 'min',
            initial: [2.9, -1.9],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: (x) => {
                seen.push([...x]);
                return { objective: QUAD_2D(x).objective ?? 0, violations: [] };
            },
            method: 'nelder-mead',
        });
        await solver.step();
        expect(seen[3]).toEqual([3.19, -2.09]);
        expect(solver.getState().evaluations).toBe(4);
    });

    it('outside contraction accepted (reflection beat the worst)', async () => {
        // A +100 wall past x = 3.2, from (3, -2): the reflection
        // (2.7, -1.8) is 0.13, worse than the best but better than
        // the wall-inflated worst (100.09), so the contraction is
        // taken outside, toward the reflection: (2.85, -1.85) is
        // 0.045, better than the reflection, and is accepted.
        const seen: number[][] = [];
        const wall = (x: number[]): number =>
            QUAD_2D(x).objective! + (x[0]! > 3.2 ? 100 : 0);
        const solver = await createSolver({
            goal: 'min',
            initial: [3, -2],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: (x) => {
                seen.push([...x]);
                return { objective: wall(x), violations: [] };
            },
            method: 'nelder-mead',
        });
        await solver.step();
        expect(seen[3]?.[0] ?? Number.NaN).toBeCloseTo(2.7, 10);
        expect(seen[3]?.[1] ?? Number.NaN).toBeCloseTo(-1.8, 10);
        expect(seen[4]?.[0] ?? Number.NaN).toBeCloseTo(2.85, 10);
        expect(seen[4]?.[1] ?? Number.NaN).toBeCloseTo(-1.85, 10);
        expect(solver.getState().evaluations).toBe(5);
    });

    it('inside contraction accepted (reflection worse than the worst)', async () => {
        // From (3, -2) with no wall: the reflection (2.7, -1.8) is
        // 0.13, worse than the worst vertex (0.09), so the
        // contraction is taken inside, toward the worst vertex:
        // (3.15, -1.95) is 0.025, better than the worst, and is
        // accepted.
        const seen: number[][] = [];
        const solver = await createSolver({
            goal: 'min',
            initial: [3, -2],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: (x) => {
                seen.push([...x]);
                return { objective: QUAD_2D(x).objective ?? 0, violations: [] };
            },
            method: 'nelder-mead',
        });
        await solver.step();
        expect(seen[3]?.[0] ?? Number.NaN).toBeCloseTo(2.7, 10);
        expect(seen[3]?.[1] ?? Number.NaN).toBeCloseTo(-1.8, 10);
        expect(seen[4]?.[0] ?? Number.NaN).toBeCloseTo(3.15, 10);
        expect(seen[4]?.[1] ?? Number.NaN).toBeCloseTo(-1.95, 10);
        expect(solver.getState().evaluations).toBe(5);
    });

    it('contraction rejected forces a shrink', async () => {
        // A +100 annulus (0.3 < r < 0.7 from the optimum) from
        // (0, 0): at step 18 the reflection and the contraction
        // both land in the wall, so the simplex shrinks toward
        // the best vertex — one reflection, one contraction, and
        // two shrink evaluations, 4 in the step. The last two
        // evaluated points are the shrink points (midpoints toward
        // the best vertex).
        const f = (x: number[]): number => {
            const r = Math.sqrt((x[0]! - 3) ** 2 + (x[1]! + 2) ** 2);
            return (x[0]! - 3) ** 2 + (x[1]! + 2) ** 2 + (r > 0.3 && r < 0.7 ? 100 : 0);
        };
        const seen: number[][] = [];
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: (x) => {
                seen.push([...x]);
                return { objective: f(x), violations: [] };
            },
            method: 'nelder-mead',
        });
        const deltas: number[] = [];
        let previous = solver.getState().evaluations;
        for (let i = 0; i < 18; i++) {
            await solver.step();
            const state = solver.getState();
            deltas.push(state.evaluations - previous);
            previous = state.evaluations;
        }
        expect(deltas[17]).toBe(4);
        const shrink = seen.slice(-2);
        expect(shrink[0]?.[0] ?? Number.NaN).toBeCloseTo(2.82149, 4);
        expect(shrink[0]?.[1] ?? Number.NaN).toBeCloseTo(-2.68026, 4);
        expect(shrink[1]?.[0] ?? Number.NaN).toBeCloseTo(2.93576, 4);
        expect(shrink[1]?.[1] ?? Number.NaN).toBeCloseTo(-2.68845, 4);
    });

    it('converged simplex advances an outer round and finishes optimal', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: QUAD_2D,
            method: 'nelder-mead',
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.iterations).toBe(210);
        expect(state.evaluations).toBe(427);
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(3, 3);
        expect(state.bestX[1] ?? Number.NaN).toBeCloseTo(-2, 3);
    });

    it('Nelder-Mead with a projector solves the 2-asset ratio', async () => {
        const project = (p: number[]): number[] => {
            const capped = p.map((v) => Math.min(0.6, Math.max(0, v)));
            const sum = capped.reduce((a, b) => a + b, 0);
            return sum <= 1 ? capped : capped.map((v) => v / sum);
        };
        const solver = await createSolver({
            goal: 'max',
            initial: [0.9, 0.1],
            lowerBounds: [0, 0],
            upperBounds: [null, null],
            evaluate: RATIO_2D_EVAL,
            project,
            method: 'nelder-mead',
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(0.42426, 3);
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(0.5, 2);
        expect(state.bestX[1] ?? Number.NaN).toBeCloseTo(0.5, 2);
        expect(state.iterations).toBe(61);
        expect(state.evaluations).toBe(111);
    });

    it('Nelder-Mead reports infeasible for a constant violation', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [0],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]) => ({ objective: (x - 3) ** 2, violations: [1] }),
            method: 'nelder-mead',
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('infeasible');
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(3, 6);
        expect(state.bestViolation).toBe(1);
        expect(state.iterations).toBe(158);
        expect(state.evaluations).toBe(342);
    });

    it('Nelder-Mead reports unbounded', async () => {
        const solver = await createSolver({
            goal: 'max',
            initial: [0],
            lowerBounds: [0],
            upperBounds: [null],
            evaluate: ([x = 0]) => ({ objective: x, violations: [] }),
            method: 'nelder-mead',
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('unbounded');
        expect(state.iterations).toBe(36);
        expect(state.evaluations).toBe(74);
    });

    it('Nelder-Mead cancel mid-step finishes on the NEXT step, not the current one', async () => {
        // nelderMeadStep does not check `cancelled` while it runs:
        // the step in progress completes (returns false) and only
        // the following step() sees the cancellation.
        let solverRef: Awaited<ReturnType<typeof createSolver>> | null = null;
        let calls = 0;
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: async ([x = 0, y = 0]) => {
                calls += 1;
                await new Promise((resolve) => setTimeout(resolve, 0));
                if (calls === 5) {
                    solverRef?.cancel();
                }
                return QUAD_2D([x, y]);
            },
            method: 'nelder-mead',
        });
        solverRef = solver;
        expect(await solver.step()).toBe(false);
        expect(solver.getState().status).toBe('running');
        expect(solver.getState().iterations).toBe(1);
        expect(await solver.step()).toBe(true);
        expect(solver.getState().status).toBe('cancelled');
        expect(solver.getState().evaluations).toBe(5);
    });

    it('Nelder-Mead capped at 1 iteration stays max-iterations (polish improves it)', async () => {
        // Unlike the 1-variable case, here the polish improves the
        // capped point meaningfully (0.55 vs the simplex best), so
        // the NM heuristic does not convert the run to optimal.
        const solver = await createSolver({
            goal: 'min',
            initial: [0, 0],
            lowerBounds: NO_BOUNDS,
            upperBounds: NO_BOUNDS,
            evaluate: QUAD_2D,
            method: 'nelder-mead',
            maxIterations: 1,
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('max-iterations');
        expect(state.iterations).toBe(1);
        expect(state.evaluations).toBe(253);
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(0.55125, 4);
    });

    it('Nelder-Mead survives non-finite objectives', async () => {
        const solver = await createSolver({
            goal: 'min',
            initial: [1],
            lowerBounds: [null],
            upperBounds: [null],
            evaluate: ([x = 0]) => ({
                objective: x < 0 ? null : (x - 2) ** 2,
                violations: [],
            }),
            method: 'nelder-mead',
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(2, 6);
        expect(state.iterations).toBe(94);
        expect(state.evaluations).toBe(198);
    });

    it('Nelder-Mead from a singular start solves the 2-asset ratio', async () => {
        const solver = await createSolver({
            goal: 'max',
            initial: [0, 0],
            lowerBounds: [0, 0],
            upperBounds: [null, null],
            evaluate: (w) => ({
                objective: ratio2(w),
                violations: [Math.max(0, w[0]! + w[1]! - 1)],
            }),
            method: 'nelder-mead',
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(0.42426, 3);
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(0.5, 2);
        expect(state.bestX[1] ?? Number.NaN).toBeCloseTo(0.5, 2);
        expect(state.iterations).toBe(224);
        expect(state.evaluations).toBe(435);
    });

    it('Nelder-Mead solves the 2-asset ratio end to end (polish finishes it)', async () => {
        const solver = await createSolver({
            goal: 'max',
            initial: [0.9, 0.1],
            lowerBounds: [0, 0],
            upperBounds: [null, null],
            evaluate: RATIO_2D_EVAL,
            method: 'nelder-mead',
        });
        await runToCompletion(solver);
        const state = solver.getState();
        expect(state.status).toBe('optimal');
        expect(state.bestObjective ?? Number.NaN).toBeCloseTo(0.42426, 3);
        expect(state.bestX[0] ?? Number.NaN).toBeCloseTo(0.5, 2);
        expect(state.bestX[1] ?? Number.NaN).toBeCloseTo(0.5, 2);
        expect(state.iterations).toBe(279);
        expect(state.evaluations).toBe(555);
    });
});

describe('numericalGradient', () => {
    it('uses a one-sided difference when only the plus side is finite', () => {
        const gradient = numericalGradient(
            ([x = 0]: number[]): number | null => (x < 0 ? null : x * x),
            [0],
            0,
            CONFIG.SOLVER_GRAD_STEP,
        );
        // (f(h) - f(0)) / h with h = 1e-6: exactly 1e-6.
        expect(gradient).toHaveLength(1);
        expect(gradient[0] ?? Number.NaN).toBeCloseTo(1e-6, 12);
    });

    it('uses a one-sided difference when only the minus side is finite', () => {
        const gradient = numericalGradient(
            ([x = 0]: number[]): number | null => (x > 0 ? null : x * x),
            [0],
            0,
            CONFIG.SOLVER_GRAD_STEP,
        );
        // (f(0) - f(-h)) / h: exactly -1e-6.
        expect(gradient).toHaveLength(1);
        expect(gradient[0] ?? Number.NaN).toBeCloseTo(-1e-6, 12);
    });

    it('returns 0 when neither side is finite', () => {
        expect(numericalGradient(() => null, [1, 2], null, CONFIG.SOLVER_GRAD_STEP)).toEqual([
            0, 0,
        ]);
        expect(
            numericalGradient(
                () => Number.POSITIVE_INFINITY,
                [1],
                0,
                CONFIG.SOLVER_GRAD_STEP,
            ),
        ).toEqual([0]);
        expect(
            numericalGradient(() => Number.NaN, [1], 0, CONFIG.SOLVER_GRAD_STEP),
        ).toEqual([0]);
    });

    it('ignores a null or non-finite base value when both sides are finite', () => {
        // Central differences do not need the base value at all.
        expect(
            numericalGradient(
                ([x = 0]: number[]): number | null => x * x,
                [2],
                null,
                CONFIG.SOLVER_GRAD_STEP,
            )[0] ?? Number.NaN,
        ).toBeCloseTo(4, 5);
        // But a one-sided fallback does need it: with a null base
        // (or an infinite one) and only the plus side finite, the
        // component is 0 — there is no anchor for the difference.
        expect(
            numericalGradient(
                ([x = 0]: number[]): number | null => (x < 0 ? null : x * x),
                [0],
                null,
                CONFIG.SOLVER_GRAD_STEP,
            ),
        ).toEqual([0]);
        expect(
            numericalGradient(
                ([x = 0]: number[]): number | null => (x < 0 ? null : x * x),
                [0],
                Number.POSITIVE_INFINITY,
                CONFIG.SOLVER_GRAD_STEP,
            ),
        ).toEqual([0]);
    });

    it('scales the step with |x| (h = step * max(|x|, 1))', () => {
        // At x = 1e6 the step is 1, so the central difference of
        // x^2 is exact; at x = 0 the step is 1e-6 and the
        // derivative is 0.
        expect(
            numericalGradient(
                ([x = 0]: number[]): number | null => x * x,
                [1e6],
                1e12,
                CONFIG.SOLVER_GRAD_STEP,
            )[0] ?? Number.NaN,
        ).toBe(2000000);
        expect(
            numericalGradient(
                ([x = 0]: number[]): number | null => x * x,
                [0],
                0,
                CONFIG.SOLVER_GRAD_STEP,
            )[0] ?? Number.NaN,
        ).toBe(0);
    });

    it('handles mixed magnitudes (and the small coordinate drowns in the large one)', () => {
        // f = x^2 + 3y^2 at (1e6, 0.5): the x-component is exact
        // (2e6), but the y-difference (±3e-6 around 0.75) is below
        // the double-precision resolution at magnitude 1e12
        // (~2.4e-4), so both y-probes round to the same value and
        // the y-component comes out 0. That is floating-point
        // swamping, not a gradient bug — and it is why the
        // engine's gradient works on the penalized value, whose
        // scale is bounded, rather than on raw objectives of
        // wildly different magnitudes.
        const gradient = numericalGradient(
            (x: number[]): number | null => (x[0] ?? 0) ** 2 + 3 * (x[1] ?? 0) ** 2,
            [1e6, 0.5],
            1e12 + 0.75,
            CONFIG.SOLVER_GRAD_STEP,
        );
        expect(gradient[0] ?? Number.NaN).toBe(2000000);
        expect(gradient[1]).toBe(0);
        // At ordinary magnitudes both components are exact.
        const ordinary = numericalGradient(
            (x: number[]): number | null => (x[0] ?? 0) ** 2 + 3 * (x[1] ?? 0) ** 2,
            [2, 3],
            4 + 27,
            CONFIG.SOLVER_GRAD_STEP,
        );
        expect(ordinary[0] ?? Number.NaN).toBeCloseTo(4, 5);
        expect(ordinary[1] ?? Number.NaN).toBeCloseTo(18, 5);
    });

    it('returns an empty gradient for an empty point', () => {
        expect(numericalGradient(() => 1, [], 1, CONFIG.SOLVER_GRAD_STEP)).toEqual([]);
    });
});
