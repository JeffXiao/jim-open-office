/**
 * App-wide constants. One frozen object; no magic numbers anywhere else.
 * See the web-development skill: "Constants: name every number".
 */

export const CONFIG = Object.freeze({
    /**
     * The app's own version, shown in the footer (bottom right) as
     * "v2.312". Bump it on each release so a screenshot or a bug report
     * pins down exactly which build is running. It is separate from
     * UNIVER_VERSION below, which is the Univer library's version.
     */
    APP_VERSION: '2.312',
    /** Univer packages are pinned to this exact version (see package.json). */
    UNIVER_VERSION: '1.5.2',
    /** DOM id of the element the Univer editor mounts into. */
    UNIVER_CONTAINER_ID: 'univer-container',
    /**
     * Legacy IndexedDB database name. The app no longer saves anything
     * to the browser (Jeff, Dec 19, 2026: the file is the persistence,
     * and the site always starts empty) — this name survives only so
     * startup can delete the stale autosave record older builds left
     * behind, instead of leaving private sheet data in the browser.
     */
    IDB_DB_NAME: 'jim-open-office',
    /** Workbook and sheet ids (stable across save / reload). */
    WORKBOOK_ID: 'open-sheet-workbook',
    WORKBOOK_NAME: 'Untitled',
    /**
     * Longest opened-file name shown in the header. File names come
     * from the operating system (255 bytes is the usual per-name
     * limit); a longer name is truncated for display, never trusted
     * as markup (the header writes it with textContent).
     */
    WORKBOOK_MAX_FILE_NAME_LENGTH: 255,
    SHEET_ID: 'sheet-1',
    SHEET_NAME: 'Sheet1',
    /** Solver (gradient L-BFGS + quadratic penalty, Nelder-Mead fallback) tuning. */
    /**
     * Hard cap on gradient-method iterations. Bounds the worst-case solve
     * time — every iteration costs sheet evaluations — so a pathological
     * problem ends instead of grinding. The value is pinned by tests;
     * no tighter justification is recorded.
     */
    SOLVER_MAX_ITERATIONS: 10000,
    /**
     * Gradient-method convergence tolerance (the default for the
     * engine's tolerance option). The value is pinned by tests; no
     * tighter justification is recorded.
     */
    SOLVER_TOLERANCE: 1e-6,
    /**
     * Gradient method (the GRG path): central-difference step, as a
     * fraction of max(|x|, 1) per coordinate — small enough that the
     * truncation error is negligible, large enough that the sheet's
     * double-precision values still move measurably over the step.
     * 1e-6 (not 1e-5): the one-sided differences the projected
     * gradient needs carry an O(h) error, and that error must stay
     * below the residual tolerance below.
     */
    SOLVER_GRAD_STEP: 1e-6,
    /**
     * Gradient-method convergence: the projected gradient is
     * (near-)stationary when ||x - P(x - g)|| is below this, relative
     * to 1 + |F| — P is the projector-plus-clamp, so a boundary
     * optimum counts as stationary even though the raw gradient
     * points out of the feasible set there. (No projector only: with
     * a projector the KKT residual below is used instead — the
     * rescaling projector makes the mapping measure the wrong thing,
     * see gradientAt.)
     */
    SOLVER_GRAD_TOLERANCE: 1e-6,
    /**
     * Projected-gradient convergence: the KKT residual (the largest
     * directional derivative along a feasible direction, plus the
     * radial one) must be below this, relative to 1 + |F|. Looser
     * than the mapping tolerance because the one-sided differences
     * behind it carry an O(h) error (~2e-6 at the step above).
     */
    SOLVER_GRAD_RESIDUAL_TOLERANCE: 1e-5,
    /** L-BFGS memory: how many (s, y) curvature pairs are kept. */
    SOLVER_LBFGS_MEMORY: 5,
    /**
     * Armijo backtracking line search: halvings, then doublings. The
     * trial cap bounds how long one search step may hunt; the expansion
     * cap bounds how far a successful step may double; C1 is the
     * sufficient-decrease fraction a trial must achieve to be accepted.
     * The values are pinned by tests; no tighter justification is recorded.
     */
    SOLVER_LINE_SEARCH_MAX_TRIALS: 20,
    SOLVER_LINE_SEARCH_MAX_EXPANSIONS: 10,
    SOLVER_LINE_SEARCH_C1: 1e-4,
    /**
     * Line search: largest change any single variable may make in
     * one evaluated trial. A huge jump (the gradient norm can be
     * ~14) clamps to a concentrated allocation whose formula-side
     * constraint (e.g. volatility) spikes far past its cap in the
     * sheet while the trial is being evaluated — even though the
     * trial is rejected and the final answer is feasible. Capping
     * the displacement keeps every evaluated trial near the current
     * point; the search still moves up to this far per iteration,
     * so convergence stays fast.
     */
    SOLVER_LINE_SEARCH_MAX_STEP: 0.15,
    /**
     * Stagnation stop: simplex iterations without a meaningful
     * improvement to the best feasible point before the solve is
     * treated as converged. On a flat 19-variable portfolio problem
     * the best is found early (step ~60) and the simplex then grinds
     * ~9940 iterations without improving it; the stop ends that run
     * at ~5060 iterations with the same answer. The limit must exceed
     * the longest improvement gap in the test problems (3528 steps on
     * the 19-variable ratio problem, which improves late), so it is
     * set well above that gap and well below the observed grind.
     */
    SOLVER_STAGNATION_LIMIT: 5000,
    /**
     * Feasibility threshold: a constraint violation at or below this
     * counts as feasible, and a variable within this of a bound counts
     * as sitting on it. The value is pinned by tests; no tighter
     * justification is recorded.
     */
    SOLVER_FEASIBILITY_TOLERANCE: 1e-6,
    /**
     * Feasibility projection: rounds of alternating cell-rule and
     * sum-rule passes when repairing a trial point (see
     * buildProjector in src/solver/model.ts). One round suffices when
     * the rules agree, as they do for a portfolio (non-negative
     * weights, total capped); the extra rounds settle the cases where
     * clamping and scaling pull against each other.
     */
    SOLVER_PROJECTION_ROUNDS: 3,
    /**
     * Quadratic-penalty schedule: the starting penalty weight, the factor
     * it is multiplied by each outer round, and the cap on outer rounds.
     * Raising the weight pulls the penalized optimum back toward the
     * feasible set; the round cap bounds the total work. The values are
     * pinned by tests; no tighter justification is recorded.
     */
    SOLVER_INITIAL_PENALTY: 1,
    SOLVER_PENALTY_GROWTH: 10,
    SOLVER_MAX_OUTER_ROUNDS: 8,
    /**
     * Inner-iteration cap per penalty round while no feasible point
     * has been found yet. The penalty method only needs each inner
     * search solved approximately — the outer rounds (rho growing
     * 10x) are what pull the search into the feasible set. Without
     * a cap, an infeasible start can burn the whole iteration
     * budget in round 0: with rho = 1 and a small violation (say
     * volatility 22.4% against a 20% cap, violation 0.024), the
     * squared-penalty gradient is ~2*rho*violation = 0.05x the
     * constraint gradient — negligible next to the objective
     * gradient — so the search improves the objective along the
     * infeasible ridge, the violation shrinks only asymptotically
     * (measured on Jeff's 2 Year Sharpe model Dec 19, 2026:
     * 10,000 iterations / 579,938 evaluations ending at violation
     * 0.00048, never feasible, reported "Infeasible"), and the
     * residual/stall tests that advance the outer round never
     * fire because every step still improves a little. Capping
     * the infeasible inner search forces rho to grow; at rho =
     * 100-1000 the penalty gradient dominates and the search
     * crosses into feasibility. The cap applies only until the
     * first feasible point exists, so feasible-start solves (the
     * common case) run their inner search to convergence exactly
     * as before. 200 iterations is far more than an approximate
     * inner solve needs (L-BFGS converges in tens of iterations
     * on these problems) and bounds the infeasible phase to
     * 8 rounds * 200 = 1,600 iterations worst case.
     */
    SOLVER_INFEASIBLE_INNER_ITERATION_LIMIT: 200,
    /**
     * Inner-iteration cap per penalty round for the gradient
     * method, feasible or not. Same reasoning as the infeasible
     * cap above, one level up: the penalty method needs only
     * approximate inner solves, and an uncapped gradient search
     * on a plateau keeps accepting microscopic steps — the
     * residual never reaches its threshold and the stagnation
     * stop (5,000 iterations) fires only near the end. Measured
     * on Jeff's Half Year Sharpe model Dec 19, 2026: best
     * objective found by ~3,000 iterations, then ~4,800 more
     * iterations / ~260,000 evaluations with no improvement at
     * all. Capping each round at 400 gradient iterations bounds
     * the whole solve at 8 rounds * 400 = 3,200 iterations plus
     * polish, and the restart-from-best between rounds loses
     * little: L-BFGS re-converges in tens of iterations, and the
     * best feasible point is retained across rounds regardless.
     * Nelder-Mead is exempt: its test problems legitimately
     * improve after gaps of thousands of simplex steps, and the
     * stagnation stop already bounds it.
     */
    SOLVER_GRADIENT_ROUND_ITERATION_LIMIT: 400,
    /**
     * Outer rounds before the "no improvement" polish may end a
     * solve, when there is no projector. The penalty method needs
     * several rounds before the feasible optimum can win: while rho
     * is still small the penalized optimum sits outside the
     * feasible set, so bestFeasible does not move for a round or
     * two — that is normal progress, not convergence, and polishing
     * then would end the solve before the penalty has pulled the
     * search back to feasibility. With a projector every point is
     * feasible, so this guard does not apply.
     */
    SOLVER_MIN_OUTER_ROUNDS_BEFORE_POLISH: 4,
    /**
     * Recalculation settle: how many ticks the sheet-backed model waits
     * for a written cell's formula to recalculate before accepting the
     * value (Univer recalculates asynchronously, so a read too soon
     * returns the stale value). The value is pinned by tests; no
     * tighter justification is recorded.
     */
    SOLVER_SETTLE_ATTEMPTS: 10,
    /**
     * Fast trial evaluation (src/solver/fast-eval.ts): bounds on the
     * objective's dependency closure. The closure walk and every
     * evaluation must stay cheap and bounded even for a hostile
     * workbook, so a closure past these limits falls back to the
     * sheet-backed evaluation instead of being evaluated in
     * JavaScript. The limits are far above a real portfolio model
     * (Jeff's closure is a few thousand cells) and far below anything
     * that could stall a solve.
     */
    SOLVER_FAST_MAX_CLOSURE_CELLS: 20000,
    SOLVER_FAST_MAX_RANGE_CELLS: 100000,
    SOLVER_FAST_MAX_PRECEDENT_VISITS: 500000,
    /**
     * Progress line during a solve: minimum milliseconds between
     * evaluation-count updates, so a fast solve does not spend its
     * time repainting the dialog while a slow (sheet-backed) solve
     * still reports every evaluation.
     */
    SOLVER_PROGRESS_MIN_INTERVAL_MS: 100,
    /**
     * Display write-back during a fast solve (Jeff, Dec 19, 2026: the
     * changing-cell numbers used to move while running): minimum
     * milliseconds between cosmetic writes of the current best point
     * into the changing cells. Each write triggers a whole-workbook
     * recalculation (measured ~1.2–2.8s on Jeff's three-sheet
     * portfolio file; a display write blocks the engine ~1.4s there),
     * so the interval is what keeps the display from eating the fast
     * path's speedup. Measured headless on that file, Half Year
     * Sharpe (64,904 evaluations): no display writes ~8s of engine
     * time at ~7,900 evaluations/sec; 1.5s interval 16.1s total;
     * 2.5s interval 14.6s with the cells visibly moving every few
     * seconds; 4s interval 13.2s. 2.5s is the compromise Jeff asked
     * for — movement he can see, still far faster than the
     * sheet-backed path. Pinned by tests.
     */
    SOLVER_DISPLAY_WRITE_INTERVAL_MS: 2500,
    /**
     * Transfer polish: the evaluation budget for the whole polish phase,
     * and how many variable pairs are refined per polish step. Both cap
     * the polish work so it ends promptly once the optimum is found.
     * The values are pinned by tests; no tighter justification is recorded.
     */
    SOLVER_POLISH_MAX_EVALUATIONS: 6000,
    SOLVER_POLISH_PAIRS_PER_STEP: 10,
    /**
     * Transfer polish: stop refining once the transfer step falls
     * below this. A transfer of this size moves the objective by
     * ~1e-4 at most (the directional derivatives near an optimum
     * are < 1), and leaves the weights within ~1e-3 of the optimum
     * — inside the answer tolerance — while refining to the 1e-6
     * solver tolerance would cost ~10 extra full sweeps after the
     * optimum is already found, for nothing.
     */
    SOLVER_POLISH_STEP_FLOOR: 2.5e-4,
    /**
     * Simplex / polish step sizes: a new trial vertex moves a variable by
     * this fraction of its current magnitude, or by the fallback when
     * the variable is zero (a fraction of zero would never move). The
     * values are pinned by tests; no tighter justification is recorded.
     */
    SOLVER_STEP_FRACTION: 0.1,
    SOLVER_STEP_FALLBACK: 0.1,
    /**
     * UI responsiveness: how many engine steps run per slice before the
     * app yields back to the browser, so a long solve stays cancellable
     * and the page stays interactive. The value is pinned by tests; no
     * tighter justification is recorded.
     */
    SOLVER_STEPS_PER_SLICE: 10,
    /**
     * Objective sentinels: the value a non-finite or unusable evaluation
     * is replaced with (large enough that it can never win, small enough
     * to stay finite in arithmetic), the violation recorded for a cell
     * that cannot be read at all, and the objective magnitude that counts
     * as unbounded. The values are pinned by tests; no tighter
     * justification is recorded.
     */
    SOLVER_NON_FINITE_PENALTY: 1e15,
    SOLVER_MAX_VIOLATION: 1e6,
    SOLVER_UNBOUNDED_VALUE: 1e10,
    /**
     * Nelder-Mead simplex coefficients — the textbook defaults: reflect
     * across the centroid, expand twice as far on a good reflection,
     * contract and shrink by half. The values are pinned by tests.
     */
    SOLVER_NM_REFLECTION: 1,
    SOLVER_NM_EXPANSION: 2,
    SOLVER_NM_CONTRACTION: 0.5,
    SOLVER_NM_SHRINK: 0.5,
    /** Sheet limits (Excel-compatible): columns A–XFD, rows 1–1048576. */
    SOLVER_MAX_COLUMNS: 16384,
    SOLVER_MAX_ROWS: 1048576,
    /** Saved file name (File > Save (.xlsx)). */
    EXPORT_FILE_NAME: 'workbook.xlsx',
    /** File types the Open picker accepts. */
    OPEN_ACCEPT: '.xlsx,.xls',
    /** Refuse very large uploads before allocating their contents in memory. */
    OPEN_MAX_FILE_BYTES: 50 * 1024 * 1024,
    /** Keep sheet-backed numerical solving responsive and bounded. */
    SOLVER_MAX_VARIABLES: 100,
    SOLVER_MAX_CONSTRAINTS: 100,
    SOLVER_MAX_CONSTRAINT_CELLS: 1000,
    /**
     * Saved Solver models (the dialog's "Saved model" menu): at most this
     * many named setups are kept with the workbook. The cap bounds the
     * file payload and keeps the menu usable; the oldest model is
     * dropped when a save would exceed it. Pinned by tests.
     */
    SOLVER_MAX_SAVED_MODELS: 50,
    /**
     * Saved Solver models: a name is at most this many characters. The
     * dialog sets the input's maxlength from it, and names longer than
     * this in a file are dropped on import. Pinned by tests.
     */
    SOLVER_MAX_SAVED_NAME_LENGTH: 100,
    /**
     * Longest Solver parameter string (objective, changing range, or one
     * constraint side) accepted from a file. Real entries are cell
     * addresses, ranges, and numbers — tens of characters — so anything
     * longer is corrupt or hostile and the entry is dropped. The cap is
     * what bounds the saved-models payload a file can make us decode.
     */
    SOLVER_MAX_PARAM_TEXT_LENGTH: 256,
    /** Longest Value Of target text accepted from a file (a number). */
    SOLVER_MAX_TARGET_TEXT_LENGTH: 64,
    /**
     * Saved Solver models travel in the .xlsx as hidden defined names
     * carrying chunked base64url JSON (see src/solver/saved.ts). One
     * chunk per name: 512 characters keeps every name's formula short
     * enough for Excel, and at most 512 chunks (256 Ki characters,
     * ~192 KiB of JSON) bounds what a hostile file can make the
     * importer decode. Fifty realistic models are a few tens of KiB,
     * so the cap is headroom, not a practical limit.
     */
    SOLVER_STATE_CHUNK_CHARS: 512,
    SOLVER_STATE_MAX_CHUNKS: 512,
    /**
     * Google sign-in (optional). Paste the OAuth 2.0 client ID here
     * (ends in .apps.googleusercontent.com; Authorized JavaScript origin
     * https://jeffxiao.github.io). Empty means sign-in is not configured
     * yet: the Sign in button stays, but explains that setup is needed.
     * The sheet works fully without signing in either way.
     */
    GOOGLE_CLIENT_ID: '',
    /** sessionStorage key for the signed-in identity (cleared on sign-out). */
    AUTH_STORAGE_KEY: 'open-sheet-auth',
    /** How long to wait for the Google sign-in script to load, in ms. */
    GIS_WAIT_TIMEOUT_MS: 5000,
    /** Poll interval while waiting for the Google sign-in script, in ms. */
    GIS_POLL_INTERVAL_MS: 100,
    /**
     * Format > Number format builds one value object per selected cell
     * (Univer's command takes explicit cells, not "the selection"), so
     * the selection is capped: over this many cells the menu refuses
     * with a status message instead of hanging the tab building
     * millions of objects for a whole-sheet selection.
     */
    NUMBER_FORMAT_MAX_CELLS: 100000,
    /** Status messages. */
    STATUS_LOADING: 'Loading…',
    STATUS_READY: 'Ready — blank workbook.',
    STATUS_EXPORTED: 'Saved workbook.xlsx.',
    STATUS_EXPORT_FAILED: 'Save failed — see the browser console.',
    STATUS_RESET: 'Workbook reset to a blank sheet.',
    STATUS_OPEN_FAILED: 'Couldn’t open that file — it may not be a valid spreadsheet file.',
    STATUS_OPEN_TOO_LARGE: 'That spreadsheet is over the 50 MiB import limit.',
    STATUS_SIGN_IN_NOT_SET_UP:
        'Google sign-in isn’t set up yet — add a client ID to use it.',
    STATUS_SIGN_IN_UNAVAILABLE:
        'Google sign-in couldn’t load — check your connection, or keep working without signing in.',
    STATUS_SIGN_IN_FAILED:
        'Google sign-in didn’t work — try again or keep working without signing in.',
    STATUS_SIGNED_OUT: 'Signed out — your workbook is unchanged.',
    STATUS_SOLVER_INVALID: 'Solver parameters are not valid — check the dialog.',
    STATUS_SOLVER_CANCELLED: 'Solver cancelled — original values restored.',
    STATUS_SOLVER_INFEASIBLE:
        'Solver could not find a feasible solution — original values restored.',
    STATUS_SOLVER_RESTORED: 'Solver solution discarded — original values restored.',
    /** A menu-bar Univer command threw instead of running. */
    STATUS_MENU_COMMAND_FAILED: 'That menu command could not run — see the browser console.',
    /** Conditional formatting: the rules panel could not be opened. */
    STATUS_CF_OPEN_FAILED:
        'Conditional formatting could not open — see the browser console.',
    /** Format > Number format: selection over NUMBER_FORMAT_MAX_CELLS. */
    STATUS_NUMBER_FORMAT_TOO_LARGE:
        'That selection is too large to number-format at once — select fewer cells.',
});
