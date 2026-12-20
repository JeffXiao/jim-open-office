# Open Sheet — Univer Sheets (Jim Open Office)

A static Vite + TypeScript app embedding the Univer Sheets editor. It opens
with a blank workbook — the user builds their own content. Part of the
Jim Open Office suite (see the repo root README); no Docs, no agent layer,
no paid Univer features, no server.

Live site: https://jeffxiao.github.io/jim-open-office/open-sheet/

## Run locally

```sh
npm install
npm run dev      # local development server
npm run build    # tsc + vite build -> dist/
npm run preview  # serve the production build locally
```

SheetJS is pinned to the publisher's 0.20.3 tarball from `cdn.sheetjs.com`.
The npm registry copy of `xlsx` is outdated; keep the lockfile's URL and
integrity hash when installing dependencies.

## Debug

- `npm run dev` serves the app with Vite HMR; open the printed URL in
  Chrome and use DevTools (Elements/Console/Network) as usual. Source
  maps are on in dev, so breakpoints land in the TypeScript sources.
- `window.__aiOffice` in the console is the test/debug handle (see
  "Test hook" below): `inspectCell('A1')`, `getSheetState()`,
  `listCfRules()`, and friends read live state without clicking.
- For a production-build check, `npm run build && npm run preview`, then
  hard-refresh (Cmd+Shift+R) — the preview serves `dist/` and a stale
  cache can make a landed fix look missing. Verify the served JS/CSS
  file itself when in doubt.
- The Playwright harnesses under `tests/verify*.mjs` (see "Testing")
  reproduce UI behaviour against a served build; run the one for the
  area you touched.

## What is in it

- A working Univer Sheets editor (create/edit cells, formulas with
  recalculation, bold and number formats, row/column sizing).
- A blank workbook on open (one empty sheet, "Sheet1"), every time:
  nothing is loaded from browser storage, and nothing is saved there
  either. The file is the only persistence — work that is not saved
  to a file is gone on reload (the legacy autosave database older
  builds wrote is deleted at startup).
- File > Save (.xlsx) saves everything via SheetJS: cells with
  formulas preserved so Excel recalculates, the current Solver
  parameters, and the named saved Solver models (see "Solver").
- Open accepts .xlsx and .xls files up to 50 MiB and restores all of
  that. The header shows the opened file's name (with extension)
  instead of the framework name; a blank workbook shows "Untitled".
- Conditional formatting (single-color highlight rules) — see
  "Conditional formatting" below.
- A Google Sheets-style app shell: title and account on the first header
  row, a menu bar (File / Edit / View / Insert / Format / Data / Tools /
  Help) on the second, then one slim icon toolbar row, the formula bar,
  and the grid. There is no ribbon tab strip: everything the old
  Home/Insert/Formulas/Data/View tabs held lives in the menu bar (with
  submenus — Paste special, Font, colour swatches, Borders, alignment,
  wrap, rotation, merge, Number format, Zoom, Function by category), and
  the frequent icons (conditional formatting, data bars, icon sets,
  freeze) sit on the toolbar row alongside the Home defaults. The
  Data Bar dropdown offers named colour presets (orange/blue/green/
  purple) and the Icon Set dropdown named styles (stars/traffic
  lights/arrows); both dropdowns work at any window width, including
  wide windows where the original ribbon copies would otherwise
  duplicate the curated icons. A few
  low-frequency defaults (Clear formatting, Shrink to fit, Text rotate,
  Increase/Decrease font size, Text wrap, Vertical align) are menu-only
  to make room. Original header icons keep their meaning. (Data > Split
  text to columns is deliberately absent: Univer 1.5.2 has the command
  but no dialog for choosing a delimiter, so a menu item could only
  guess one. Colour submenus carry preset swatches; the toolbar colour
  buttons keep Univer's full pickers.)
- An optional Sign in button (Google). Signing in is never required: the
  sheet works fully without it, and it does not gate anything. See
  "Sign-in (optional)" below.

## Sign-in (optional)

- The header has a Sign in button (top right). When a Google OAuth client ID is
  configured, Google's own "Sign in with Google" button renders there;
  otherwise the plain button explains that setup is needed.
- To enable it, paste the OAuth 2.0 client ID (Web application, Authorized
  JavaScript origin `https://jeffxiao.github.io`) into `GOOGLE_CLIENT_ID`
  in `src/config.ts`. No client secret is used or needed on a static site.
- Signing in only identifies the user (name, email, avatar from the Google
  ID token, whose issuer and expiry are checked in the browser). It does not
  lock the sheet and does not separate workbooks per user — the workbook
  lives only in the page and in files the user saves. A purely client-side gate cannot
  truly enforce access; real enforcement needs a backend, which Phase 1
  does not have.
- The identity lives in sessionStorage, so closing the tab signs the user
  out. Sign out clears it and tells Google not to sign the user back in
  automatically.

## Browser support

Baseline Widely available: any current Chrome, Edge, Firefox, or Safari.
Features newer than that get the fallback their Modern Web Guidance guide
prescribes; Origin Trial and volatile features are never adopted without an
explicit decision.

## Architecture

Modules split by concern, one state owner (`App`), frozen `CONFIG`,
event delegation in the shell, CSS classes (never `el.style.*`), real SVG
icons under `src/assets/icons/` — see `~/workspace/custom-skills/web-development/SKILL.md`.
Modern Web Guidance is consulted per UI pattern before building it; the
guides that shaped this shell are `app-menus`, `menu`, `toolbar`,
`dialog`, `light-dismiss-a-dialog`, and `css`. The `interactions-in-complex-layouts`
guide was checked and deliberately not applied: the grid is rendered by
Univer, not by our code.

| File | Job |
| --- | --- |
| `src/main.ts` | Entry: imports CSS, starts the App. |
| `src/app.ts` | The App — owns Univer, the workbook, and the shell. |
| `src/auth.ts` | Optional Google sign-in (GIS): token decoding, session, button. |
| `src/config.ts` | Frozen constants (ids, caps, status text). |
| `src/blank-workbook.ts` | Builds the blank workbook snapshot (pure data). |
| `src/exporter.ts` | Snapshot + Solver state → SheetJS .xlsx (formulas preserved). |
| `src/importer.ts` | Local .xlsx/.xls file → snapshot (the exporter's mirror). |
| `src/ui.ts` | Header shell, status live region, reset, open, and Solver dialogs. |
| `src/menu-bar.ts` | The menu bar: model as data, popover dropdowns and submenus, swatch grids, keyboard/hover behaviour. |
| `css/style.css` | Shell stylesheet (cascade layers, design tokens). |
| `src/solver/engine.ts` | Pure optimizer (gradient L-BFGS + penalty, Nelder-Mead fallback): no Univer dependency. |
| `src/solver/model.ts` | Sheet bridge: address parsing, trial writes, formula evaluation. |
| `src/solver/fast-eval.ts` | Fast trial evaluation from a frozen snapshot over the objective's dependency closure, with sheet fallback. |
| `src/solver/display.ts` | Throttle decision for cosmetic display write-back of the best point during a fast solve. |

## Test hook

`window.__aiOffice` exposes `{ setCell(address, value), getStatus(),
inspectCell(address), listSheets(), getColumnWidth(column),
selectCell(address), getSheetState() }` for the automated harness and
manual checks. It is a development hook, not a user feature.

## Testing

Two layers, each covering what the other cannot reach:

- `npm test` — unit tests (Vitest) in `tests/unit/`, no browser needed:
  the frozen config, the blank workbook (including a regression test that
  no Sharpe content can come back), the .xlsx exporter (cell types,
  formulas with cached values, number formats, column widths, used range,
  multiple sheets), the .xlsx importer (values, formulas, formats, column
  widths, multiple sheets, grid growth, an export→import round-trip,
  the saved Solver model in a file's defined names, and the chunked
  saved-models payload including hostile-input rejection),
  Google sign-in token decoding
  (valid, wrong-issuer, expired, and malformed tokens), and the Solver
  engine and address parsing (Rosenbrock and quadratic minima, a
  constrained optimum, bounds, infeasible and unbounded problems,
  max-iterations, cancellation, and a 19-variable ratio problem against
  its known answer). Conditional formatting adds 28 tests: every
  condition type (number, between, text, empty, date-is-today, custom
  formula, average, rank, duplicate/unique), range scoping, precedence
  (newest wins, `stopIfTrue` suppresses lower rules), live re-evaluation
  on edits, edit/delete rule, and a save/load round trip. Rule
  evaluation is partly asynchronous (formula-driven rules settle through
  the formula engine), so those tests poll for the expected verdict
  instead of asserting immediately after a change.
- `node tests/verify.mjs` — the served-build check (Playwright): the app
  boots in a real browser, the Univer sheet renders, formulas recalculate,
  Save (.xlsx) round-trips, a reload starts empty, and the reset dialog works.
  The browser parts the unit tests cannot reach — the Univer editor itself
  and the menu-bar/dialog shell — are covered here, not by fakes.
- `npx vite build --outDir dist-menu-bar && node tests/verify-menu-bar.mjs`
  — the menu bar and toolbar row in a real browser (its own port, 4177):
  no ribbon tab strip, structure, one tab stop, preview/hover/keyboard
  and submenu behaviour (including diagonal-hover and swatch-grid
  arrows), and every menu item clicked with its real effect asserted —
  clipboard and Paste special against the real clipboard, format painter,
  every font/size/swatch, borders, alignment, wrap, rotation, merge,
  number formats, zoom levels, fullscreen, every Insert > Function,
  Data Bar/Icon Set editors, the curated toolbar icons, freeze/gridlines,
  inserted rows/columns shifting values, Solver, About, Save, Open,
  New. The dist-menu-bar build deletes itself at the end of the run.
- `npx vite build --outDir dist-import && node tests/verify-import.mjs` —
  the Open flow in a real browser (its own port, 4174, so it never clashes
  with the main harness): picking a file asks for confirmation, Cancel
  leaves the workbook untouched, Confirm replaces it with the file's
  contents (values, a recalculated formula, a formatted cell), and a
  reload starts empty. Delete `dist-import/` afterwards — it is a
  verification artifact, not part of the project.
- `npx vite build --outDir dist-cf && node tests/verify-cf.mjs` —
  conditional formatting in a real browser (its own port, 4176): the
  Format button opens the rules panel, the panel's + opens the rule
  editor, the editor's fill-color button opens the preset-swatches
  palette with More Colors, a rule added through the test hook fills the
  matching cell, editing the rule flips the match, a reload starts
  empty, and deleting it clears the fill. Delete `dist-cf/` afterwards
  — it is a verification artifact, not part of the project.

## Conditional formatting

Google Sheets-style single-color rules, built on Univer's official
`@univerjs/sheets-conditional-formatting` and
`@univerjs/sheets-conditional-formatting-ui` plugins, pinned to the same
1.5.2 as the rest of the app. No custom rule engine: the plugins own
evaluation, the rules panel and rule editor, and live re-evaluation on
edits and recalculation.

Entry points: **Data > Conditional formatting** in the menu bar, the
**Conditional Formatting** icon on the toolbar row, **Insert > Data
Bar** / **Insert > Icon Set** (and their toolbar icons) for those rule
types, the **Conditional formatting…** row at the bottom of the
fill-color popup (toolbar's paint-bucket button), and the same row at
the bottom of the font-color popup (the 'A' button); each popup row
sits right after its popup's Reset row.
Each row is a child menu item merged under its color menu item — the
same mechanism Univer itself uses for each popup's Reset row — and it
opens the same rules panel the old toolbar button did. The toolbar button
itself was removed Nov 29 at Jeff's request ("inside the color popup").

Rule types (highlight-cell rules): number (greater/less/equal/not-equal,
between/not-between), text (contains, starts/ends with, equal,
not-equal, empty/not-empty), date is (today, yesterday, tomorrow, last
7 days, this/last/next week/month), top/bottom N and top/bottom N%,
above/below average, duplicate/unique values, and custom formula.
Color scales, data bars, and icon sets also ship with the plugin and
appear in the panel, but are a follow-up, not covered by the tests here.

Style picker: fill color (preset swatch palette plus More Colors, which
opens a native color input), font color, bold / italic / underline /
strikethrough, with a live preview. Two differences from Google Sheets
worth knowing: the palette has **no Reset entry** (clear the fill by
picking the white swatch or removing the style), and **text comparison
is case-sensitive** in 1.5.2 — "Apple" does not contain "app" — despite
the Univer docs page claiming case-insensitive matching.

Precedence: when several rules match a cell, the newest rule wins each
style property; a rule with **Stop If True** suppresses all lower rules.

Persistence: rules live in the workbook snapshot's `resources` for as
long as the workbook is open. Nothing is saved to the browser, so a
reload starts without them.

Export/import: **rules do not survive .xlsx export or import.** SheetJS
(Community Edition) has no conditional-formatting support, so the
exporter writes values, formulas, and cell styles only — verified by
exporting a workbook with a rule and grepping the unzipped .xlsx for
`<conditionalFormatting` (absent). A rule survives in the open
workbook but not in a saved file, and an imported file's rules are
not read.

Safety: custom-formula rules are evaluated by Univer's formula engine,
never by `eval` or `new Function` on user text. Rule ranges are clamped
to the sheet by the plugin when it evaluates, so a rule stored with a
range larger than the sheet cannot make evaluation loop over cells that
do not exist. The .xlsx importer does not parse conditional formatting
(SheetJS has no support for it), so no rule data enters the app from a
file; rules only come from the panel or the test hook.

Test hook: `window.__aiOffice` also exposes `{ listCfRules(),
addCfRule(rule), setCfRule(cfId, rule), deleteCfRule(cfId),
getCellCf(address) }` for the harness. The panel and editor are covered
by `tests/verify-cf.mjs`, not by fakes.

## Solver

A free, Excel-style Solver under Tools > Solver (no subscription). Set Objective,
Max / Min / Value Of, By Changing Variable Cells (one contiguous range),
constraints (cell or range, `>=` / `<=` / `=` against a number or a cell),
"Make Unconstrained Variables Non-Negative", and GRG Nonlinear as the
method (LP Simplex and Evolutionary are listed but not yet implemented).
For bounded browser work, a solve accepts at most 100 changing cells, 100
constraints, and 1,000 cells across constraint left sides. Changing cells
must be numeric constants or blank; formula cells and text/Boolean values
are rejected.
The dialog is modeless: it stays open while the sheet stays clickable,
selectable, and editable — while setting the problem up, while a solve
is running, and on the results view, so the solved values can be looked
at in the sheet before choosing Keep Solution or Restore Original Values.
Esc or the Close button dismisses it; dismissing after a solve keeps the
solution (the same as Keep Solution), while dismissing mid-solve cancels
the run and restores the original values. The Cancel button shown during
a solve only stops the run and restores the original values — the dialog
stays open with its parameters until Close (or Esc) dismisses it. The dialog remembers its
parameters when it closes — even without solving. Saving the file
(File > Save (.xlsx)) saves everything: a complete model travels as
Excel's own hidden `solver_*` defined names scoped to the tab active
at save time, so opening the saved file — here or in Excel — prefills
the dialog from them; a half-filled form travels in the saved-models
payload below instead, so it is not lost either. Saving while the
dialog is still open carries what is in the form right then.
Opening an .xlsx that carries a saved Excel Solver model (the
`solver_*` defined names, saved on any tab) prefills the dialog with
that model — objective, goal, changing cells, constraints,
non-negative, and method; a file without one clears the dialog.
Sheet targeting: parameters are unqualified addresses, so Solve
always runs on the tab active when it is clicked — never the tab the
model was typed, saved, or loaded from. Switching tabs and running
the Solver acts on the new tab; switching mid-solve does not
retarget the run.
The engine is a gradient-based optimizer (L-BFGS, the GRG path) with a
quadratic penalty for constraints, plus a sum-preserving transfer polish
for boundary optima; Nelder-Mead remains as a fallback path. The gradient
is numerical (central differences of the penalized objective, every probe
projected first), so it works for any objective formula, and it converges
in a handful of iterations where the simplex needed ~10,000 evaluations
in 19 variables. The engine runs stepwise so the UI stays responsive, with progress in the status
line and a Cancel button. Before any trial is written to the sheet it is
projected onto the feasible set the constraints describe — per-cell
bounds are clamped and a total (a `SUM` of the changing cells) is scaled
back to its cap — so the sheet never shows a trial breaking a rule the
projection can express (a total over 100%, a negative weight, a weight
over its cap). A constraint whose left side is a formula the projection
cannot read (for example a volatility cell) still relies on the penalty,
but the line search caps each trial to a 0.15 change per variable and
never accepts a step that makes feasibility worse, so such a constraint
stays near its limit mid-solve; the final answer respects it. Starting
from an infeasible point (for example weights whose volatility already
exceeds its cap) is handled by the penalty schedule: each penalty
round's inner search is capped (200 iterations while no feasible point
exists, 400 per round for the gradient method), so the penalty weight
keeps growing 10x per round until it pulls the search into the
feasible set, instead of the search grinding along the infeasible
ridge at a weak penalty for the whole iteration budget and wrongly
reporting "Infeasible". Trial evaluation has two paths. When the objective's dependency
closure uses only supported formula constructs (arithmetic,
comparisons, references including cross-sheet, and aggregate/matrix
functions such as `SUM`, `SUMPRODUCT`, `MMULT`, `TRANSPOSE`,
`AVERAGE`, `STDEV`), trials are evaluated from a frozen snapshot of
the workbook in JavaScript (`src/solver/fast-eval.ts`), following
only the cells the objective and constraints actually depend on.
That matters on a heavy workbook: Univer rescans every formula in
the workbook on each recalculation, so a sheet-backed evaluation on
a three-sheet portfolio file (10,165 formulas) measured ~2.8s even
though the objective depends on a few dozen cells, while the fast
path evaluates thousands of trials per second. The fast evaluator is
cross-checked against the sheet's settled values at the starting
point before it is trusted, and anything outside the supported set
(defined names, volatile functions such as `RAND`/`OFFSET`/
`INDIRECT`, lookup/text functions, whole-row/column references)
falls back to the sheet-backed path: the sheet bridge writes each
trial vector with one `setValues` call and waits for the sheet
recalculation to settle before reading the objective and constraint
sides — the only read that is correct when the objective is a
formula built on other formulas (a direct batch evaluation reads the
stale cached values of those precedents, so the solver saw a
constant objective and never changed the cells). Either way the
final solution and the restored originals are written through the
sheet, and progress reports the evaluation count as the solve runs,
not just once per engine slice. During a fast solve the changing
cells also move: the current best point is written back into them
every 2.5 seconds for display only (Jeff, Dec 19, 2026 — the
numbers used to change while running), throttled because each sheet
write triggers a whole-workbook recalculation; the write is never
read back, so it cannot affect the search, and Keep/Cancel still
write the exact final solution or originals over it. A solve that
finishes inside the first interval never display-writes at all. Because the fast path reads a
snapshot frozen at Solve time, edits to precedent cells during a
fast solve do not affect that run. Results show the objective before/after, iterations, and
status; Keep Solution leaves the new values, Restore Original Values
puts the pre-solve values back. When the objective barely improved,
the results also note that the starting values were already
(near-)optimal. Two caveats: edits to the changing or
objective cells during an active solve may be overwritten by the next
trial write, and Reset or Open during a solve cancels it first. v1
limits: one contiguous changing range, GRG-style only, no integer
constraints, and a 19-variable problem now solves in seconds — 3
iterations / 120 evaluations on the harness problems (the simplex
needed ~10,000 iterations / ~18,600 evaluations, about six minutes).
On the sheet-backed fallback each evaluation still waits for the
sheet recalculation, ~10ms on a small workbook and far more when the
workbook carries thousands of unrelated formulas; the fast path
above exists precisely for those workbooks.

### Saved Solver models

The top of the Solver dialog has a "Saved model" menu and a "Save
current as" row, for keeping several named setups with the workbook
— one per problem, for example. Type a name (for example "Sharpe")
and click Save to store the dialog's current parameters under it,
including a constraint typed but not yet added; saving under a name
that already exists overwrites it. Pick a name from the menu to load
that setup into every dialog field. Delete removes the selected
model. The menu resets to the placeholder each time the dialog opens
— it is a way to load a setup, not a display of what is currently in
the form. Saved models travel in the saved .xlsx file: Excel has no
place for named Solver models, so they ride as hidden defined names
(`opensheet_solver_state_*`) carrying chunked base64url JSON, bounded
and validated on import like any other file data. Opening the file
restores the list exactly; opening a file without them clears it.
Limits: at most 50 saved models, and a name is at most 100
characters (the oldest model is dropped when a save would exceed
50). Like the current parameters, a loaded model runs on whichever
tab is active when Solve is clicked.

## How the Solver works

In plain terms: you pick one objective cell to maximize, minimize, or
drive to a target value; you pick a range of variable cells it may
change; and you add constraints (for example, every weight at least
zero, and the total at most 100%). The Solver then searches for the
combination of variable values that gives the best objective without
breaking a constraint.

**The gradient strategy (the default engine).** The engine is a
gradient-based optimizer — GRG-style, using the L-BFGS method, the same
family Excel's GRG Nonlinear solver belongs to. It works like this:

1. **Measure the slope.** For each variable in turn, it nudges the
   value a tiny amount up and then down (a step of 0.000001) and reads
   how much the objective moves — that gives the slope (the gradient)
   in every direction at once. The slope has to be measured this way,
   by trying small changes, because the objective is a formula in the
   sheet, not a known equation the program can differentiate.
2. **Move everything together.** Instead of changing one cell at a
   time, it moves *all* the variables at once, in the uphill direction
   the slope points to. A line search then decides how far to step:
   it tries a step, and shortens it until the objective genuinely
   improves.
3. **Repeat until the improvements become tiny.** Each round re-measures
   the slope at the new point and steps again, until a step barely
   changes the objective — that means it has arrived.

L-BFGS improves on plain uphill climbing by remembering the last few
steps (five, in this build) and using them to pick a better direction
than the raw slope alone — roughly, it learns the shape of the hill as
it climbs, so it wastes fewer steps zig-zagging.

**Why a gradient method instead of Nelder-Mead.** The previous engine,
Nelder-Mead, is trial and error: it never measures the slope, so it
feels its way forward in thousands of tiny steps — in 19 variables it
needed about 10,000 iterations. The gradient method uses the slope, so
it walks straight at the answer and converges in tens of iterations.
Nelder-Mead is kept as a fallback path in the engine.

**Constraints.** Before any trial is written to the sheet, a projector
repairs it against every rule it can express: a weight below zero is
clamped to zero, a weight over its cap is clamped to the cap, and a
total over its cap is scaled back proportionally — so the sheet never
shows a trial breaking one of those rules, not even mid-solve. A
constraint the projector cannot read — one whose left side is a formula
rather than a plain total, such as a volatility cell — is handled by a
quadratic penalty instead: breaking it makes the objective look worse,
so the search steers away from it. The line search also caps each trial
to a 0.15 change per variable and never accepts a step that makes
feasibility worse. The final answer always respects every constraint,
and best-feasible tracking means the answer written back is always the
best *feasible* point found — never an infeasible one, even if the run
stopped at the iteration limit.

**The transfer polish.** A finishing step for when the optimum sits on
the sum boundary (the total exactly at its cap): it moves value between
pairs of variables while keeping the total fixed, squeezing out the
last improvement the main search cannot reach by stepping uphill.

**How much faster, in practice.** On the 19-variable test problem the
old engine took 10,000 iterations and about six minutes; the gradient
engine takes 3 iterations and 120 evaluations. On a real portfolio file
(maximize the Sharpe ratio from a zeroed start) the old engine took
about 5,060 iterations and 5.6 minutes; the gradient engine takes 31
iterations, 2,600 evaluations, and 134 seconds — and reaches the same
optimum (Sharpe 3.6605).

**Honest limits.** A gradient step is pricier than a single trial:
measuring the slope costs two evaluations per variable (one nudge up,
one down), so a 19-variable gradient costs 38 evaluations before the
step is even taken — the win comes from needing far fewer steps. A
formula-side constraint can in principle still read over its limit
mid-solve (the displacement cap makes it unlikely, and the final answer
always respects it). And the method assumes a smooth objective: it
climbs the slope it can measure, so a jagged or discontinuous formula
can mislead it where a trial-and-error method would keep feeling
around.

## Versions (pinned)

- `@univerjs/preset-sheets-core` **1.5.2** (exact), plus
  `@univerjs/presets` **1.5.2** for `createUniver`.
- `xlsx` (SheetJS) **0.18.5**.
- The formula engine runs on the main thread (no workerURL): the preset
  only uses a worker when one is given, and Phase 1 does not need one.
