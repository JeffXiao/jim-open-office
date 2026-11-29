# Open Sheet

A static Vite + TypeScript app embedding the Univer Sheets editor — the
Sheets part of the Jim Open Office suite. Blank workbook on open (one empty
"Sheet1"); the user builds their own content. No Docs, no agent layer, no
paid Univer features, no server.

## Scope

- Sheets POC only. The Performance Tracker and ETF workbook are out of scope
  without a separate go-ahead.
- No backend. The Python backend plan (FastAPI on Render + TiDB Cloud
  Starter, 10-page PDF delivered Nov 25, 2026) is parked; three decisions
  are pending from Jeff — free route vs VPS, TiDB card-on-file acceptable,
  Google OAuth now or email/password only. Do not build any of it until he
  decides.

## Source layout

- `src/` holds only `.ts` — 15 files: `app`, `auth`, `blank-workbook`,
  `conditional-formatting`, `config`, `exporter`, `importer`, `main`,
  `storage`, `ui`, plus `solver/` (`engine`, `format`, `model`, `params`,
  `results`). Tests: 14 files under `tests/` (13 unit tests + a fake
  IndexedDB stand-in).
- Styles live in `css/style.css` — NOT in `src/` (moved out Nov 29, 2026,
  at Jeff's word: ".css and .ts sit in the same folder? That doesn't look
  professional"). The import in `src/main.ts` is `../css/style.css`.
- Icons: `src/assets/icons/sprite.svg`, imported via `?url` in `main.ts`.
  `assetsInlineLimit: 0` in `vite.config.ts` so the sprite stays a real
  file — a data: URL cannot be referenced from `<use href="…#id">`.
- Follow the `web-development` skill for code structure: modules split by
  concern, one state owner (`App`), frozen `CONFIG`, event delegation in
  the shell, CSS classes (never `el.style.*`), real SVG icons.

## Build output layout: js/, css/, assets/ (Jeff's rule, Nov 29, 2026)

- A built app's emitted output is split by kind, never dumped into one
  folder: all JavaScript in `js/`, all CSS in `css/`, icons and other
  static assets in `assets/` (icons specifically under `assets/icons/`).
- `vite.config.ts` does it via `build.rollupOptions.output`:
  `entryFileNames`/`chunkFileNames` = `js/[name]-[hash].js`;
  `assetFileNames` routes `*.css` to `css/[name]-[hash][extname]` and
  everything else to `assets/[name]-[hash][extname]`. Never rearrange the
  output by hand afterwards — the HTML references the emitted paths.
- `base` is `/jim-open-office/open-sheet/` for GitHub Pages; the
  InfinityFree dist is built with `--base /open-sheet/`.
- A dependency change and its updated `package-lock.json` must go in the
  same commit, never split across two pushes (Nov 29 lesson — a Pages
  deploy failed fast on a lockfile mismatch).

## The app

- Toolbar: Open / Export .xlsx / Reset / Solver / Sign in — no Save button.
  Autosave to IndexedDB ~800ms after edits, plus a save on page hide.
- Sign-in is optional (Google; Jeff creates the OAuth client ID, pasted
  into `GOOGLE_CLIENT_ID` in `src/config.ts`). Signing in only identifies
  the user (name, email, avatar from the Google ID token, issuer and
  expiry checked in the browser); it is never required, gates nothing, and
  the identity lives in sessionStorage, so closing the tab signs out.
- Open `.xlsx`/`.xls` locally via SheetJS, up to 50 MiB (size cap checked
  *before* the file is read), nothing uploaded; the app confirms before
  replacing the workbook — Cancel leaves it untouched.
- Export `.xlsx` via SheetJS, formulas preserved so Excel recalculates.
  SheetJS is pinned to the publisher's 0.20.3 tarball from
  `cdn.sheetjs.com` — the npm registry copy of `xlsx` is outdated; keep
  the lockfile's URL and integrity hash.

## Solver

- A free, Excel-style Solver in the toolbar (no subscription), modeled on
  Jeff's "Portfolio Optimization2": maximize Sharpe, changing weights,
  weights >= 0, sum <= 1, volatility <= 0.2. Objective Max / Min / Value
  Of; By Changing Variable Cells (one contiguous range); constraints
  `>=` / `<=` / `=` against a number or a cell; "Make Unconstrained
  Variables Non-Negative"; GRG Nonlinear as the method (LP Simplex and
  Evolutionary are listed but not yet implemented).
- Engine: L-BFGS gradient (the GRG path) with a quadratic penalty for
  constraints, plus a sum-preserving transfer polish for boundary optima;
  Nelder-Mead remains as a fallback path. The gradient is numerical
  (central differences, step 0.000001), so it works for any objective
  formula. It converges in tens of iterations where the simplex needed
  ~10,000 evaluations in 19 variables.
- Every trial is projected onto the feasible set before it is written to
  the sheet — per-cell bounds clamped, a total (a `SUM` of the changing
  cells) scaled back to its cap — so the sheet never shows a trial
  breaking a rule the projection can express (a total over 100%, a
  negative weight, a weight over its cap). A constraint whose left side is
  a formula the projection cannot read (e.g. a volatility cell) relies on
  the penalty, but the line search caps each trial to a 0.15 change per
  variable and never accepts a step that makes feasibility worse, so such
  a constraint stays near its limit mid-solve; the final answer respects
  it. Best-feasible tracking means the answer written back is always the
  best *feasible* point found.
- Bounds (frozen config): at most 100 changing cells, 100 constraints,
  1,000 cells across constraint left sides. Changing cells must be numeric
  constants or blank; formula cells and text/Boolean values are rejected
  at validation.
- The dialog is modeless: it stays open while the sheet stays clickable,
  selectable, and editable — while setting the problem up, while a solve
  is running, and on the results view, so the solved values can be looked
  at before choosing Keep Solution or Restore Original Values. Esc or
  Close dismisses it; dismissing after a solve keeps the solution, while
  dismissing mid-solve cancels the run and restores the original values.
- Parameters persist and travel with the workbook: in the browser as a
  field on the saved IndexedDB record (`{snapshot, solverParams}`), and
  in an exported `.xlsx` as Excel's own hidden `solver_*` defined names —
  so opening the exported file, here or in Excel, prefills the dialog.
  Opening an `.xlsx` that carries a saved Excel Solver model prefills the
  dialog from it. Parameters persist ~800ms after the dialog closes (the
  autosave delay), so an immediate reload can still lose them.
- The Solve button visibly grays out mid-run (opacity 0.6, not-allowed
  cursor). Note: the *enabled* Solve button is white, not blue, in
  Chromium — the accent rule loses on specificity; fixing that is a
  separate one-line change and needs Jeff's call.
- Results show the objective before/after, iterations, and status; when
  the objective barely improved, the results note the starting values
  were already (near-)optimal.

## Conditional formatting (Nov 29, 2026)

- Built on Univer's official `@univerjs/sheets-conditional-formatting`
  and `@univerjs/sheets-conditional-formatting-ui` plugins, pinned to
  1.5.2 like the rest of the app. Single-color highlight rules; no custom
  rule engine — the plugins own evaluation, the rules panel and rule
  editor, and live re-evaluation on edits and recalculation.
- Entry points: the **Conditional formatting…** row at the bottom of the
  fill-color popup (paint-bucket button) and the same row at the bottom of
  the font-color popup (the 'A' button), each right after its popup's
  Reset row. The toolbar button itself was removed Nov 29 at Jeff's
  request ("inside the color popup"). The Data tab's **Manage Conditional
  Formatting** ribbon item is a third way in.
- Rule types (highlight-cell rules): number (greater/less/equal/
  not-equal, between/not-between), text (contains, starts/ends with,
  equal, not-equal, empty/not-empty), date is (today, yesterday,
  tomorrow, last 7 days, this/last/next week/month), top/bottom N and
  top/bottom N%, above/below average, duplicate/unique values, and
  custom formula. Style picker: fill color (preset swatches + More
  Colors, which opens a native color input), font color, bold / italic /
  underline / strikethrough, with a live preview.
- Precedence: when several rules match a cell, the newest rule wins each
  style property; a rule with **Stop If True** suppresses all lower rules.
- Persistence: rules live in the workbook snapshot's `resources`, so the
  IndexedDB autosave keeps them and a reload restores them.
- Limits (vs Google Sheets): text matching is case-sensitive in 1.5.2
  ("Apple" does not contain "app"); the fill palette has **no Reset**
  entry (clear the fill with the white swatch or remove the style);
  **rules do NOT survive .xlsx export or import** (SheetJS Community
  Edition has no conditional-formatting support); color scales, data
  bars, and icon sets ship with the plugin but are untested follow-ups.

## Verification before "done" (Jeff's standing rule, Nov 21, 2026)

- Run the project's tests automatically — no need to ask. For Open Sheet
  that means `npm test` (Vitest unit tests, currently 620 tests, 13
  files) and `npm run build` (tsc + Vite) in `open-sheet/`, plus the
  served-build Playwright harness (`tests/verify.mjs`) when the change
  touches the running app. `tests/verify-cf.mjs` covers conditional
  formatting and `tests/verify-import.mjs` covers the Open flow — each
  builds its own `dist-*` folder on its own port and deletes it
  afterwards. Report the result (e.g. "620 tests passing, build clean");
  never call work done with a failing or unrun suite.
- UI and CSS have no unit tests — that's fine, they're covered by the
  Playwright harnesses instead. But for any functionality, write as many
  test cases as possible: unit tests for the logic layer, harness checks
  for UI behaviour. And write as many code comments as possible so Jeff,
  reading the code as a human, can follow the logic behind it. Every
  change gets tests + comments before it's called done.
- Verify the served file, not just the browser: a browser can show a
  stale cached copy and make a landed fix look missing (happened twice —
  the Nov 22 settlement fix and the Nov 26 Register fix). If the served
  file has the fix but the page looks old, hard-refresh (Cmd+Shift+R)
  before concluding anything.

## Security review before "done" (mandatory hard gate, Nov 25/29, 2026)

- No change and no new development is complete until the
  `web-development` skill's vulnerability checklist has been walked
  against it — alongside tests + build + the served-build check.
  Bound all outside inputs (file size/type, counts from file data), cap
  user-controlled work (solver/render sizes), validate untrusted data at
  the boundary, check dependency provenance (pinned versions, lockfile
  integrity), no injection paths, no secrets in code, and confirm
  `.gitignore` covers local artifacts. Test fixtures use obviously fake
  data only — never Jeff's real name, email, or any personal identifier.
- Record limits and decisions in the README (the 50 MiB limit and solver
  bounds are documented there) so the next change inherits them instead
  of rediscovering them.
- For larger changes, offer Jeff an external review (he has OpenAI Codex)
  before calling the work done.

## Push and deploy

- Push gate (Jeff, Nov 29, 2026): before pushing to GitHub, tell Jeff the
  work is done and copy the code to the Mac folder first
  (`/Users/hongxiao/Documents/muse-ai-developments/jim-open-office/`);
  push only on his explicit go-ahead after that — never push as part of
  finishing the work.
- Push route: snapshot push via `/opt/hatch/bin/github push-files` with a
  NUL-delimited manifest + the sync record
  `~/workspace/github/jim-open-office.muse-github-snapshot-sync.json`.
  EXCLUDE `.github/**` from every push manifest — `deploy.yml` exists
  only in the mirror and on the Mac; GitHub Apps cannot push workflow
  files (403). `dist/` is gitignored and never pushed; `node_modules`
  never.
- GitHub Pages auto-deploys from CI on push to `main`: the workflow
  checks out the repo, runs `npm ci` + `npm run build` in `open-sheet/`
  (TypeScript is compiled to JavaScript in the runner — the repo stores
  only `.ts` source), assembles `_site/`, and deploys. The deploy builds
  fresh from source, so a config or layout change is picked up
  automatically once pushed.
- InfinityFree: `ftp-open-sheet.sh` lives under the `open-sheet/` folder
  on the Mac (not the suite root). It uploads the prebuilt
  `open-sheet-dist/` directly with put/mput per folder (js/, css/,
  assets/ — mirroring the build layout), no zip step, Keychain password,
  and a guard that exits if the dist folder is missing. Rebuild the dist
  from current source before deploying. Direct FTP from the VM does not
  work; uploads run only from Jeff's Mac.
- After any deploy, verify the served file itself (e.g. open the live
  CSS/JS URL and check the served `index.html`'s asset paths), not just
  the browser.

## Keep this skill in sync

- The canonical copy is `~/workspace/custom-skills/open_sheet/SKILL.md`;
  the repo copy is `open-sheet/skill/SKILL.md`. The two must be identical
  — sync the repo copy on every push that touches the skill, the same way
  the math-crossword skill is synced into its repo.

## Available connectors

- [GitHub](/opt/hatch/connectors/github/CONNECTOR.md) for pushing code to
  a repository and reading it back.

- Use `muse.connector_search` to find other connectors and
  `muse.skill_search` to find related skills.

- If nothing here fits, look on the web for a maintained API or MCP server
  and set it up with [Custom Connectors and MCPs](/opt/muse/skills/custom-connector-setup/SKILL.md), or build a custom connector.

## Alternatives for better results

- Offer Jeff an external review (he has OpenAI Codex) for larger changes
  before calling the work done.
- Offer to re-push to GitHub and re-deploy to InfinityFree after a change,
  so the live copies match the newest version.
