# Open PPT

Live site: https://jeffxiao.github.io/jim-open-office/open-ppt/

Open PPT is the presentation app in Jim Open Office, beside Open Sheet. It is a
web-based editor compatible with Microsoft PowerPoint files: create a deck,
open a local `.pptx` (also `.ppsx`, `.pptm`, `.potx`, and legacy `.ppt`),
edit slides with thumbnails and a PowerPoint-style ribbon, present fullscreen,
and download a `.pptx` that reopens in PowerPoint.

Presentations stay on the device. Open PPT has no backend, no account, no AI
panel, no collaboration, and no share/broadcast service in V1. The current
deck autosaves to IndexedDB in the browser and is restored on reload.

## How it works

- Host shell (`src/app.ts`): Open PPT header actions (New / Open /
  Download .pptx / Present), confirmation dialog, drag-and-drop, status line,
  and host-owned IndexedDB autosave.
- Editor engine: `pptx-vanilla-viewer` 4.14.1 (Apache-2.0), embedded with
  editing enabled. The vanilla binding was chosen over the React binding
  because Open PPT needs no framework and the package carries its own
  dependencies.
- Blank decks and test fixtures are generated with `ooxml-core` 2.19.0
  (`ooxml-core/pptx`), the same core version the viewer depends on, so New,
  Open, restore, autosave, and download all share one bytes-plus-name path.
- Engine recovery autosave is disabled; the host owns the single autosave
  record, so restore is deterministic and never races a recovery prompt.
- Attribution for the engine is preserved in `NOTICE` (Apache-2.0 Section
  4(d), including its bundled MPL-2.0 font-decompressor note).

## Compatibility and limits

"PowerPoint-compatible" means real `.pptx` round-tripping, verified by the
harness (open → edit → download → reopen). It is not a guarantee of 100%
fidelity for every PowerPoint feature. In particular, verify real decks that
use complex animations/transitions, SmartArt, embedded OLE objects, macros,
unusual themes/fonts, or password protection before relying on Open PPT as
their only editor. Macros are never executed. PDF/PNG export is available
through the editor's File > Export UI; V1 verification covers the `.pptx`
path, present mode, and local autosave.

Security limits (enforced in `src/config.ts`, `src/files.ts`, and
`src/viewer.ts`):

- 50 MiB maximum input file, checked from `File.size` before reading bytes.
- Extension allowlist plus container magic checks (ZIP for the `.pptx`
  family, OLE for legacy `.ppt`) before the engine parses anything.
- Engine load limits: 200 MiB maximum uncompressed size, 4,096 ZIP entries,
  500 slides, 50,000 shapes.
- Google Fonts fallback off and external linked content off, so a deck
  cannot make the browser fetch remote fonts, pictures, or media.
- AI, collaboration, share, and broadcast entry points disabled/hidden.
- IndexedDB autosave records are validated on restore (ZIP magic, size cap,
  file-name cap, sane timestamp) before use.
- File names and errors render with `textContent`, never `innerHTML`.

## Run locally

Prerequisites: Node.js 22 or newer and npm.

```sh
cd open-ppt
npm ci --legacy-peer-deps
npm run dev
```

Open the URL Vite prints (the app is served under
`/jim-open-office/open-ppt/`). For the production build and checks:

```sh
npm test          # unit tests: 78 passing
npm run build     # TypeScript + Vite production build into dist/
npm run verify    # Playwright harness against the served build: 30/30 checks
npm run preview   # serve the production build locally
```

`npm run verify` needs a prior `npm run build`; it generates its own sample
deck under `tests/downloads/` (ignored by git) and downloads the edited deck
there to reopen and verify it. No personal files are used.

Note on installs: use `npm ci --legacy-peer-deps` because
`pptx-vanilla-viewer` declares optional AI/collaboration peers that Open PPT
deliberately does not install, and npm's strict peer resolver crashes on that
graph. The GitHub Pages workflow uses the same flag. Direct dependencies are
pinned to exact versions and the lockfile carries registry URLs and integrity
hashes.

## Debug

- Unit logic: `npm test` runs the Vitest suite headlessly. Run one file with
  `npx vitest run tests/unit/files.test.ts`.
- Served build: `npm run build && npm run verify` prints each harness check;
  it also writes `tests/openppt-verify.png` (ignored by git) for a visual
  check of the final state.
- Browser: run `npm run dev`, open the printed URL, press F12, and use the
  Console for errors. Set breakpoints in the `src/` modules from the Sources
  panel (Vite serves source maps in dev). The host state owner is
  `src/state.ts`; engine options and privacy switches live in
  `src/viewer.ts`; file validation lives in `src/files.ts`.
- Autosave inspection: DevTools → Application → IndexedDB → `open-ppt` →
  `presentations` → `current-presentation`. Deleting that record makes the
  next load start from a blank deck.

## Browser support

Open PPT targets modern desktop browsers with IndexedDB, the File API, and
native `<dialog>` support (current Chrome, Edge, Firefox, and Safari). The
confirmation dialog uses `closedby="any"` as progressive enhancement; where
unsupported, Esc still dismisses it and the safe Cancel action is focused.
