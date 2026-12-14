# Open Word

Live site: https://jeffxiao.github.io/jim-open-office/open-word/

Open Word is the word-processor app in Jim Open Office, beside Open Sheet
and Open PPT. It is a web-based editor compatible with Microsoft Word
files: create a document, open a local `.docx`, edit it with a
Word-style formatting toolbar (styles, lists, tables, images, links,
comments, tracked changes), and download a `.docx` that reopens in
Microsoft Word.

Documents stay on the device. Open Word has no backend, no account, no
AI panel, no collaboration, and no share service in V1. The current
document autosaves to IndexedDB in the browser and is restored on
reload.

## License

Open Word is licensed under **AGPL-3.0** (see `LICENSE`), because it is
built on the SuperDoc DOCX editor, which is AGPL-3.0. The corresponding
source code is this repository (`open-word/` folder); attribution and
the SuperDoc source link are in `NOTICE`. This licensing applies to
Open Word only — the rest of Jim Open Office keeps its own licensing.

## How it works

- Host shell (`src/app.ts`): Open Word header actions (New / Open /
  Download .docx), confirmation dialog, drag-and-drop, status line,
  page count, and host-owned IndexedDB autosave. Replacing a document
  destroys and remounts the editor, keeping the previous document's
  bytes so a failed load rolls back instead of losing work.
- Editor engine: `superdoc` 2.40.0 (AGPL-3.0), pinned exactly. SuperDoc
  reads, edits, and writes the DOCX Office Open XML package directly —
  no HTML conversion step — so comments, tracked changes, tables,
  headers, and footers stay Word structures. `yjs` 13.6.33 is pinned as
  a direct dependency because SuperDoc declares it as a non-optional
  peer and its comment-dialog chunk imports it at bundle time.
- Engine options and privacy switches live in `src/editor.ts`, in one
  place. In particular, SuperDoc's document-open **telemetry is enabled
  by default** in 2.40.0; Open Word passes `telemetry: { enabled:
  false }`. Collaboration, the AI module, proofing providers, image
  upload handling, and font packs are all omitted, so inserted images
  embed in the document and text renders with system fonts.
- File-boundary validation lives in `src/files.ts`, including a scan of
  the ZIP central directory before the engine parses anything.
- Autosave is host-owned: edits mark the document dirty and schedule a
  debounced export to IndexedDB; restore validates the record with the
  same checks as a picked file.

## Compatibility and limits

"Word-compatible" means real `.docx` round-tripping, verified by the
harness (open → edit → download → reopen, with heading/bold/list
formatting preserved). It is not a guarantee of 100% fidelity for every
Word feature. In particular, verify real documents that use complex
fields, SmartArt, embedded OLE objects, unusual themes/fonts, or
password protection before relying on Open Word as their only editor.
Legacy binary `.doc` and macro-enabled `.docm` are out of V1; macros
are never executed. PDF export is not part of V1.

Security limits (enforced in `src/config.ts`, `src/files.ts`, and
`src/editor.ts`):

- 50 MiB maximum input file, checked from `File.size` before reading
  bytes.
- `.docx` extension allowlist plus ZIP magic check before the engine
  parses anything.
- ZIP central-directory scan at the boundary: at most 4,096 entries,
  at most 200 MiB claimed uncompressed size (zip-bomb guard), entry
  names capped at 512 bytes, encrypted entries and ZIP64 packaging
  rejected, and the required Word parts (`[Content_Types].xml`,
  `word/document.xml`) must be present.
- SuperDoc telemetry disabled; no collaboration, AI, proofing, image
  upload, or font-pack network paths are configured. The harness
  asserts zero external requests.
- IndexedDB autosave records are validated on restore (size cap, ZIP
  scan, file-name cap, sane timestamp) before use.
- File names and errors render with `textContent`, never `innerHTML`.
- Direct dependencies are pinned to exact versions; the lockfile
  carries registry URLs and integrity hashes.

## Run locally

Prerequisites: Node.js 22 or newer and npm.

```sh
cd open-word
npm ci --legacy-peer-deps
npm run dev
```

Open the URL Vite prints (the app is served under
`/jim-open-office/open-word/`). For the production build and checks:

```sh
npm test          # unit tests: 61 passing
npm run build     # TypeScript + Vite production build into dist/
npm run verify    # Playwright harness against the served build: 39/39 checks
npm run preview   # serve the production build locally
```

`npm run verify` needs a prior `npm run build`; it generates its own
sample document under `tests/downloads/` (ignored by git) and downloads
edited documents there to reopen and verify them. No personal files are
used. The production `dist/` is about 26 MB across 35 files, almost all
of it the SuperDoc engine chunk; the host shell itself is a few KB and
paints before the engine loads.

Note on installs: use `npm ci --legacy-peer-deps` because SuperDoc
declares optional collaboration/React peers that Open Word deliberately
does not install, and npm's strict peer resolver crashes on that graph
(the same reason as Open PPT). The GitHub Pages workflow uses the same
flag.

## Debug

- Unit logic: `npm test` runs the Vitest suite headlessly. Run one file
  with `npx vitest run tests/unit/files.test.ts`.
- Served build: `npm run build && npm run verify` prints each harness
  check; it also writes `tests/openword-verify.png` (ignored by git)
  for a visual check of the final state.
- Browser: run `npm run dev`, open the printed URL, press F12, and use
  the Console for errors. Set breakpoints in the `src/` modules from
  the Sources panel (Vite serves source maps in dev). The host state
  owner is `src/state.ts`; engine options and privacy switches live in
  `src/editor.ts`; file validation lives in `src/files.ts`.
- Autosave inspection: DevTools → Application → IndexedDB → `open-word`
  → `documents` → `current-document`. Deleting that record makes the
  next load start from a blank document.

## Browser support

Open Word targets modern desktop browsers with IndexedDB, the File API,
and native `<dialog>` support (current Chrome, Edge, Firefox, and
Safari). The confirmation dialog uses `closedby="any"` as progressive
enhancement; where unsupported, Esc still dismisses it and the safe
Cancel action is focused.
