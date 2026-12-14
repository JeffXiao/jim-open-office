/**
 * Open PPT's named constants.
 *
 * Jeff's web-development rule is that numbers with meaning live in one
 * frozen config object instead of appearing as magic literals in the app.
 * The security limits below are deliberately tighter than the PPTX
 * engine's defaults: Open PPT is a local, single-user editor, so a deck
 * that needs more than these bounds is treated as hostile or accidental
 * rather than as a normal presentation.
 */
export const CONFIG = Object.freeze({
    APP_NAME: 'Open PPT',
    SUITE_NAME: 'Jim Open Office',
    DEFAULT_FILE_NAME: 'Untitled presentation.pptx',
    DEFAULT_TITLE: 'Untitled presentation',

    // 50 MiB matches Open Sheet's upload cap. The host checks File.size
    // before calling arrayBuffer(), so an oversized pick never enters
    // memory as a full byte array.
    MAX_FILE_BYTES: 50 * 1024 * 1024,

    // Engine load limits. A PPTX is a ZIP; the uncompressed cap and entry
    // cap are the zip-bomb guard, while slide/shape caps bound render work.
    MAX_UNCOMPRESSED_BYTES: 200 * 1024 * 1024,
    MAX_ZIP_ENTRIES: 4096,
    MAX_SLIDES: 500,
    MAX_SHAPES: 50000,

    // File names come from the user's disk and from IndexedDB, so both are
    // untrusted text. The cap keeps a pathological name out of the header,
    // the download name, and the stored record.
    MAX_FILE_NAME_LENGTH: 180,

    // Autosave is debounced because the engine serialises the whole deck
    // on every committed edit; writing each snapshot straight to IndexedDB
    // would turn typing into a stream of multi-megabyte writes.
    AUTOSAVE_DEBOUNCE_MS: 800,

    // IndexedDB names are Open PPT-specific so the deck can never collide
    // with Open Sheet's workbook record on the same origin.
    IDB_DB_NAME: 'open-ppt',
    IDB_STORE_NAME: 'presentations',
    IDB_RECORD_KEY: 'current-presentation',
    IDB_VERSION: 1,

    // A stored timestamp far in the future means the record was tampered
    // with or written by a broken clock; one day of skew is generous.
    MAX_TIMESTAMP_FUTURE_SKEW_MS: 24 * 60 * 60 * 1000,
});

/** Extensions Open PPT accepts from the host picker / drag-and-drop. */
export const ACCEPTED_EXTENSIONS = Object.freeze([
    '.pptx',
    '.ppsx',
    '.pptm',
    '.potx',
    '.ppt',
] as const);

export type AcceptedExtension = (typeof ACCEPTED_EXTENSIONS)[number];

/** The `accept` attribute for the host file input. */
export const FILE_INPUT_ACCEPT = ACCEPTED_EXTENSIONS.join(',');
