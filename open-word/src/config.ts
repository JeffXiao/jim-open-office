/**
 * Open Word's named constants.
 *
 * Jeff's web-development rule is that numbers with meaning live in one
 * frozen config object instead of appearing as magic literals in the app.
 * The security limits below are deliberately tighter than a general
 * document service would need: Open Word is a local, single-user editor,
 * so a document that needs more than these bounds is treated as hostile
 * or accidental rather than as a normal Word file.
 */
export const CONFIG = Object.freeze({
    APP_NAME: 'Open Word',
    SUITE_NAME: 'Jim Open Office',
    DEFAULT_FILE_NAME: 'Untitled document.docx',
    DEFAULT_TITLE: 'Untitled document',

    // 50 MiB matches Open Sheet's and Open PPT's upload cap. The host
    // checks File.size before calling arrayBuffer(), so an oversized
    // pick never enters memory as a full byte array.
    MAX_FILE_BYTES: 50 * 1024 * 1024,

    // A .docx is a ZIP package. The host scans the ZIP central directory
    // before the engine parses anything: the uncompressed cap and entry
    // cap are the zip-bomb guard, and the entry-name cap bounds the work
    // spent decoding names from an untrusted package.
    MAX_UNCOMPRESSED_BYTES: 200 * 1024 * 1024,
    MAX_ZIP_ENTRIES: 4096,
    MAX_ZIP_ENTRY_NAME_LENGTH: 512,

    // File names come from the user's disk and from IndexedDB, so both
    // are untrusted text. The cap keeps a pathological name out of the
    // header, the download name, and the stored record.
    MAX_FILE_NAME_LENGTH: 180,

    // Autosave is debounced because it serialises the whole document
    // through the engine's export; writing on every keystroke would turn
    // typing into a stream of exports and IndexedDB writes.
    AUTOSAVE_DEBOUNCE_MS: 800,

    // How long the host waits for the engine to report a document ready
    // before treating the load as failed and rolling back. Generous,
    // because a large document on a slow machine legitimately takes a
    // while to paginate; bounded, because a hung load must not wedge
    // the shell with every action disabled.
    EDITOR_READY_TIMEOUT_MS: 60000,

    // IndexedDB names are Open Word-specific so the document can never
    // collide with Open Sheet's workbook or Open PPT's deck record on
    // the same origin.
    IDB_DB_NAME: 'open-word',
    IDB_STORE_NAME: 'documents',
    IDB_RECORD_KEY: 'current-document',
    IDB_VERSION: 1,

    // A stored timestamp far in the future means the record was tampered
    // with or written by a broken clock; one day of skew is generous.
    MAX_TIMESTAMP_FUTURE_SKEW_MS: 24 * 60 * 60 * 1000,
});

/**
 * Extensions Open Word accepts from the host picker / drag-and-drop.
 * V1 is .docx only: legacy binary .doc is explicitly out of scope, and
 * macro-enabled .docm is refused so a macro container is never handed
 * to the engine under a Word-compatible promise.
 */
export const ACCEPTED_EXTENSIONS = Object.freeze(['.docx'] as const);

export type AcceptedExtension = (typeof ACCEPTED_EXTENSIONS)[number];

/** The `accept` attribute for the host file input. */
export const FILE_INPUT_ACCEPT = ACCEPTED_EXTENSIONS.join(',');
