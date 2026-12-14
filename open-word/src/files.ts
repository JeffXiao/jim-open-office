/**
 * File-boundary validation for Open Word.
 *
 * Everything in this module treats the picked file as untrusted input:
 * the extension is only a hint, the size is checked before the bytes are
 * read, the ZIP magic must match, and the ZIP central directory is
 * scanned so entry counts and uncompressed sizes from inside the file
 * are bounded before the SuperDoc engine parses anything. The engine
 * re-checks all of this during parsing; the host checks first so it can
 * give a clear error and refuse zip bombs at the boundary.
 */
import { ACCEPTED_EXTENSIONS, CONFIG, type AcceptedExtension } from './config';

/** ZIP local-file-header signature: every OOXML (.docx) file. */
const ZIP_MAGIC = Object.freeze([0x50, 0x4b, 0x03, 0x04]);

/** ZIP end-of-central-directory record signature ("PK\x05\x06"). */
const EOCD_SIGNATURE = 0x06054b50;
/** ZIP central-directory file-header signature ("PK\x01\x02"). */
const CENTRAL_HEADER_SIGNATURE = 0x02014b50;
/** Fixed size of the end-of-central-directory record, before its comment. */
const EOCD_FIXED_BYTES = 22;
/** Fixed size of one central-directory file header, before name/extra/comment. */
const CENTRAL_HEADER_FIXED_BYTES = 46;
/** Largest possible ZIP comment; bounds the backward EOCD search. */
const MAX_ZIP_COMMENT_BYTES = 0xffff;
/** ZIP64 sentinel: a count/size field holding this means "see ZIP64 record". */
const ZIP64_SENTINEL_16 = 0xffff;
const ZIP64_SENTINEL_32 = 0xffffffff;
/** General-purpose flag bit 0: the entry is encrypted. */
const ENCRYPTED_FLAG = 0x0001;

/** Parts every real Word .docx package must contain. */
const REQUIRED_PARTS = Object.freeze(['[Content_Types].xml', 'word/document.xml']);

export type FileValidation =
    | { ok: true; extension: AcceptedExtension }
    | { ok: false; message: string };

/** Lower-cased extension (with dot) of a file name, or '' when absent. */
export function fileExtension(fileName: string): string {
    const base = fileName.trim().toLowerCase();
    const dot = base.lastIndexOf('.');
    // A leading dot (".docx" as a hidden-file name) is not an extension.
    if (dot <= 0 || dot === base.length - 1) {
        return '';
    }
    return base.slice(dot);
}

/** True when the extension is one Open Word accepts. */
export function isAcceptedExtension(extension: string): extension is AcceptedExtension {
    return (ACCEPTED_EXTENSIONS as readonly string[]).includes(extension);
}

/** True when `bytes` starts with every byte of `magic`. */
export function hasMagic(bytes: Uint8Array, magic: readonly number[]): boolean {
    if (bytes.length < magic.length) {
        return false;
    }
    return magic.every((byte, index) => bytes[index] === byte);
}

/** True for ZIP-container documents (.docx). */
export function hasZipMagic(bytes: Uint8Array): boolean {
    return hasMagic(bytes, ZIP_MAGIC);
}

/**
 * Validate the parts of a picked file that are known before reading it:
 * name, extension, and size. This runs before `arrayBuffer()` so the
 * 50 MiB cap is a real memory bound, not a post-read apology.
 */
export function validatePickedFile(file: { name: string; size: number }): FileValidation {
    const extension = fileExtension(file.name);
    if (!isAcceptedExtension(extension)) {
        return {
            ok: false,
            message: `“${displayFileName(file.name)}” is not a Word document Open Word can open. Choose a .docx file (legacy .doc is not supported in V1).`,
        };
    }
    if (!Number.isSafeInteger(file.size) || file.size <= 0) {
        return { ok: false, message: `“${displayFileName(file.name)}” is empty.` };
    }
    if (file.size > CONFIG.MAX_FILE_BYTES) {
        return {
            ok: false,
            message: `“${displayFileName(file.name)}” is ${formatBytes(file.size)}, over Open Word's ${formatBytes(CONFIG.MAX_FILE_BYTES)} limit.`,
        };
    }
    return { ok: true, extension };
}

/**
 * Validate the bytes after reading: size, ZIP magic, and the central
 * directory scan (entry count, uncompressed total, encryption, and the
 * required Word parts). A renamed text file or a zip bomb fails here
 * with a clear message instead of an engine parse error.
 */
export function validateDocumentBytes(bytes: Uint8Array): FileValidation {
    if (bytes.length === 0) {
        return { ok: false, message: 'That file is empty.' };
    }
    if (bytes.length > CONFIG.MAX_FILE_BYTES) {
        return {
            ok: false,
            message: `That document is ${formatBytes(bytes.length)}, over Open Word's ${formatBytes(CONFIG.MAX_FILE_BYTES)} limit.`,
        };
    }
    if (!hasZipMagic(bytes)) {
        return {
            ok: false,
            message: 'That .docx file is not a valid Office Open XML package.',
        };
    }
    const scan = scanZipCentralDirectory(bytes);
    if (!scan.ok) {
        return scan;
    }
    return { ok: true, extension: '.docx' };
}

export type ZipScan =
    | { ok: true; entryCount: number; uncompressedBytes: number }
    | { ok: false; message: string };

/**
 * Scan a ZIP package's central directory without decompressing anything.
 *
 * The counts and sizes inside a file are untrusted data: a small .docx
 * can claim gigabytes of uncompressed content or millions of entries,
 * and the engine would allocate/loop from those claims. This scan reads
 * only fixed-size headers, bounds every offset against the real byte
 * length, and rejects ZIP64-sized claims outright (a legitimate Word
 * document under the 50 MiB cap never needs ZIP64).
 */
export function scanZipCentralDirectory(bytes: Uint8Array): ZipScan {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const eocdOffset = findEndOfCentralDirectory(view, bytes.length);
    if (eocdOffset === null) {
        return { ok: false, message: 'That .docx file is not a valid ZIP package.' };
    }

    const entryCount = view.getUint16(eocdOffset + 10, true);
    const centralSize = view.getUint32(eocdOffset + 12, true);
    const centralOffset = view.getUint32(eocdOffset + 16, true);
    if (
        entryCount === ZIP64_SENTINEL_16 ||
        centralSize === ZIP64_SENTINEL_32 ||
        centralOffset === ZIP64_SENTINEL_32
    ) {
        return {
            ok: false,
            message: 'That .docx file uses ZIP64 packaging, which Open Word does not accept.',
        };
    }
    if (entryCount > CONFIG.MAX_ZIP_ENTRIES) {
        return {
            ok: false,
            message: `That .docx file contains ${entryCount} parts, over Open Word's ${CONFIG.MAX_ZIP_ENTRIES}-part limit.`,
        };
    }
    // The central directory must lie entirely before its own end record;
    // anything else means the offsets in the file are lying.
    if (centralOffset + centralSize > eocdOffset) {
        return { ok: false, message: 'That .docx file is not a valid ZIP package.' };
    }

    const decoder = new TextDecoder('utf-8', { fatal: false });
    const seenParts = new Set<string>();
    let uncompressedBytes = 0;
    let offset = centralOffset;
    for (let index = 0; index < entryCount; index += 1) {
        if (offset + CENTRAL_HEADER_FIXED_BYTES > eocdOffset) {
            return { ok: false, message: 'That .docx file is not a valid ZIP package.' };
        }
        if (view.getUint32(offset, true) !== CENTRAL_HEADER_SIGNATURE) {
            return { ok: false, message: 'That .docx file is not a valid ZIP package.' };
        }
        const flags = view.getUint16(offset + 8, true);
        if ((flags & ENCRYPTED_FLAG) !== 0) {
            return {
                ok: false,
                message: 'That .docx file is encrypted or password-protected, which Open Word cannot open.',
            };
        }
        const uncompressedSize = view.getUint32(offset + 24, true);
        if (uncompressedSize === ZIP64_SENTINEL_32) {
            return {
                ok: false,
                message: 'That .docx file uses ZIP64 packaging, which Open Word does not accept.',
            };
        }
        uncompressedBytes += uncompressedSize;
        if (uncompressedBytes > CONFIG.MAX_UNCOMPRESSED_BYTES) {
            return {
                ok: false,
                message: `That .docx file expands to over ${formatBytes(CONFIG.MAX_UNCOMPRESSED_BYTES)}, Open Word's safety limit.`,
            };
        }
        const nameLength = view.getUint16(offset + 28, true);
        const extraLength = view.getUint16(offset + 30, true);
        const commentLength = view.getUint16(offset + 32, true);
        if (nameLength > CONFIG.MAX_ZIP_ENTRY_NAME_LENGTH) {
            return { ok: false, message: 'That .docx file is not a valid ZIP package.' };
        }
        const nameStart = offset + CENTRAL_HEADER_FIXED_BYTES;
        const nextOffset = nameStart + nameLength + extraLength + commentLength;
        if (nextOffset > eocdOffset) {
            return { ok: false, message: 'That .docx file is not a valid ZIP package.' };
        }
        seenParts.add(decoder.decode(bytes.subarray(nameStart, nameStart + nameLength)));
        offset = nextOffset;
    }

    for (const part of REQUIRED_PARTS) {
        if (!seenParts.has(part)) {
            return {
                ok: false,
                message: 'That .docx file is missing the parts of a Word document.',
            };
        }
    }
    return { ok: true, entryCount, uncompressedBytes };
}

/**
 * Locate the end-of-central-directory record by scanning backwards from
 * the end of the file. The search window is bounded by the maximum ZIP
 * comment size, and a candidate is only accepted when its comment length
 * lands exactly on the end of the file, so signature bytes that happen
 * to appear inside document content cannot fake a directory.
 */
function findEndOfCentralDirectory(view: DataView, byteLength: number): number | null {
    if (byteLength < EOCD_FIXED_BYTES) {
        return null;
    }
    const earliest = Math.max(0, byteLength - EOCD_FIXED_BYTES - MAX_ZIP_COMMENT_BYTES);
    for (let offset = byteLength - EOCD_FIXED_BYTES; offset >= earliest; offset -= 1) {
        if (view.getUint32(offset, true) !== EOCD_SIGNATURE) {
            continue;
        }
        const commentLength = view.getUint16(offset + 20, true);
        if (offset + EOCD_FIXED_BYTES + commentLength === byteLength) {
            return offset;
        }
    }
    return null;
}

/**
 * A safe display name: trimmed, length-capped, and never empty. The name
 * is only ever written with textContent, but capping it here also keeps
 * the IndexedDB record and download name sane.
 */
export function displayFileName(fileName: string): string {
    const trimmed = fileName.trim().replace(/[\u0000-\u001f\u007f]/g, '');
    if (trimmed === '') {
        return CONFIG.DEFAULT_FILE_NAME;
    }
    return trimmed.slice(0, CONFIG.MAX_FILE_NAME_LENGTH);
}

/**
 * The download name for the current document. Open Word always saves
 * .docx; path separators and control characters are stripped so the
 * name cannot escape the download folder on any platform.
 */
export function downloadFileName(fileName: string): string {
    const safe = displayFileName(fileName).replace(/[\\/]/g, '-');
    const extension = fileExtension(safe);
    let stem = extension === '' ? safe : safe.slice(0, -extension.length);
    // A name that is only an extension (".docx") has no stem at all;
    // fileExtension deliberately reports no extension for it, so strip
    // the known suffix here instead of downloading ".docx.docx".
    if (extension === '' && isAcceptedExtension(safe.toLowerCase())) {
        stem = '';
    }
    const cleanStem = stem.trim().replace(/\.+$/g, '');
    return `${cleanStem === '' ? CONFIG.DEFAULT_TITLE : cleanStem}.docx`;
}

/** The exportedName the engine wants: the download name minus ".docx". */
export function exportStem(fileName: string): string {
    return downloadFileName(fileName).slice(0, -'.docx'.length);
}

/** Human-readable byte size for status and error messages. */
export function formatBytes(bytes: number): string {
    if (!Number.isFinite(bytes) || bytes < 0) {
        return '0 B';
    }
    const units = ['B', 'KiB', 'MiB', 'GiB'] as const;
    let value = bytes;
    let unitIndex = 0;
    while (value >= 1024 && unitIndex < units.length - 1) {
        value /= 1024;
        unitIndex += 1;
    }
    const rounded = unitIndex === 0 ? String(Math.round(value)) : value.toFixed(1);
    return `${rounded} ${units[unitIndex]}`;
}
