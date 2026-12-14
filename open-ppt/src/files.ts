/**
 * File-boundary validation for Open PPT.
 *
 * Everything in this module treats the picked file as untrusted input:
 * the extension is only a hint, the size is checked before the bytes are
 * read, and the magic bytes must match the container the extension
 * claims. The PPTX engine re-checks all of this during parsing; the host
 * checks first so it can give a clear error and avoid handing the engine
 * a file that is obviously not a presentation.
 */
import { ACCEPTED_EXTENSIONS, CONFIG, type AcceptedExtension } from './config';

/** ZIP local-file-header signature: every OOXML (.pptx family) file. */
const ZIP_MAGIC = Object.freeze([0x50, 0x4b, 0x03, 0x04]);

/** OLE2 compound-file signature: legacy binary .ppt (and encrypted OOXML). */
const OLE_MAGIC = Object.freeze([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);

export type FileValidation =
    | { ok: true; extension: AcceptedExtension }
    | { ok: false; message: string };

/** Lower-cased extension (with dot) of a file name, or '' when absent. */
export function fileExtension(fileName: string): string {
    const base = fileName.trim().toLowerCase();
    const dot = base.lastIndexOf('.');
    // A leading dot (".pptx" as a hidden-file name) is not an extension.
    if (dot <= 0 || dot === base.length - 1) {
        return '';
    }
    return base.slice(dot);
}

/** True when the extension is one Open PPT accepts. */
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

/** True for ZIP-container presentations (.pptx/.ppsx/.pptm/.potx). */
export function hasZipMagic(bytes: Uint8Array): boolean {
    return hasMagic(bytes, ZIP_MAGIC);
}

/** True for OLE-container presentations (legacy .ppt). */
export function hasOleMagic(bytes: Uint8Array): boolean {
    return hasMagic(bytes, OLE_MAGIC);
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
            message: `“${displayFileName(file.name)}” is not a PowerPoint file Open PPT can open. Choose a .pptx, .ppsx, .pptm, .potx, or .ppt file.`,
        };
    }
    if (!Number.isSafeInteger(file.size) || file.size <= 0) {
        return { ok: false, message: `“${displayFileName(file.name)}” is empty.` };
    }
    if (file.size > CONFIG.MAX_FILE_BYTES) {
        return {
            ok: false,
            message: `“${displayFileName(file.name)}” is ${formatBytes(file.size)}, over Open PPT's ${formatBytes(CONFIG.MAX_FILE_BYTES)} limit.`,
        };
    }
    return { ok: true, extension };
}

/**
 * Validate the bytes after reading: the container magic must match the
 * extension family. A renamed text file fails here with a clear message
 * instead of an engine parse error.
 */
export function validatePresentationBytes(
    bytes: Uint8Array,
    extension: AcceptedExtension,
): FileValidation {
    if (bytes.length === 0) {
        return { ok: false, message: 'That file is empty.' };
    }
    if (bytes.length > CONFIG.MAX_FILE_BYTES) {
        return {
            ok: false,
            message: `That presentation is ${formatBytes(bytes.length)}, over Open PPT's ${formatBytes(CONFIG.MAX_FILE_BYTES)} limit.`,
        };
    }
    if (extension === '.ppt') {
        if (!hasOleMagic(bytes)) {
            return {
                ok: false,
                message: 'That .ppt file does not have the legacy PowerPoint container signature.',
            };
        }
        return { ok: true, extension };
    }
    if (!hasZipMagic(bytes)) {
        return {
            ok: false,
            message: `That ${extension} file is not a valid Office Open XML package.`,
        };
    }
    return { ok: true, extension };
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
 * The download name for the current deck. Open PPT always saves OOXML, so
 * legacy/other extensions become .pptx; path separators and control
 * characters are stripped so the name cannot escape the download folder
 * on any platform.
 */
export function downloadFileName(fileName: string): string {
    const safe = displayFileName(fileName).replace(/[\\/]/g, '-');
    const extension = fileExtension(safe);
    let stem = extension === '' ? safe : safe.slice(0, -extension.length);
    // A name that is only an extension (".pptx") has no stem at all;
    // fileExtension deliberately reports no extension for it, so strip
    // the known suffix here instead of downloading ".pptx.pptx".
    if (extension === '' && isAcceptedExtension(safe.toLowerCase())) {
        stem = '';
    }
    const cleanStem = stem.trim().replace(/\.+$/g, '');
    return `${cleanStem === '' ? CONFIG.DEFAULT_TITLE : cleanStem}.pptx`;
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
