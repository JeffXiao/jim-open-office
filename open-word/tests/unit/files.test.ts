import { describe, expect, it } from 'vitest';
import { CONFIG } from '../../src/config';
import {
    displayFileName,
    downloadFileName,
    exportStem,
    fileExtension,
    formatBytes,
    hasMagic,
    hasZipMagic,
    isAcceptedExtension,
    scanZipCentralDirectory,
    validateDocumentBytes,
    validatePickedFile,
} from '../../src/files';
import { makeDocxBytes, makeZipBytes } from './zip-fixture';

describe('fileExtension', () => {
    it('extracts a lower-cased extension', () => {
        expect(fileExtension('Report.DOCX')).toBe('.docx');
        expect(fileExtension('a.b.docx')).toBe('.docx');
        expect(fileExtension('  spaced.docx  ')).toBe('.docx');
    });

    it('returns empty for no extension', () => {
        expect(fileExtension('README')).toBe('');
        expect(fileExtension('trailingdot.')).toBe('');
        expect(fileExtension('')).toBe('');
    });

    it('treats a leading dot as a hidden name, not an extension', () => {
        expect(fileExtension('.docx')).toBe('');
    });
});

describe('isAcceptedExtension', () => {
    it('accepts .docx only', () => {
        expect(isAcceptedExtension('.docx')).toBe(true);
        expect(isAcceptedExtension('.doc')).toBe(false);
        expect(isAcceptedExtension('.docm')).toBe(false);
        expect(isAcceptedExtension('.pdf')).toBe(false);
        expect(isAcceptedExtension('')).toBe(false);
    });
});

describe('magic bytes', () => {
    it('recognises ZIP magic', () => {
        expect(hasZipMagic(new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x00]))).toBe(true);
        expect(hasZipMagic(new Uint8Array([0x50, 0x4b]))).toBe(false);
        expect(hasZipMagic(new Uint8Array([]))).toBe(false);
        expect(hasZipMagic(new TextEncoder().encode('not a zip'))).toBe(false);
    });

    it('hasMagic requires every byte', () => {
        expect(hasMagic(new Uint8Array([1, 2, 3]), [1, 2])).toBe(true);
        expect(hasMagic(new Uint8Array([1, 9, 3]), [1, 2])).toBe(false);
    });
});

describe('validatePickedFile', () => {
    it('accepts a normal .docx pick', () => {
        expect(validatePickedFile({ name: 'Report.docx', size: 12345 })).toEqual({
            ok: true,
            extension: '.docx',
        });
    });

    it('rejects legacy .doc with a clear message', () => {
        const result = validatePickedFile({ name: 'Old.doc', size: 100 });
        expect(result.ok).toBe(false);
        if (!result.ok) {
            expect(result.message).toContain('legacy .doc is not supported');
        }
    });

    it('rejects other extensions and extensionless names', () => {
        expect(validatePickedFile({ name: 'x.pdf', size: 100 }).ok).toBe(false);
        expect(validatePickedFile({ name: 'x', size: 100 }).ok).toBe(false);
        expect(validatePickedFile({ name: '.docx', size: 100 }).ok).toBe(false);
    });

    it('rejects empty and non-integer sizes before reading', () => {
        expect(validatePickedFile({ name: 'x.docx', size: 0 }).ok).toBe(false);
        expect(validatePickedFile({ name: 'x.docx', size: -5 }).ok).toBe(false);
        expect(validatePickedFile({ name: 'x.docx', size: 1.5 }).ok).toBe(false);
        expect(validatePickedFile({ name: 'x.docx', size: Number.NaN }).ok).toBe(false);
    });

    it('enforces the 50 MiB cap from File.size, boundary inclusive', () => {
        expect(
            validatePickedFile({ name: 'x.docx', size: CONFIG.MAX_FILE_BYTES }).ok,
        ).toBe(true);
        const over = validatePickedFile({
            name: 'x.docx',
            size: CONFIG.MAX_FILE_BYTES + 1,
        });
        expect(over.ok).toBe(false);
        if (!over.ok) {
            expect(over.message).toContain('50.0 MiB limit');
        }
    });
});

describe('validateDocumentBytes', () => {
    it('accepts a minimal Word package', () => {
        expect(validateDocumentBytes(makeDocxBytes())).toEqual({
            ok: true,
            extension: '.docx',
        });
    });

    it('rejects empty bytes', () => {
        expect(validateDocumentBytes(new Uint8Array([])).ok).toBe(false);
    });

    it('rejects bytes without ZIP magic', () => {
        const result = validateDocumentBytes(new TextEncoder().encode('plain text'));
        expect(result.ok).toBe(false);
        if (!result.ok) {
            expect(result.message).toContain('not a valid Office Open XML');
        }
    });

    it('rejects a ZIP that is not a Word package', () => {
        const bytes = makeZipBytes([{ name: 'hello.txt' }]);
        const result = validateDocumentBytes(bytes);
        expect(result.ok).toBe(false);
        if (!result.ok) {
            expect(result.message).toContain('missing the parts of a Word document');
        }
    });

    it('rejects a package missing word/document.xml', () => {
        const bytes = makeZipBytes([{ name: '[Content_Types].xml' }]);
        expect(validateDocumentBytes(bytes).ok).toBe(false);
    });
});

describe('scanZipCentralDirectory', () => {
    it('reports entry count and uncompressed total', () => {
        const bytes = makeDocxBytes([{ name: 'word/styles.xml', uncompressedSize: 1000 }]);
        const scan = scanZipCentralDirectory(bytes);
        expect(scan.ok).toBe(true);
        if (scan.ok) {
            expect(scan.entryCount).toBe(3);
            expect(scan.uncompressedBytes).toBeGreaterThan(1000);
        }
    });

    it('rejects a zip bomb by claimed uncompressed size', () => {
        const bytes = makeDocxBytes([
            { name: 'word/media/huge.bin', uncompressedSize: CONFIG.MAX_UNCOMPRESSED_BYTES + 1 },
        ]);
        const scan = scanZipCentralDirectory(bytes);
        expect(scan.ok).toBe(false);
        if (!scan.ok) {
            expect(scan.message).toContain('expands to over');
        }
    });

    it('sums uncompressed sizes across entries', () => {
        const half = Math.floor(CONFIG.MAX_UNCOMPRESSED_BYTES / 2) + 1;
        const bytes = makeDocxBytes([
            { name: 'a.bin', uncompressedSize: half },
            { name: 'b.bin', uncompressedSize: half },
        ]);
        expect(scanZipCentralDirectory(bytes).ok).toBe(false);
    });

    it('rejects too many entries', () => {
        const extras = Array.from({ length: CONFIG.MAX_ZIP_ENTRIES }, (_, i) => ({
            name: `word/part-${i}.xml`,
        }));
        const scan = scanZipCentralDirectory(makeDocxBytes(extras));
        expect(scan.ok).toBe(false);
        if (!scan.ok) {
            expect(scan.message).toContain('parts, over');
        }
    });

    it('rejects encrypted entries', () => {
        const bytes = makeDocxBytes([{ name: 'word/secret.xml', flags: 0x0001 }]);
        const scan = scanZipCentralDirectory(bytes);
        expect(scan.ok).toBe(false);
        if (!scan.ok) {
            expect(scan.message).toContain('encrypted or password-protected');
        }
    });

    it('rejects ZIP64 sentinel sizes', () => {
        const bytes = makeDocxBytes([
            { name: 'word/big.xml', uncompressedSize: 0xffffffff },
        ]);
        const scan = scanZipCentralDirectory(bytes);
        expect(scan.ok).toBe(false);
        if (!scan.ok) {
            expect(scan.message).toContain('ZIP64');
        }
    });

    it('rejects an over-long entry name', () => {
        const bytes = makeDocxBytes([
            { name: `word/${'a'.repeat(CONFIG.MAX_ZIP_ENTRY_NAME_LENGTH)}.xml` },
        ]);
        expect(scanZipCentralDirectory(bytes).ok).toBe(false);
    });

    it('rejects truncated packages', () => {
        const bytes = makeDocxBytes();
        expect(scanZipCentralDirectory(bytes.subarray(0, bytes.length - 10)).ok).toBe(false);
        expect(scanZipCentralDirectory(bytes.subarray(0, 20)).ok).toBe(false);
    });

    it('rejects a forged end record whose comment overruns the file', () => {
        const bytes = makeDocxBytes().slice();
        // Claim a 500-byte comment that is not there.
        const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
        view.setUint16(bytes.length - 2, 500, true);
        expect(scanZipCentralDirectory(bytes).ok).toBe(false);
    });

    it('accepts a package with a ZIP comment', () => {
        const base = makeDocxBytes();
        const comment = new TextEncoder().encode('Test User comment');
        const bytes = new Uint8Array(base.length + comment.length);
        bytes.set(base);
        bytes.set(comment, base.length);
        const view = new DataView(bytes.buffer);
        view.setUint16(base.length - 2, comment.length, true);
        expect(scanZipCentralDirectory(bytes).ok).toBe(true);
    });
});

describe('displayFileName', () => {
    it('trims and strips control characters', () => {
        expect(displayFileName('  Report.docx  ')).toBe('Report.docx');
        expect(displayFileName('Re\u0000port\u001f.docx')).toBe('Report.docx');
    });

    it('falls back to the default name when empty', () => {
        expect(displayFileName('')).toBe(CONFIG.DEFAULT_FILE_NAME);
        expect(displayFileName('   ')).toBe(CONFIG.DEFAULT_FILE_NAME);
    });

    it('caps the length', () => {
        expect(displayFileName('a'.repeat(1000)).length).toBe(CONFIG.MAX_FILE_NAME_LENGTH);
    });
});

describe('downloadFileName and exportStem', () => {
    it('keeps a normal .docx name', () => {
        expect(downloadFileName('Report.docx')).toBe('Report.docx');
        expect(exportStem('Report.docx')).toBe('Report');
    });

    it('normalises other extensions to .docx', () => {
        expect(downloadFileName('Report.doc')).toBe('Report.docx');
        expect(downloadFileName('Report')).toBe('Report.docx');
        expect(downloadFileName('Report.DOCX')).toBe('Report.docx');
    });

    it('strips path separators', () => {
        expect(downloadFileName('../../etc/passwd.docx')).toBe('..-..-etc-passwd.docx');
        expect(downloadFileName('a\\b.docx')).toBe('a-b.docx');
    });

    it('handles extension-only and dot-only names', () => {
        expect(downloadFileName('.docx')).toBe(`${CONFIG.DEFAULT_TITLE}.docx`);
        expect(downloadFileName('...')).toBe(`${CONFIG.DEFAULT_TITLE}.docx`);
        expect(downloadFileName('')).toBe(`${CONFIG.DEFAULT_FILE_NAME}`);
    });

    it('trims trailing dots from the stem', () => {
        expect(downloadFileName('Report...docx')).toBe('Report.docx');
    });
});

describe('formatBytes', () => {
    it('formats each unit', () => {
        expect(formatBytes(0)).toBe('0 B');
        expect(formatBytes(512)).toBe('512 B');
        expect(formatBytes(1024)).toBe('1.0 KiB');
        expect(formatBytes(1536)).toBe('1.5 KiB');
        expect(formatBytes(50 * 1024 * 1024)).toBe('50.0 MiB');
        expect(formatBytes(2 * 1024 * 1024 * 1024)).toBe('2.0 GiB');
    });

    it('clamps invalid input', () => {
        expect(formatBytes(-1)).toBe('0 B');
        expect(formatBytes(Number.NaN)).toBe('0 B');
        expect(formatBytes(Number.POSITIVE_INFINITY)).toBe('0 B');
    });
});
