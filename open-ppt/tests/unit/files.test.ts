import { describe, expect, it } from 'vitest';
import { CONFIG } from '../../src/config';
import {
    displayFileName,
    downloadFileName,
    fileExtension,
    formatBytes,
    hasOleMagic,
    hasZipMagic,
    isAcceptedExtension,
    validatePickedFile,
    validatePresentationBytes,
} from '../../src/files';

const ZIP = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 1, 2, 3]);
const OLE = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 9]);

describe('fileExtension', () => {
    it.each([
        ['deck.pptx', '.pptx'],
        ['Deck.PPTX', '.pptx'],
        ['my.deck.final.ppsx', '.ppsx'],
        ['  deck.pptm  ', '.pptm'],
        ['deck', ''],
        ['deck.', ''],
        ['.pptx', ''],
        ['', ''],
    ])('%s -> %s', (name, expected) => {
        expect(fileExtension(name)).toBe(expected);
    });
});

describe('isAcceptedExtension', () => {
    it.each(['.pptx', '.ppsx', '.pptm', '.potx', '.ppt'])('accepts %s', (ext) => {
        expect(isAcceptedExtension(ext)).toBe(true);
    });
    it.each(['.docx', '.xlsx', '.pdf', '.zip', '', 'pptx'])('rejects %s', (ext) => {
        expect(isAcceptedExtension(ext)).toBe(false);
    });
});

describe('magic bytes', () => {
    it('recognises ZIP and OLE signatures', () => {
        expect(hasZipMagic(ZIP)).toBe(true);
        expect(hasOleMagic(OLE)).toBe(true);
    });
    it('rejects truncated and wrong signatures', () => {
        expect(hasZipMagic(new Uint8Array([0x50, 0x4b]))).toBe(false);
        expect(hasZipMagic(OLE)).toBe(false);
        expect(hasOleMagic(ZIP)).toBe(false);
        expect(hasZipMagic(new Uint8Array())).toBe(false);
    });
});

describe('validatePickedFile', () => {
    it('accepts a normal pptx under the cap', () => {
        expect(validatePickedFile({ name: 'Test Deck.pptx', size: 1234 })).toEqual({
            ok: true,
            extension: '.pptx',
        });
    });
    it('accepts exactly the size cap', () => {
        expect(
            validatePickedFile({ name: 'deck.pptx', size: CONFIG.MAX_FILE_BYTES }).ok,
        ).toBe(true);
    });
    it('rejects one byte over the cap before reading', () => {
        const result = validatePickedFile({
            name: 'deck.pptx',
            size: CONFIG.MAX_FILE_BYTES + 1,
        });
        expect(result.ok).toBe(false);
        if (!result.ok) expect(result.message).toContain('50.0 MiB');
    });
    it('rejects wrong extensions, empty files, and nonsense sizes', () => {
        expect(validatePickedFile({ name: 'deck.docx', size: 10 }).ok).toBe(false);
        expect(validatePickedFile({ name: 'deck.pptx', size: 0 }).ok).toBe(false);
        expect(validatePickedFile({ name: 'deck.pptx', size: -1 }).ok).toBe(false);
        expect(validatePickedFile({ name: 'deck.pptx', size: 1.5 }).ok).toBe(false);
        expect(validatePickedFile({ name: 'deck.pptx', size: Number.NaN }).ok).toBe(false);
    });
});

describe('validatePresentationBytes', () => {
    it.each(['.pptx', '.ppsx', '.pptm', '.potx'] as const)(
        'accepts ZIP bytes for %s',
        (ext) => {
            expect(validatePresentationBytes(ZIP, ext).ok).toBe(true);
        },
    );
    it('accepts OLE bytes for legacy .ppt', () => {
        expect(validatePresentationBytes(OLE, '.ppt').ok).toBe(true);
    });
    it('rejects mismatched containers', () => {
        expect(validatePresentationBytes(OLE, '.pptx').ok).toBe(false);
        expect(validatePresentationBytes(ZIP, '.ppt').ok).toBe(false);
        expect(
            validatePresentationBytes(new TextEncoder().encode('hello'), '.pptx').ok,
        ).toBe(false);
    });
    it('rejects empty and oversized byte arrays', () => {
        expect(validatePresentationBytes(new Uint8Array(), '.pptx').ok).toBe(false);
        const big = new Uint8Array(CONFIG.MAX_FILE_BYTES + 1);
        big.set(ZIP);
        expect(validatePresentationBytes(big, '.pptx').ok).toBe(false);
    });
});

describe('displayFileName', () => {
    it('trims and strips control characters', () => {
        expect(displayFileName('  Test\u0000 Deck.pptx\n')).toBe('Test Deck.pptx');
    });
    it('falls back for empty names and caps length', () => {
        expect(displayFileName('   ')).toBe(CONFIG.DEFAULT_FILE_NAME);
        expect(displayFileName('a'.repeat(500)).length).toBe(CONFIG.MAX_FILE_NAME_LENGTH);
    });
});

describe('downloadFileName', () => {
    it.each([
        ['Test Deck.pptx', 'Test Deck.pptx'],
        ['Test Deck.ppsx', 'Test Deck.pptx'],
        ['Test Deck.ppt', 'Test Deck.pptx'],
        ['Test Deck', 'Test Deck.pptx'],
        ['../Test Deck.pptx', '..-Test Deck.pptx'],
        ['folder/Test Deck.pptx', 'folder-Test Deck.pptx'],
        ['.pptx', 'Untitled presentation.pptx'],
        ['', 'Untitled presentation.pptx'],
    ])('%s -> %s', (name, expected) => {
        expect(downloadFileName(name)).toBe(expected);
    });
});

describe('formatBytes', () => {
    it.each([
        [0, '0 B'],
        [512, '512 B'],
        [1024, '1.0 KiB'],
        [1536, '1.5 KiB'],
        [50 * 1024 * 1024, '50.0 MiB'],
        [-1, '0 B'],
        [Number.NaN, '0 B'],
    ])('%s -> %s', (bytes, expected) => {
        expect(formatBytes(bytes)).toBe(expected);
    });
});
