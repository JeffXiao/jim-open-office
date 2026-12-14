import { describe, expect, it } from 'vitest';
import { CONFIG } from '../../src/config';
import { unpackSavedDocument } from '../../src/storage';
import { makeDocxBytes, makeZipBytes } from './zip-fixture';

const NOW = 1_800_000_000_000;

function validRecord() {
    return {
        bytes: makeDocxBytes(),
        fileName: 'Report.docx',
        savedAt: NOW - 1000,
    };
}

describe('unpackSavedDocument', () => {
    it('accepts a well-formed record', () => {
        const unpacked = unpackSavedDocument(validRecord(), NOW);
        expect(unpacked?.fileName).toBe('Report.docx');
        expect(unpacked?.savedAt).toBe(NOW - 1000);
        expect(unpacked?.bytes.length).toBeGreaterThan(0);
    });

    it('accepts ArrayBuffer bytes', () => {
        const record = validRecord();
        const unpacked = unpackSavedDocument(
            { ...record, bytes: record.bytes.buffer },
            NOW,
        );
        expect(unpacked).not.toBeNull();
    });

    it('rejects non-objects', () => {
        expect(unpackSavedDocument(null, NOW)).toBeNull();
        expect(unpackSavedDocument(undefined, NOW)).toBeNull();
        expect(unpackSavedDocument('Report.docx', NOW)).toBeNull();
        expect(unpackSavedDocument(42, NOW)).toBeNull();
    });

    it('rejects missing or wrong-typed bytes', () => {
        expect(unpackSavedDocument({ ...validRecord(), bytes: undefined }, NOW)).toBeNull();
        expect(unpackSavedDocument({ ...validRecord(), bytes: 'PK' }, NOW)).toBeNull();
        expect(
            unpackSavedDocument({ ...validRecord(), bytes: new Uint8Array([]) }, NOW),
        ).toBeNull();
    });

    it('rejects bytes that are not a Word package', () => {
        const text = new TextEncoder().encode('not a document at all');
        expect(unpackSavedDocument({ ...validRecord(), bytes: text }, NOW)).toBeNull();
        const zipNotWord = makeZipBytes([{ name: 'hello.txt' }]);
        expect(unpackSavedDocument({ ...validRecord(), bytes: zipNotWord }, NOW)).toBeNull();
    });

    it('rejects a zip-bomb record', () => {
        const bomb = makeDocxBytes([
            { name: 'word/media/huge.bin', uncompressedSize: CONFIG.MAX_UNCOMPRESSED_BYTES + 1 },
        ]);
        expect(unpackSavedDocument({ ...validRecord(), bytes: bomb }, NOW)).toBeNull();
    });

    it('rejects missing, blank, or non-string file names', () => {
        expect(unpackSavedDocument({ ...validRecord(), fileName: '' }, NOW)).toBeNull();
        expect(unpackSavedDocument({ ...validRecord(), fileName: '   ' }, NOW)).toBeNull();
        expect(unpackSavedDocument({ ...validRecord(), fileName: 7 }, NOW)).toBeNull();
        expect(
            unpackSavedDocument({ ...validRecord(), fileName: undefined }, NOW),
        ).toBeNull();
    });

    it('caps a stored file name', () => {
        const unpacked = unpackSavedDocument(
            { ...validRecord(), fileName: `${'a'.repeat(500)}.docx` },
            NOW,
        );
        expect(unpacked?.fileName.length).toBe(CONFIG.MAX_FILE_NAME_LENGTH);
    });

    it('rejects implausible timestamps', () => {
        expect(unpackSavedDocument({ ...validRecord(), savedAt: 0 }, NOW)).toBeNull();
        expect(unpackSavedDocument({ ...validRecord(), savedAt: -1 }, NOW)).toBeNull();
        expect(
            unpackSavedDocument({ ...validRecord(), savedAt: Number.NaN }, NOW),
        ).toBeNull();
        expect(unpackSavedDocument({ ...validRecord(), savedAt: 'now' }, NOW)).toBeNull();
        expect(
            unpackSavedDocument(
                { ...validRecord(), savedAt: NOW + CONFIG.MAX_TIMESTAMP_FUTURE_SKEW_MS + 1 },
                NOW,
            ),
        ).toBeNull();
    });

    it('accepts a timestamp within the future-skew allowance', () => {
        const unpacked = unpackSavedDocument(
            { ...validRecord(), savedAt: NOW + CONFIG.MAX_TIMESTAMP_FUTURE_SKEW_MS },
            NOW,
        );
        expect(unpacked).not.toBeNull();
    });
});
