import { describe, expect, it } from 'vitest';
import { CONFIG } from '../../src/config';
import { unpackSavedPresentation } from '../../src/storage';

const ZIP = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 1, 2, 3]);
const NOW = 1_800_000_000_000;

describe('unpackSavedPresentation', () => {
    it('accepts a well-formed record', () => {
        expect(
            unpackSavedPresentation(
                { bytes: ZIP, fileName: 'Test Deck.pptx', savedAt: NOW - 1000 },
                NOW,
            ),
        ).toEqual({ bytes: ZIP, fileName: 'Test Deck.pptx', savedAt: NOW - 1000 });
    });

    it('accepts ArrayBuffer bytes and caps the file name', () => {
        const result = unpackSavedPresentation(
            { bytes: ZIP.buffer, fileName: 'a'.repeat(500), savedAt: NOW },
            NOW,
        );
        expect(result?.bytes).toEqual(ZIP);
        expect(result?.fileName.length).toBe(CONFIG.MAX_FILE_NAME_LENGTH);
    });

    it.each([
        ['null', null],
        ['undefined', undefined],
        ['string', 'deck'],
        ['number', 42],
        ['empty object', {}],
        ['missing bytes', { fileName: 'deck.pptx', savedAt: NOW }],
        ['empty bytes', { bytes: new Uint8Array(), fileName: 'deck.pptx', savedAt: NOW }],
        [
            'non-ZIP bytes',
            { bytes: new Uint8Array([1, 2, 3, 4]), fileName: 'deck.pptx', savedAt: NOW },
        ],
        ['missing name', { bytes: ZIP, savedAt: NOW }],
        ['blank name', { bytes: ZIP, fileName: '  ', savedAt: NOW }],
        ['numeric name', { bytes: ZIP, fileName: 7, savedAt: NOW }],
        ['missing timestamp', { bytes: ZIP, fileName: 'deck.pptx' }],
        ['zero timestamp', { bytes: ZIP, fileName: 'deck.pptx', savedAt: 0 }],
        ['negative timestamp', { bytes: ZIP, fileName: 'deck.pptx', savedAt: -5 }],
        ['NaN timestamp', { bytes: ZIP, fileName: 'deck.pptx', savedAt: Number.NaN }],
        [
            'far-future timestamp',
            {
                bytes: ZIP,
                fileName: 'deck.pptx',
                savedAt: NOW + CONFIG.MAX_TIMESTAMP_FUTURE_SKEW_MS + 1,
            },
        ],
    ])('rejects %s', (_label, stored) => {
        expect(unpackSavedPresentation(stored, NOW)).toBeNull();
    });

    it('rejects oversized stored bytes', () => {
        const big = new Uint8Array(CONFIG.MAX_FILE_BYTES + 1);
        big.set(ZIP);
        expect(
            unpackSavedPresentation({ bytes: big, fileName: 'deck.pptx', savedAt: NOW }, NOW),
        ).toBeNull();
    });

    it('allows small clock skew', () => {
        expect(
            unpackSavedPresentation(
                { bytes: ZIP, fileName: 'deck.pptx', savedAt: NOW + 60_000 },
                NOW,
            ),
        ).not.toBeNull();
    });
});
