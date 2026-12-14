import { describe, expect, it } from 'vitest';
import { ACCEPTED_EXTENSIONS, CONFIG, FILE_INPUT_ACCEPT } from '../../src/config';

describe('Open PPT config', () => {
    it('uses the official Open PPT name', () => {
        expect(CONFIG.APP_NAME).toBe('Open PPT');
        expect(CONFIG.DEFAULT_FILE_NAME).toContain('presentation.pptx');
    });

    it('keeps security limits bounded and ordered', () => {
        expect(CONFIG.MAX_FILE_BYTES).toBe(50 * 1024 * 1024);
        expect(CONFIG.MAX_UNCOMPRESSED_BYTES).toBeGreaterThan(CONFIG.MAX_FILE_BYTES);
        expect(CONFIG.MAX_ZIP_ENTRIES).toBeGreaterThan(0);
        expect(CONFIG.MAX_SLIDES).toBeGreaterThan(0);
        expect(CONFIG.MAX_SHAPES).toBeGreaterThan(CONFIG.MAX_SLIDES);
        expect(Object.isFrozen(CONFIG)).toBe(true);
    });

    it('accepts the PowerPoint family only', () => {
        expect([...ACCEPTED_EXTENSIONS]).toEqual([
            '.pptx',
            '.ppsx',
            '.pptm',
            '.potx',
            '.ppt',
        ]);
        expect(FILE_INPUT_ACCEPT).toBe('.pptx,.ppsx,.pptm,.potx,.ppt');
    });
});
