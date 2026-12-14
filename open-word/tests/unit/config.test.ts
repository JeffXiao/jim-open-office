import { describe, expect, it } from 'vitest';
import { ACCEPTED_EXTENSIONS, CONFIG, FILE_INPUT_ACCEPT } from '../../src/config';

describe('Open Word config', () => {
    it('uses the official Open Word name', () => {
        expect(CONFIG.APP_NAME).toBe('Open Word');
        expect(CONFIG.SUITE_NAME).toBe('Jim Open Office');
        expect(CONFIG.DEFAULT_FILE_NAME).toContain('document.docx');
        expect(CONFIG.DEFAULT_TITLE).toBe('Untitled document');
    });

    it('keeps security limits bounded and ordered', () => {
        expect(CONFIG.MAX_FILE_BYTES).toBe(50 * 1024 * 1024);
        expect(CONFIG.MAX_UNCOMPRESSED_BYTES).toBeGreaterThan(CONFIG.MAX_FILE_BYTES);
        expect(CONFIG.MAX_ZIP_ENTRIES).toBeGreaterThan(0);
        expect(CONFIG.MAX_ZIP_ENTRY_NAME_LENGTH).toBeGreaterThan(0);
        expect(CONFIG.MAX_FILE_NAME_LENGTH).toBeGreaterThan(0);
        expect(Object.isFrozen(CONFIG)).toBe(true);
    });

    it('accepts .docx only in V1', () => {
        expect([...ACCEPTED_EXTENSIONS]).toEqual(['.docx']);
        expect(FILE_INPUT_ACCEPT).toBe('.docx');
        expect(Object.isFrozen(ACCEPTED_EXTENSIONS)).toBe(true);
    });

    it('names IndexedDB storage distinctly from the other apps', () => {
        expect(CONFIG.IDB_DB_NAME).toBe('open-word');
        expect(CONFIG.IDB_STORE_NAME).toBe('documents');
        expect(CONFIG.IDB_RECORD_KEY).toBe('current-document');
        expect(CONFIG.IDB_VERSION).toBe(1);
    });

    it('bounds autosave debounce and editor ready wait', () => {
        expect(CONFIG.AUTOSAVE_DEBOUNCE_MS).toBeGreaterThan(0);
        expect(CONFIG.EDITOR_READY_TIMEOUT_MS).toBeGreaterThan(CONFIG.AUTOSAVE_DEBOUNCE_MS);
        expect(CONFIG.MAX_TIMESTAMP_FUTURE_SKEW_MS).toBe(24 * 60 * 60 * 1000);
    });
});
