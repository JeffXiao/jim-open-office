/**
 * Unit tests for the pure toolbar-action check in src/ui.ts.
 *
 * isToolbarAction is the only pure function in the shell module: the rest
 * of ui.ts is DOM-bound (toolbar wiring, dialogs, focus handling) and is
 * covered by the Playwright main harness instead, so it has no unit tests.
 * Importing ui.ts here is safe — the module touches the DOM only inside
 * createShell(), never at import time.
 */
import { describe, expect, it } from 'vitest';
import { isToolbarAction, readUnsavedChangesChoice } from '../../src/ui';

describe('isToolbarAction', () => {
    it('accepts every toolbar action the shell handles', () => {
        for (const action of ['open', 'export', 'reset', 'solver', 'signin', 'signout']) {
            expect(isToolbarAction(action)).toBe(true);
        }
    });

    it('rejects the removed Conditional formatting toolbar action', () => {
        // The 'format' button was removed when the entry moved inside the
        // color popups (Nov 29); a stray data-action="format" must be ignored.
        expect(isToolbarAction('format')).toBe(false);
    });

    it('rejects null, empty, and unknown strings', () => {
        expect(isToolbarAction(null)).toBe(false);
        expect(isToolbarAction('')).toBe(false);
        expect(isToolbarAction('save')).toBe(false);
        expect(isToolbarAction('unknown')).toBe(false);
    });

    it('is case-sensitive and whitespace-sensitive', () => {
        expect(isToolbarAction('Open')).toBe(false);
        expect(isToolbarAction('SOLVER')).toBe(false);
        expect(isToolbarAction(' solver')).toBe(false);
        expect(isToolbarAction('solver ')).toBe(false);
    });
});

describe('readUnsavedChangesChoice', () => {
    it('maps each dialog button value to its choice', () => {
        expect(readUnsavedChangesChoice('save')).toBe('save');
        expect(readUnsavedChangesChoice('discard')).toBe('discard');
        expect(readUnsavedChangesChoice('cancel')).toBe('cancel');
    });

    it('treats a dismissal (empty returnValue) as Cancel, the safe choice', () => {
        // Esc, a backdrop click, or the dialog's close control leaves
        // returnValue as '' — nothing must be discarded on that path.
        expect(readUnsavedChangesChoice('')).toBe('cancel');
    });

    it('treats any unexpected value as Cancel rather than discarding work', () => {
        expect(readUnsavedChangesChoice('confirm')).toBe('cancel');
        expect(readUnsavedChangesChoice('reset')).toBe('cancel');
        expect(readUnsavedChangesChoice('SAVE')).toBe('cancel');
    });
});
