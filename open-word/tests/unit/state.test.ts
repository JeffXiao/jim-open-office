import { describe, expect, it, vi } from 'vitest';
import { DocumentState } from '../../src/state';
import { CONFIG } from '../../src/config';

describe('DocumentState', () => {
    it('starts busy with the default document name', () => {
        const state = new DocumentState();
        expect(state.snapshot.fileName).toBe(CONFIG.DEFAULT_FILE_NAME);
        expect(state.snapshot.busy).toBe(true);
        expect(state.snapshot.dirty).toBe(false);
        expect(state.snapshot.pageCount).toBe(0);
        expect(state.snapshot.pendingAction).toBeNull();
    });

    it('documentLoaded clears dirty, busy, and pending action', () => {
        const state = new DocumentState();
        state.setDirty(true);
        state.setPendingAction('open');
        state.documentLoaded('Report.docx', 'Opened.');
        expect(state.snapshot).toMatchObject({
            fileName: 'Report.docx',
            dirty: false,
            busy: false,
            pendingAction: null,
            status: 'Opened.',
            statusIsError: false,
        });
    });

    it('documentLoaded caps and cleans the file name', () => {
        const state = new DocumentState();
        state.documentLoaded(`  ${'a'.repeat(500)}.docx  `, 'Opened.');
        expect(state.snapshot.fileName.length).toBe(CONFIG.MAX_FILE_NAME_LENGTH);
    });

    it('notifies subscribers once per change and supports unsubscribe', () => {
        const state = new DocumentState();
        const listener = vi.fn();
        const unsubscribe = state.subscribe(listener);
        state.setStatus('Hello');
        expect(listener).toHaveBeenCalledTimes(1);
        expect(listener.mock.calls[0][0].status).toBe('Hello');
        unsubscribe();
        state.setStatus('Again');
        expect(listener).toHaveBeenCalledTimes(1);
    });

    it('setDirty only notifies on an actual change', () => {
        const state = new DocumentState();
        const listener = vi.fn();
        state.subscribe(listener);
        state.setDirty(false);
        expect(listener).not.toHaveBeenCalled();
        state.setDirty(true);
        state.setDirty(true);
        expect(listener).toHaveBeenCalledTimes(1);
        expect(state.needsReplaceConfirmation()).toBe(true);
        state.setDirty(false);
        expect(state.needsReplaceConfirmation()).toBe(false);
    });

    it('setPageCount floors, clamps, and ignores non-finite counts', () => {
        const state = new DocumentState();
        state.setPageCount(3.9);
        expect(state.snapshot.pageCount).toBe(3);
        state.setPageCount(-2);
        expect(state.snapshot.pageCount).toBe(0);
        state.setPageCount(Number.NaN);
        expect(state.snapshot.pageCount).toBe(0);
        state.setPageCount(Number.POSITIVE_INFINITY);
        expect(state.snapshot.pageCount).toBe(0);
    });

    it('setError marks the status as an error and clears busy', () => {
        const state = new DocumentState();
        state.setBusy(true, 'Working…');
        state.setError('Broken.');
        expect(state.snapshot).toMatchObject({
            status: 'Broken.',
            statusIsError: true,
            busy: false,
        });
    });

    it('setStatus clears a previous error flag', () => {
        const state = new DocumentState();
        state.setError('Broken.');
        state.setStatus('Fine.');
        expect(state.snapshot.statusIsError).toBe(false);
    });

    it('setBusy without a status keeps the current status', () => {
        const state = new DocumentState();
        state.setStatus('Ready.');
        state.setBusy(true);
        expect(state.snapshot.status).toBe('Ready.');
        expect(state.snapshot.busy).toBe(true);
    });

    it('tracks the pending replacement action', () => {
        const state = new DocumentState();
        state.setPendingAction('new');
        expect(state.snapshot.pendingAction).toBe('new');
        state.setPendingAction(null);
        expect(state.snapshot.pendingAction).toBeNull();
    });
});
