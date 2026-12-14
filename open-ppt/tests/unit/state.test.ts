import { describe, expect, it, vi } from 'vitest';
import { CONFIG } from '../../src/config';
import { PresentationState } from '../../src/state';

describe('PresentationState', () => {
    it('starts busy with the default Open PPT deck name', () => {
        const state = new PresentationState();
        expect(state.snapshot.fileName).toBe(CONFIG.DEFAULT_FILE_NAME);
        expect(state.snapshot.busy).toBe(true);
        expect(state.snapshot.dirty).toBe(false);
        expect(state.needsReplaceConfirmation()).toBe(false);
    });

    it('deckLoaded clears dirty/pending/busy and records slides', () => {
        const state = new PresentationState();
        state.setDirty(true);
        state.setPendingAction('new');
        state.deckLoaded('Test Deck.pptx', 3, 'Opened.');
        expect(state.snapshot).toMatchObject({
            fileName: 'Test Deck.pptx',
            dirty: false,
            slideCount: 3,
            status: 'Opened.',
            pendingAction: null,
            busy: false,
        });
    });

    it('only a dirty deck needs replace confirmation', () => {
        const state = new PresentationState();
        state.deckLoaded('deck.pptx', 1, 'Ready.');
        expect(state.needsReplaceConfirmation()).toBe(false);
        state.setDirty(true);
        expect(state.needsReplaceConfirmation()).toBe(true);
        state.setDirty(false);
        expect(state.needsReplaceConfirmation()).toBe(false);
    });

    it('clamps slide counts to non-negative integers', () => {
        const state = new PresentationState();
        state.setSlideCount(2.9);
        expect(state.snapshot.slideCount).toBe(2);
        state.setSlideCount(-4);
        expect(state.snapshot.slideCount).toBe(0);
    });

    it('notifies subscribers once per change and supports unsubscribe', () => {
        const state = new PresentationState();
        const listener = vi.fn();
        const unsubscribe = state.subscribe(listener);
        state.setStatus('Ready.');
        state.setDirty(false); // no change -> no notification
        expect(listener).toHaveBeenCalledTimes(1);
        unsubscribe();
        state.setStatus('Again.');
        expect(listener).toHaveBeenCalledTimes(1);
    });

    it('errors clear busy and mark the status as an error', () => {
        const state = new PresentationState();
        state.setError('Bad file.');
        expect(state.snapshot.statusIsError).toBe(true);
        expect(state.snapshot.busy).toBe(false);
        state.setStatus('Recovered.');
        expect(state.snapshot.statusIsError).toBe(false);
    });
});
