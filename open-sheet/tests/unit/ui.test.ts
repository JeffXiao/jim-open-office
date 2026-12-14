/**
 * Unit tests for the pure helpers in src/ui.ts.
 *
 * isToolbarAction, readUnsavedChangesChoice, and
 * solverSaveSnapshotsEqual are the only pure functions in the shell
 * module: the rest of ui.ts is DOM-bound (toolbar wiring, dialogs,
 * focus handling) and is covered by the Playwright main harness
 * instead, so it has no unit tests. Importing ui.ts here is safe —
 * the module touches the DOM only inside createShell(), never at
 * import time.
 */
import { describe, expect, it } from 'vitest';
import {
    isToolbarAction,
    readUnsavedChangesChoice,
    solverSaveSnapshotsEqual,
    type SolverSaveSnapshot,
} from '../../src/ui';

describe('isToolbarAction', () => {
    it('accepts every account-toolbar action the shell handles', () => {
        for (const action of ['signin', 'signout']) {
            expect(isToolbarAction(action)).toBe(true);
        }
    });

    it('rejects the removed toolbar actions (they live in the menu bar now)', () => {
        // 'format' moved into the color popups (Nov 29); Open, Export,
        // Reset, and Solver moved into the menu bar (File > New/Open/
        // Download, Tools > Solver). A stray data-action with any of
        // those values must be ignored by the account toolbar.
        for (const action of ['format', 'open', 'export', 'reset', 'solver']) {
            expect(isToolbarAction(action)).toBe(false);
        }
    });

    it('rejects null, empty, and unknown strings', () => {
        expect(isToolbarAction(null)).toBe(false);
        expect(isToolbarAction('')).toBe(false);
        expect(isToolbarAction('save')).toBe(false);
        expect(isToolbarAction('unknown')).toBe(false);
    });

    it('is case-sensitive and whitespace-sensitive', () => {
        expect(isToolbarAction('Signin')).toBe(false);
        expect(isToolbarAction('SIGNOUT')).toBe(false);
        expect(isToolbarAction(' signin')).toBe(false);
        expect(isToolbarAction('signout ')).toBe(false);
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

/** A saved Solver setup, used as the baseline for the equality checks. */
function baseSnapshot(): SolverSaveSnapshot {
    return {
        objective: 'BM60',
        goal: 'max',
        targetValue: '',
        changing: 'BM31:BM49',
        nonNegative: true,
        method: 'grg',
        constraints: [
            { left: 'BM31:BM49', operator: '>=', right: '0' },
            { left: 'BM50', operator: '<=', right: '1' },
        ],
        saveName: 'Sharpe',
    };
}

describe('solverSaveSnapshotsEqual', () => {
    it('an identical snapshot is equal (Save stays disabled)', () => {
        expect(solverSaveSnapshotsEqual(baseSnapshot(), baseSnapshot())).toBe(true);
    });

    it('an empty constraint list equals another empty list', () => {
        const a = baseSnapshot();
        a.constraints = [];
        const b = baseSnapshot();
        b.constraints = [];
        expect(solverSaveSnapshotsEqual(a, b)).toBe(true);
    });

    it.each([
        ['objective', { objective: 'B1' }],
        ['goal', { goal: 'min' as const }],
        ['target value', { goal: 'value' as const, targetValue: '3.5' }],
        ['changing cells', { changing: 'A1:A2' }],
        ['non-negative flag', { nonNegative: false }],
        ['method', { method: 'simplex' }],
        // Saving the same parameters under a different name is a
        // different save, so the name is part of the snapshot.
        ['save name', { saveName: 'Second' }],
    ])('a different %s makes the snapshots unequal (Save re-enables)', (_label, patch) => {
        expect(solverSaveSnapshotsEqual(baseSnapshot(), { ...baseSnapshot(), ...patch })).toBe(false);
    });

    it('a constraint added makes the snapshots unequal', () => {
        const b = baseSnapshot();
        b.constraints = [...b.constraints, { left: 'BM56', operator: '<=', right: '0.2' }];
        expect(solverSaveSnapshotsEqual(baseSnapshot(), b)).toBe(false);
    });

    it('a constraint removed makes the snapshots unequal', () => {
        const b = baseSnapshot();
        b.constraints = b.constraints.slice(0, 1);
        expect(solverSaveSnapshotsEqual(baseSnapshot(), b)).toBe(false);
    });

    it.each([
        ['left side', { left: 'A1:A2', operator: '>=', right: '0' }],
        ['operator', { left: 'BM31:BM49', operator: '<=', right: '0' }],
        ['right side', { left: 'BM31:BM49', operator: '>=', right: '1' }],
    ])('a changed constraint %s makes the snapshots unequal', (_label, changed) => {
        const b = baseSnapshot();
        b.constraints = [changed, b.constraints[1]];
        expect(solverSaveSnapshotsEqual(baseSnapshot(), b)).toBe(false);
    });

    it('the same constraints in a different order are unequal (order is part of the setup)', () => {
        const b = baseSnapshot();
        b.constraints = [b.constraints[1], b.constraints[0]];
        expect(solverSaveSnapshotsEqual(baseSnapshot(), b)).toBe(false);
    });
});
