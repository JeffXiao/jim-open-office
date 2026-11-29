/**
 * Unit tests for optional Google sign-in (src/auth.ts).
 * The security-relevant logic is pure — reading a user out of a Google ID
 * token (JWT) — so it is tested without a browser: malformed tokens, wrong
 * issuers, and expired tokens must all come back null, never throw.
 * Session storage is a small Map-backed stub; the GIS script itself
 * (window.google) is stubbed per test where the browser-only helpers need it.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import {
    clearStoredCredential,
    decodeCredential,
    disableGoogleAutoSelect,
    isSignInConfigured,
    loadStoredUser,
    promptGoogleSignIn,
    renderGoogleButton,
    storeCredential,
    waitForGoogleSignIn,
} from '../../src/auth';
import { CONFIG } from '../../src/config';

/** Build an unsigned JWT from a payload (signature is never checked here). */
function makeToken(payload: Record<string, unknown>): string {
    const encode = (value: unknown): string =>
        Buffer.from(JSON.stringify(value)).toString('base64url');
    return `${encode({ alg: 'none', typ: 'JWT' })}.${encode(payload)}.sig`;
}

/** Build an unsigned JWT from a raw payload text (signature is never checked here). */
function makeTokenFromPayloadText(text: string): string {
    const encode = (value: string): string => Buffer.from(value).toString('base64url');
    return `${encode('{"alg":"none","typ":"JWT"}')}.${encode(text)}.sig`;
}

function validPayload(overrides: Record<string, unknown> = {}): Record<string, unknown> {
    return {
        iss: 'https://accounts.google.com',
        exp: Math.floor(Date.now() / 1000) + 3600,
        name: 'Test User',
        email: 'user@example.com',
        picture: 'https://example.com/pic.jpg',
        ...overrides,
    };
}

/** Map-backed sessionStorage stub. */
function installSessionStorage(): Map<string, string> {
    const store = new Map<string, string>();
    vi.stubGlobal('sessionStorage', {
        getItem: (key: string): string | null => store.get(key) ?? null,
        setItem: (key: string, value: string): void => {
            store.set(key, value);
        },
        removeItem: (key: string): void => {
            store.delete(key);
        },
    });
    return store;
}

describe('decodeCredential', () => {
    it('reads name, email, and picture from a valid token', () => {
        expect(decodeCredential(makeToken(validPayload()))).toEqual({
            name: 'Test User',
            email: 'user@example.com',
            picture: 'https://example.com/pic.jpg',
        });
    });

    it('accepts the bare accounts.google.com issuer too', () => {
        const token = makeToken(validPayload({ iss: 'accounts.google.com' }));
        expect(decodeCredential(token)?.email).toBe('user@example.com');
    });

    it('defaults a missing picture to an empty string', () => {
        const payload = validPayload();
        delete payload['picture'];
        expect(decodeCredential(makeToken(payload))).toEqual({
            name: 'Test User',
            email: 'user@example.com',
            picture: '',
        });
    });

    it('rejects a token from another issuer', () => {
        expect(decodeCredential(makeToken(validPayload({ iss: 'https://evil.example' })))).toBeNull();
    });

    it('rejects an expired token', () => {
        const expired = validPayload({ exp: Math.floor(Date.now() / 1000) - 60 });
        expect(decodeCredential(makeToken(expired))).toBeNull();
    });

    it('rejects a token with no expiry, or a non-numeric expiry', () => {
        const noExpiry = validPayload();
        delete noExpiry['exp'];
        expect(decodeCredential(makeToken(noExpiry))).toBeNull();
        expect(decodeCredential(makeToken(validPayload({ exp: '9999999999' })))).toBeNull();
    });

    it('rejects a token without a name or an email', () => {
        const noName = validPayload();
        delete noName['name'];
        expect(decodeCredential(makeToken(noName))).toBeNull();
        const noEmail = validPayload();
        delete noEmail['email'];
        expect(decodeCredential(makeToken(noEmail))).toBeNull();
        expect(decodeCredential(makeToken(validPayload({ name: 42 })))).toBeNull();
    });

    it('rejects a payload that is not a JSON object', () => {
        expect(decodeCredential(makeTokenFromPayloadText('null'))).toBeNull();
        expect(decodeCredential(makeTokenFromPayloadText('"x"'))).toBeNull();
        expect(decodeCredential(makeTokenFromPayloadText('123'))).toBeNull();
    });

    it('defaults a non-string picture to an empty string', () => {
        expect(decodeCredential(makeToken(validPayload({ picture: 42 })))).toEqual({
            name: 'Test User',
            email: 'user@example.com',
            picture: '',
        });
    });

    it('passes empty-string name and email through (they are strings)', () => {
        expect(decodeCredential(makeToken(validPayload({ name: '' })))).toEqual({
            name: '',
            email: 'user@example.com',
            picture: 'https://example.com/pic.jpg',
        });
        expect(decodeCredential(makeToken(validPayload({ email: '' })))).toEqual({
            name: 'Test User',
            email: '',
            picture: 'https://example.com/pic.jpg',
        });
    });

    it('treats expiry exactly at now as expired', () => {
        const now = 1_800_000_000_000;
        const nowSpy = vi.spyOn(Date, 'now').mockReturnValue(now);
        try {
            // exp is seconds: exp * 1000 === Date.now() counts as expired.
            expect(decodeCredential(makeToken(validPayload({ exp: now / 1000 })))).toBeNull();
            // One second later is still valid — the boundary is exact.
            expect(
                decodeCredential(makeToken(validPayload({ exp: now / 1000 + 1 }))),
            ).not.toBeNull();
        } finally {
            nowSpy.mockRestore();
        }
    });

    it('rejects an empty credential and an empty payload segment', () => {
        expect(decodeCredential('')).toBeNull();
        expect(decodeCredential('header..sig')).toBeNull();
        expect(decodeCredential('..')).toBeNull();
    });

    it('rejects malformed tokens instead of throwing', () => {
        expect(decodeCredential('not-a-token')).toBeNull();
        expect(decodeCredential('a.b')).toBeNull();
        expect(decodeCredential('a.b.c.d')).toBeNull();
        expect(decodeCredential('!!!.@@@.###')).toBeNull();
        const notJson = `header.${Buffer.from('not json').toString('base64url')}.sig`;
        expect(decodeCredential(notJson)).toBeNull();
        const arrayPayload = `header.${Buffer.from('[1,2]').toString('base64url')}.sig`;
        expect(decodeCredential(arrayPayload)).toBeNull();
    });
});

describe('stored credential', () => {
    beforeEach(() => {
        installSessionStorage();
    });

    afterEach(() => {
        vi.unstubAllGlobals();
    });

    it('stores a credential and loads the user back from it', () => {
        storeCredential(makeToken(validPayload()));
        expect(loadStoredUser()).toEqual({
            name: 'Test User',
            email: 'user@example.com',
            picture: 'https://example.com/pic.jpg',
        });
    });

    it('forgets the user on sign-out', () => {
        storeCredential(makeToken(validPayload()));
        clearStoredCredential();
        expect(loadStoredUser()).toBeNull();
    });

    it('loads null when nothing is stored, or the stored JSON is garbage', () => {
        expect(loadStoredUser()).toBeNull();
        vi.stubGlobal('sessionStorage', {
            getItem: (): string => 'not json{{{',
            setItem: (): void => undefined,
            removeItem: (): void => undefined,
        });
        expect(loadStoredUser()).toBeNull();
    });

    it('loads null when the stored object has no credential string', () => {
        vi.stubGlobal('sessionStorage', {
            getItem: (): string => JSON.stringify({ nope: true }),
            setItem: (): void => undefined,
            removeItem: (): void => undefined,
        });
        expect(loadStoredUser()).toBeNull();
    });

    it('loads null when the stored credential has expired', () => {
        const expired = validPayload({ exp: Math.floor(Date.now() / 1000) - 60 });
        storeCredential(makeToken(expired));
        expect(loadStoredUser()).toBeNull();
    });

    it('storing does not throw when sessionStorage itself throws', () => {
        vi.stubGlobal('sessionStorage', {
            getItem: (): string | null => null,
            setItem: (): void => {
                throw new Error('storage full');
            },
            removeItem: (): void => {
                throw new Error('storage unavailable');
            },
        });
        expect(() => storeCredential(makeToken(validPayload()))).not.toThrow();
        expect(() => clearStoredCredential()).not.toThrow();
        expect(loadStoredUser()).toBeNull();
    });
});

describe('stored credential storage details', () => {
    let store: Map<string, string>;

    beforeEach(() => {
        store = installSessionStorage();
    });

    afterEach(() => {
        vi.unstubAllGlobals();
    });

    it('reads the credential from AUTH_STORAGE_KEY specifically', () => {
        const token = makeToken(validPayload());
        // A valid credential under any other key is invisible.
        store.set('some-other-key', JSON.stringify({ credential: token }));
        expect(loadStoredUser()).toBeNull();
        store.set(CONFIG.AUTH_STORAGE_KEY, JSON.stringify({ credential: token }));
        expect(loadStoredUser()?.email).toBe('user@example.com');
    });

    it('reads sessionStorage, not localStorage', () => {
        const token = makeToken(validPayload());
        vi.stubGlobal('localStorage', {
            getItem: (): string => JSON.stringify({ credential: token }),
            setItem: (): void => undefined,
            removeItem: (): void => undefined,
        });
        // localStorage holds a valid credential, sessionStorage is empty.
        expect(loadStoredUser()).toBeNull();
        // And a localStorage that throws cannot break a sessionStorage read.
        vi.stubGlobal('localStorage', {
            getItem: (): string => {
                throw new Error('localStorage unavailable');
            },
            setItem: (): void => undefined,
            removeItem: (): void => undefined,
        });
        store.set(CONFIG.AUTH_STORAGE_KEY, JSON.stringify({ credential: token }));
        expect(loadStoredUser()?.email).toBe('user@example.com');
    });

    it('loads null when getItem itself throws', () => {
        vi.stubGlobal('sessionStorage', {
            getItem: (): string => {
                throw new Error('storage unavailable');
            },
            setItem: (): void => undefined,
            removeItem: (): void => undefined,
        });
        expect(loadStoredUser()).toBeNull();
    });

    it.each([['null', 'null'], ['a JSON string', '"x"'], ['a JSON number', '123'], ['a JSON array', '[1,2]']])(
        'loads null for a stored JSON scalar (%s)',
        (_label, stored) => {
            store.set(CONFIG.AUTH_STORAGE_KEY, stored);
            expect(loadStoredUser()).toBeNull();
        },
    );

    it('loads null when the stored credential is not a string', () => {
        store.set(CONFIG.AUTH_STORAGE_KEY, JSON.stringify({ credential: 42 }));
        expect(loadStoredUser()).toBeNull();
    });

    it('writes JSON.stringify({ credential }) under AUTH_STORAGE_KEY', () => {
        const token = makeToken(validPayload());
        storeCredential(token);
        expect(store.get(CONFIG.AUTH_STORAGE_KEY)).toBe(JSON.stringify({ credential: token }));
        expect(store.size).toBe(1);
    });

    it('overwrites a previous credential', () => {
        storeCredential(makeToken(validPayload({ email: 'first@example.com' })));
        const second = makeToken(validPayload({ email: 'second@example.com' }));
        storeCredential(second);
        expect(store.size).toBe(1);
        expect(store.get(CONFIG.AUTH_STORAGE_KEY)).toBe(JSON.stringify({ credential: second }));
        expect(loadStoredUser()?.email).toBe('second@example.com');
    });

    it('stores an empty-string credential as JSON, and it loads as null', () => {
        storeCredential('');
        expect(store.get(CONFIG.AUTH_STORAGE_KEY)).toBe(JSON.stringify({ credential: '' }));
        expect(loadStoredUser()).toBeNull();
    });

    it('clearing when nothing is stored does not throw', () => {
        expect(() => clearStoredCredential()).not.toThrow();
        expect(loadStoredUser()).toBeNull();
    });

    it('clearing removes only AUTH_STORAGE_KEY and leaves other keys', () => {
        store.set('other-key', 'keep me');
        store.set(CONFIG.AUTH_STORAGE_KEY, JSON.stringify({ credential: makeToken(validPayload()) }));
        clearStoredCredential();
        expect(store.has(CONFIG.AUTH_STORAGE_KEY)).toBe(false);
        expect(store.get('other-key')).toBe('keep me');
        expect(loadStoredUser()).toBeNull();
    });
});

describe('Google sign-in setup', () => {
    beforeEach(() => {
        vi.stubGlobal('window', { setTimeout: globalThis.setTimeout });
    });

    afterEach(() => {
        vi.unstubAllGlobals();
        vi.useRealTimers();
    });

    it('is not configured while the client ID is empty', () => {
        expect(CONFIG.GOOGLE_CLIENT_ID).toBe('');
        expect(isSignInConfigured()).toBe(false);
    });

    it('rendering the Google button returns false while unconfigured', () => {
        const slot = {} as unknown as HTMLElement;
        expect(renderGoogleButton(slot, () => undefined)).toBe(false);
    });

    it('the One Tap prompt returns false while unconfigured', () => {
        expect(promptGoogleSignIn()).toBe(false);
    });

    it('disabling auto-select does not throw when GIS never loaded', () => {
        expect(() => disableGoogleAutoSelect()).not.toThrow();
    });

    it('waits for GIS: true at once when the script is already loaded', async () => {
        vi.stubGlobal('window', {
            setTimeout: globalThis.setTimeout,
            google: { accounts: { id: {} } },
        });
        await expect(waitForGoogleSignIn()).resolves.toBe(true);
    });

    it('waits for GIS: false after the timeout when the script never loads', async () => {
        vi.useFakeTimers();
        const pending = waitForGoogleSignIn();
        await vi.advanceTimersByTimeAsync(CONFIG.GIS_WAIT_TIMEOUT_MS + 1000);
        await expect(pending).resolves.toBe(false);
    });

    it('waits for GIS: true when the script appears after a delay', async () => {
        const pending = waitForGoogleSignIn();
        window.setTimeout(() => {
            vi.stubGlobal('window', {
                setTimeout: globalThis.setTimeout,
                google: { accounts: { id: {} } },
            });
        }, 200);
        await expect(pending).resolves.toBe(true);
    });

    it('waits for GIS: keeps polling when google exists but accounts is missing', async () => {
        vi.useFakeTimers();
        vi.stubGlobal('window', {
            setTimeout: globalThis.setTimeout,
            google: {},
        });
        const pending = waitForGoogleSignIn();
        await vi.advanceTimersByTimeAsync(CONFIG.GIS_WAIT_TIMEOUT_MS + 1000);
        await expect(pending).resolves.toBe(false);
    });

    it('waits for GIS: keeps polling when accounts exists but id is missing', async () => {
        vi.useFakeTimers();
        vi.stubGlobal('window', {
            setTimeout: globalThis.setTimeout,
            google: { accounts: {} },
        });
        const pending = waitForGoogleSignIn();
        await vi.advanceTimersByTimeAsync(CONFIG.GIS_WAIT_TIMEOUT_MS + 1000);
        await expect(pending).resolves.toBe(false);
    });

    it('waits for GIS: the timeout boundary is exact', async () => {
        vi.useFakeTimers();
        const pending = waitForGoogleSignIn();
        let settled = false;
        void pending.then(() => {
            settled = true;
        });
        await vi.advanceTimersByTimeAsync(CONFIG.GIS_WAIT_TIMEOUT_MS - 100);
        await Promise.resolve();
        await Promise.resolve();
        expect(settled).toBe(false);
        await vi.advanceTimersByTimeAsync(100);
        await expect(pending).resolves.toBe(false);
    });
});

/**
 * The configured paths (render / prompt / disableAutoSelect) are
 * unreachable with the real config — its client ID is empty — so these
 * tests load a fresh copy of auth.ts with the config module mocked to
 * carry a non-empty client ID. The mock is per dynamic import only;
 * the statically imported module above keeps the real config.
 *
 * Not covered here, by design: "sign-in never gates the sheet" is an
 * app-level property (the button never blocks the workbook), not
 * something this module can show — that belongs to a browser harness.
 */
describe('Google sign-in when configured', () => {
    /** Fresh auth.ts whose CONFIG.GOOGLE_CLIENT_ID is non-empty. */
    async function loadConfiguredAuth(): Promise<typeof import('../../src/auth')> {
        vi.resetModules();
        vi.doMock('../../src/config', async (importOriginal) => {
            const actual = await importOriginal<typeof import('../../src/config')>();
            return {
                CONFIG: Object.freeze({
                    ...actual.CONFIG,
                    GOOGLE_CLIENT_ID: 'test-client.apps.googleusercontent.com',
                }),
            };
        });
        return import('../../src/auth');
    }

    /** Stub window.google with mock GIS methods. */
    function installGoogleId(overrides: Record<string, unknown> = {}): {
        initialize: ReturnType<typeof vi.fn>;
        renderButton: ReturnType<typeof vi.fn>;
        prompt: ReturnType<typeof vi.fn>;
        disableAutoSelect: ReturnType<typeof vi.fn>;
    } {
        const googleId = {
            initialize: vi.fn(),
            renderButton: vi.fn(),
            prompt: vi.fn(),
            disableAutoSelect: vi.fn(),
            ...overrides,
        };
        vi.stubGlobal('window', {
            setTimeout: globalThis.setTimeout,
            google: { accounts: { id: googleId } },
        });
        return googleId;
    }

    beforeEach(() => {
        vi.spyOn(console, 'error').mockImplementation(() => undefined);
    });

    afterEach(() => {
        vi.unstubAllGlobals();
        vi.doUnmock('../../src/config');
        vi.resetModules();
        vi.restoreAllMocks();
    });

    it('is configured once a client ID is present', async () => {
        const auth = await loadConfiguredAuth();
        expect(auth.isSignInConfigured()).toBe(true);
    });

    it('renders the button with the client ID, callback, and no auto-select', async () => {
        const auth = await loadConfiguredAuth();
        const googleId = installGoogleId();
        const onCredential = vi.fn();
        const slot = {} as unknown as HTMLElement;
        expect(auth.renderGoogleButton(slot, onCredential)).toBe(true);
        expect(googleId.initialize).toHaveBeenCalledOnce();
        const initArg = googleId.initialize.mock.calls[0]?.[0] as {
            client_id: string;
            callback: (response: { credential: string }) => void;
            auto_select: boolean;
        };
        expect(initArg.client_id).toBe('test-client.apps.googleusercontent.com');
        expect(initArg.auto_select).toBe(false);
        expect(typeof initArg.callback).toBe('function');
        expect(googleId.renderButton).toHaveBeenCalledWith(slot, {
            theme: 'outline',
            size: 'medium',
            text: 'signin_with',
            shape: 'rectangular',
        });
    });

    it('passes the credential from the GIS callback to onCredential', async () => {
        const auth = await loadConfiguredAuth();
        const googleId = installGoogleId();
        const onCredential = vi.fn();
        auth.renderGoogleButton({} as unknown as HTMLElement, onCredential);
        const initArg = googleId.initialize.mock.calls[0]?.[0] as {
            callback: (response: { credential: string }) => void;
        };
        initArg.callback({ credential: 'tok-123' });
        expect(onCredential).toHaveBeenCalledWith('tok-123');
    });

    it('returns false when initialize throws', async () => {
        const auth = await loadConfiguredAuth();
        installGoogleId({
            initialize: vi.fn(() => {
                throw new Error('GIS down');
            }),
        });
        expect(auth.renderGoogleButton({} as unknown as HTMLElement, () => undefined)).toBe(
            false,
        );
    });

    it('returns false when renderButton throws', async () => {
        const auth = await loadConfiguredAuth();
        installGoogleId({
            renderButton: vi.fn(() => {
                throw new Error('no slot');
            }),
        });
        expect(auth.renderGoogleButton({} as unknown as HTMLElement, () => undefined)).toBe(
            false,
        );
    });

    it('shows the One Tap prompt and returns true', async () => {
        const auth = await loadConfiguredAuth();
        const googleId = installGoogleId();
        expect(auth.promptGoogleSignIn()).toBe(true);
        expect(googleId.prompt).toHaveBeenCalledOnce();
    });

    it('returns false when prompt throws', async () => {
        const auth = await loadConfiguredAuth();
        installGoogleId({
            prompt: vi.fn(() => {
                throw new Error('prompt blocked');
            }),
        });
        expect(auth.promptGoogleSignIn()).toBe(false);
    });

    it('disables auto-select when GIS is loaded', async () => {
        const auth = await loadConfiguredAuth();
        const googleId = installGoogleId();
        auth.disableGoogleAutoSelect();
        expect(googleId.disableAutoSelect).toHaveBeenCalledOnce();
    });

    it('swallows a throwing disableAutoSelect', async () => {
        const auth = await loadConfiguredAuth();
        installGoogleId({
            disableAutoSelect: vi.fn(() => {
                throw new Error('GIS down');
            }),
        });
        expect(() => auth.disableGoogleAutoSelect()).not.toThrow();
    });

    it('does not throw when google exists but accounts/id is missing', async () => {
        const auth = await loadConfiguredAuth();
        vi.stubGlobal('window', {
            setTimeout: globalThis.setTimeout,
            google: { accounts: {} },
        });
        expect(() => auth.disableGoogleAutoSelect()).not.toThrow();
        vi.stubGlobal('window', { setTimeout: globalThis.setTimeout, google: {} });
        expect(() => auth.disableGoogleAutoSelect()).not.toThrow();
    });
});
