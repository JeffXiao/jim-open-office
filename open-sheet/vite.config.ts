import { defineConfig } from 'vite';

/**
 * assetsInlineLimit: 0 — every imported asset is emitted as its own file.
 * The toolbar icons are an SVG sprite referenced from <use href="…#id">;
 * an inlined data: URL cannot be referenced that way (the browser blocks it
 * as an unsafe load), so the sprite must be a real file.
 */
export default defineConfig({
    // Served from GitHub Pages at https://jeffxiao.github.io/jim-open-office/open-sheet/,
    // so all asset URLs must be relative to that subpath.
    base: '/jim-open-office/open-sheet/',
    build: {
        assetsInlineLimit: 0,
        // Output layout (Jeff's rule, Nov 29): all JavaScript in js/, all
        // CSS in css/, icons stay in assets/. Vite's default dumps every
        // emitted file into assets/, which hides the one CSS file among
        // ~80 JS chunks — the split keeps the built site readable the same
        // way the source tree is (src/ for code, assets/ for icons).
        rollupOptions: {
            output: {
                entryFileNames: 'js/[name]-[hash].js',
                chunkFileNames: 'js/[name]-[hash].js',
                assetFileNames: (assetInfo) => {
                    // Only CSS gets its own folder; everything else emitted
                    // (the SVG sprite) stays in assets/ as before.
                    if (assetInfo.name?.endsWith('.css')) {
                        return 'css/[name]-[hash][extname]';
                    }
                    return 'assets/[name]-[hash][extname]';
                },
            },
        },
    },
});
