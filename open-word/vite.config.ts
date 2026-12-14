import { defineConfig } from 'vite';

/**
 * Open Word build configuration.
 *
 * Served from GitHub Pages under /jim-open-office/open-word/, so asset
 * URLs carry that base. Output follows Jeff's layout rule: JavaScript in
 * js/, CSS in css/, everything else in assets/. assetsInlineLimit is 0
 * because the icon sprite is referenced by <use href="...#id">, which
 * cannot point into an inlined data: URL.
 */
export default defineConfig({
    base: '/jim-open-office/open-word/',
    worker: {
        rollupOptions: {
            output: {
                entryFileNames: 'js/[name]-[hash].js',
                chunkFileNames: 'js/[name]-[hash].js',
            },
        },
    },
    build: {
        assetsInlineLimit: 0,
        // The embedded editor is a large dependency; the warning limit
        // is raised past its ~20 MB chunk so real warnings are not
        // buried under a known size.
        chunkSizeWarningLimit: 21000,
        rollupOptions: {
            output: {
                entryFileNames: 'js/[name]-[hash].js',
                chunkFileNames: 'js/[name]-[hash].js',
                assetFileNames: (assetInfo) => {
                    if (assetInfo.name?.endsWith('.css')) {
                        return 'css/[name]-[hash][extname]';
                    }
                    return 'assets/[name]-[hash][extname]';
                },
            },
        },
    },
});
