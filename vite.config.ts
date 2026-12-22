import { defineConfig } from 'vite';

// `vite build --mode web` makes the static browser version (dist-web/, relative URLs so it works from any subfolder).
// The default build is the desktop (Tauri) frontend in dist/.
export default defineConfig(({ mode }) => {
  const web = mode === 'web';
  return {
    clearScreen: false,
    server: { port: 1421, strictPort: true },
    base: web ? './' : '/',
    build: { target: 'es2022', sourcemap: false, chunkSizeWarningLimit: 2000, outDir: web ? 'dist-web' : 'dist', emptyOutDir: true },
    plugins: web
      ? [
          {
            // The browser version makes no network requests: say so to the browser as well.
            name: 'pagely-web-csp',
            transformIndexHtml: () => [
              {
                tag: 'meta',
                attrs: {
                  'http-equiv': 'Content-Security-Policy',
                  content: "default-src 'self'; script-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; font-src 'self' data:; connect-src 'none'; object-src 'none'; base-uri 'self'; form-action 'none'",
                },
                injectTo: 'head-prepend' as const,
              },
            ],
          },
        ]
      : [],
    test: { include: ['tests/**/*.test.ts'] },
  } as any;
});
