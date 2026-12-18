// Vite build for the Conversation-detail React island.
//
// This is a BUILD-ONLY tool (no dev server is used in the product loop —
// static assets are served by the existing Express `express.static`
// middleware from `dist/web/static/`). Output lands in
// `dist/web/static/conv/` so it ships inside the same tree
// `build-bundle.ps1` already zips wholesale.
//
// `base: './'` is the key line for relay-tunnel compatibility: it makes
// every nested `import(...)` inside the built bundle relative to the
// entry module's own URL instead of site-root-absolute. That means the
// SAME built files work unmodified whether loaded from
// `http://127.0.0.1:7321/conv/main.js` or
// `https://<relay>/portal/agent/<botAppId>/conv/main.js` — no BASE_PREFIX
// rewriting needed inside the bundle itself (only the one outer
// `import(withBase('/conv/main.js'))` call in app.js needs it).
//
// Entry file names are stable inside the output tree. hash-static.mjs hashes
// the complete tree after Vite finishes and index.html points at that versioned
// directory; relative chunk/asset imports inherit the same immutable URL.
import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import { resolve } from 'node:path';

export default defineConfig(({ mode }) => {
  const isFixture = mode === 'fixture';
  const input: Record<string, string> = isFixture
    ? { fixture: resolve(__dirname, 'src/fixture-entry.tsx') }
    : { main: resolve(__dirname, 'src/main.tsx') };
  return {
    root: __dirname,
    base: './',
    plugins: [react()],
    build: {
      target: 'es2022',
      outDir: resolve(__dirname, isFixture ? '../dist/web/fixture/conv' : '../dist/web/static/conv'),
      emptyOutDir: true,
      cssCodeSplit: false,
      rollupOptions: {
        input,
        output: {
          entryFileNames: '[name].js',
          chunkFileNames: 'chunks/[name]-[hash].js',
          assetFileNames: 'assets/[name]-[hash][extname]',
        },
      },
    },
  };
});
