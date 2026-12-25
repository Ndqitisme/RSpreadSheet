import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

export default defineConfig({
  plugins: [react()],
  optimizeDeps: {
    // Keep WASM packages out of esbuild pre-bundling so `new URL('./pkg/*.wasm', import.meta.url)` resolves cleanly.
    exclude: ['@rspreadsheet/wasm', '@rspreadsheet/wasm-xls'],
  },
  server: {
    port: 5173,
    fs: {
      // Allow Vite to serve workspace `packages/*/dist/pkg/*.wasm` binaries from the monorepo root.
      allow: ['../..'],
    },
  },
});
