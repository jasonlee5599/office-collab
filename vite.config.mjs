import { fileURLToPath } from 'node:url';
import { defineConfig } from 'vite';
import { viteSingleFile } from 'vite-plugin-singlefile';

export default defineConfig({
  plugins: [viteSingleFile()],
  resolve: {
    alias: {
      jszip: fileURLToPath(new URL('./node_modules/jszip/dist/jszip.js', import.meta.url)),
    },
  },
  build: {
    minify: false,
    cssMinify: false,
    modulePreload: false,
    outDir: 'pro.mira/ui',
    emptyOutDir: true,
    rollupOptions: { input: 'pptx-viewer.html' },
  },
});
