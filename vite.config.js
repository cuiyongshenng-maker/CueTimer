import { defineConfig } from 'vite';

export default defineConfig({
  clearScreen: false,
  server: {
    port: 1420,
    strictPort: true,
    watch: {
      ignored: ['**/src-tauri/**'],
    },
  },
  build: {
    target: 'safari16',
    minify: 'esbuild',
    rollupOptions: {
      input: {
        main: 'index.html',
        pill: 'pill.html',
      },
    },
  },
});
