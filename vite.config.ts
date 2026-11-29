import { defineConfig } from 'vite';

export default defineConfig({
  base: './',
  build: {
    target: ['chrome120', 'edge120', 'firefox121', 'safari17'],
    chunkSizeWarningLimit: 5000,
  },
});
