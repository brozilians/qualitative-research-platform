import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

// base './' lets the site work from any address, including https://<user>.github.io/<repo>/
export default defineConfig({
  base: './',
  plugins: [react()],
  build: { outDir: 'dist', chunkSizeWarningLimit: 3000 },
});
