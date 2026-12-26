import { defineConfig } from 'vitest/config';
import react from '@vitejs/plugin-react';
import { viteSingleFile } from 'vite-plugin-singlefile';

// One self-contained index.html: Electron loads it from disk, the mobile app
// loads it into a WebView.
export default defineConfig({
  base: './',
  plugins: [react(), viteSingleFile()],
  build: { target: ['chrome100', 'safari15'], chunkSizeWarningLimit: 6000 },
  test: { environment: 'jsdom', testTimeout: 30000 },
});
