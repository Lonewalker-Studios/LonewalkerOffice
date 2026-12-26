import { readdirSync, readFileSync } from 'node:fs';
import { deflateRawSync } from 'node:zlib';
import { defineConfig } from 'vitest/config';
import react from '@vitejs/plugin-react';
import { viteSingleFile } from 'vite-plugin-singlefile';

/** Files PDF.js normally downloads when it needs them: its worker, picture decoders and Asian text tables. Packed in, compressed. */
const pdfFiles = () => ({
  name: 'pdf-files',
  resolveId: (id: string) => (id === 'virtual:pdf-files' ? '\0pdf-files' : undefined),
  load(id: string) {
    if (id !== '\0pdf-files') return;
    const root = new URL('./node_modules/pdfjs-dist/', import.meta.url), names = (dir: string, re: RegExp) => readdirSync(new URL(dir, root)).filter((f) => re.test(f)).map((f) => dir + f);
    const files = ['legacy/build/pdf.worker.min.mjs', ...names('wasm/', /^(jbig2|openjpeg|qcms_bg)\.wasm$/), ...names('standard_fonts/', /^Foxit(Dingbats|Symbol)/), ...names('cmaps/', /\.bcmap$/)];
    return `export default ${JSON.stringify(Object.fromEntries(files.map((f) => [f.split('/').pop(), deflateRawSync(readFileSync(new URL(f, root)), { level: 9 }).toString('base64')])))}`;
  },
});

// One self-contained index.html: Electron loads it from disk, the mobile app
// loads it into a WebView.
export default defineConfig({
  base: './',
  plugins: [react(), pdfFiles(), viteSingleFile()],
  build: { target: ['chrome100', 'safari15'], chunkSizeWarningLimit: 6000 },
  test: { environment: 'jsdom', testTimeout: 30000 },
});
