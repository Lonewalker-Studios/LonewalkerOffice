import { inflateRaw } from 'pako';
import type { PDFDocumentProxy } from 'pdfjs-dist';
import { PasswordError } from '../formats/crypt';
import { b64ToBytes } from '../formats/xml';

export type Lib = typeof import('pdfjs-dist');
export interface Pdf { name: string; password?: string; lib: Lib; doc: PDFDocumentProxy; close(): void }

const zip = (b: Uint8Array) => b[0] === 0x50 && b[1] === 0x4b;
export const isPdf = (name: string, b: Uint8Array) => String.fromCharCode(...b.subarray(0, 5)) === '%PDF-' || (/\.pdf$/i.test(name) && b.length > 0 && !zip(b));

/** A rectangle from the PDF (measured from the bottom left) on the page as shown. */
export function rectOn({ transform: m }: { transform: number[] }, [x1, y1, x2, y2]: number[]) {
  const at = (x: number, y: number) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]], [a, b] = at(x1, y1), [c, d] = at(x2, y2);
  return { x: Math.min(a, c), r: Math.max(a, c), y: Math.min(b, d), b: Math.max(b, d) };
}

let files: Record<string, string>, workerUrl = '';
const unpack = (name: string): Uint8Array => { if (!files[name]) throw new Error(`No ${name}`); return inflateRaw(b64ToBytes(files[name])); };
/** Nothing may be loaded from the network, so PDF.js gets its extra files from inside the app. */
class Files { async fetch({ filename }: { filename: string }) { return unpack(filename); } }

/** Throws PasswordError when the file needs a password, or a different one. */
export async function openPdf(name: string, bytes: Uint8Array, password?: string): Promise<Pdf> {
  const [lib, packed] = await Promise.all([import('pdfjs-dist/legacy/build/pdf.min.mjs'), import('virtual:pdf-files')]);
  files = packed.default;
  let port: Worker | undefined;
  if (typeof Worker !== 'undefined') {
    workerUrl ||= URL.createObjectURL(new Blob([unpack('pdf.worker.min.mjs') as BlobPart], { type: 'text/javascript' }));
    port = new Worker(workerUrl, { type: 'module' });
  }
  const worker = port && new lib.PDFWorker({ port: port as any });
  // The bytes are handed to the worker, so give it a copy.
  const task = lib.getDocument({ data: bytes.slice(), password, worker, verbosity: 0, useWorkerFetch: false, useSystemFonts: true, fontExtraProperties: true, BinaryDataFactory: Files, cMapUrl: '/', standardFontDataUrl: '/', wasmUrl: '/' });
  const close = () => { task.destroy().catch(() => {}).finally(() => { worker?.destroy(); port?.terminate(); }); };
  try {
    return { name: name.replace(/\.pdf$/i, '') || name, password, lib, doc: await task.promise, close };
  } catch (e) {
    close();
    const x = e as { name?: string; code?: number };
    if (x.name === 'PasswordException') throw new PasswordError(x.code === lib.PasswordResponses.INCORRECT_PASSWORD);
    throw x.name === 'InvalidPDFException' ? new Error('This PDF is damaged or incomplete.') : e;
  }
}
