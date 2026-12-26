import JSZip from 'jszip';
import type { Data, Project } from '../types';
import { A4, DOC_DEFAULTS } from '../types';

/**
 * A .lop project is a zip:
 *   manifest.json  { format: "lop", version, kind, name, origin? }
 *   content.json   the document, workbook or presentation
 *   origin.bin     the Office file it was started from, if any, so nothing is lost on export
 */
const VERSION = 1;

export async function writeLop(p: Project): Promise<Uint8Array> {
  const z = new JSZip();
  z.file('manifest.json', JSON.stringify({ format: 'lop', version: VERSION, kind: p.data.kind, name: p.name, ...(p.origin ? { origin: p.origin.ext } : {}) }, null, 2));
  z.file('content.json', JSON.stringify(p.data));
  if (p.origin) z.file('origin.bin', p.origin.bytes);
  return z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
export async function readLop(bytes: Uint8Array): Promise<Pick<Project, 'data' | 'origin'>> {
  const bad = new Error('This project file is damaged and could not be opened.');
  let z: JSZip, m: any, data: Data;
  try {
    z = await JSZip.loadAsync(bytes);
    m = JSON.parse(await z.file('manifest.json')!.async('string'));
    data = JSON.parse(await z.file('content.json')!.async('string'));
  } catch { throw bad; }
  if (m.format !== 'lop') throw bad;
  if (m.version > VERSION) throw new Error('This project was made with a newer version of Lonewalker Office. Update the app to open it.');
  if (data.kind === 'doc') { if (data.body?.type !== 'doc') throw bad; data.page = { ...A4, ...data.page }; data.defaults = { ...DOC_DEFAULTS, ...data.defaults }; }
  else if (data.kind === 'sheet') { if (!data.sheets?.length || !data.styles) throw bad; }
  else if (data.kind === 'slides') { if (!data.slides?.length) throw bad; }
  else throw bad;
  const o = m.origin ? await z.file('origin.bin')?.async('uint8array') : undefined;
  return { data, ...(o ? { origin: { ext: m.origin, bytes: o } } : {}) };
}
