import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import { chartLabel } from '../chart/model';
import { chartPng } from '../chart/svg';
import type { Kind, Node, Project } from '../types';
import { lockOdf, lockPackage, unlock } from './crypt';
import { readDocx, writeDocx } from './docx';
import { readDoc, readPpt } from './legacy';
import { readLop, writeLop } from './lop';
import { readOdp, readOdt, writeOdp, writeOdt } from './odf';
import { readOds, writeOds } from './ods';
import { readPptx, writePptx } from './pptx';
import { readRtf, writeRtf } from './rtf';
import { readHtml, readMd, readText, writeHtml, writeMd, writeText } from './text';
import { addXlsStyles } from './xlsfmt';
import { readOther, readXlsx, writeOther, writeXlsx } from './xlsx';

const L = (s: string) => s.split(' ');
export const OPEN: Record<Kind, string[]> = {
  doc: L('docx docm dotx dotm doc dot odt ott fodt rtf txt md html htm'),
  sheet: L('xlsx xlsm xltx xltm xlsb xls xlt ods ots fods csv tsv dif slk dbf'),
  slides: L('pptx pptm ppsx ppsm potx potm ppt pps pot odp otp fodp odg otg fodg'),
};
/** Everything the app opens. PDFs have their own reader in ../pdf. */
export const ALL_EXT = ['lop', ...OPEN.doc, ...OPEN.sheet, ...OPEN.slides, 'pdf'];
/** Formats we can write without losing formulas or formatting. Anything else opens fine but saves as a newer format. */
export const SAVE: Record<Kind, { ext: string; name: string }[]> = {
  doc: [{ ext: 'lop', name: 'Lonewalker project' }, { ext: 'docx', name: 'Word' }, { ext: 'odt', name: 'LibreOffice Writer' }, { ext: 'rtf', name: 'Rich text' }, { ext: 'html', name: 'Web page' }, { ext: 'md', name: 'Markdown' }, { ext: 'txt', name: 'Plain text' }],
  sheet: [{ ext: 'lop', name: 'Lonewalker project' }, { ext: 'xlsx', name: 'Excel' }, { ext: 'ods', name: 'LibreOffice Calc' }, { ext: 'csv', name: 'CSV (this sheet)' }],
  slides: [{ ext: 'lop', name: 'Lonewalker project' }, { ext: 'pptx', name: 'PowerPoint' }, { ext: 'odp', name: 'LibreOffice Impress' }],
};
const WRITABLE = new Set(L('lop docx docm dotx dotm odt ott fodt rtf txt md html htm xlsx xlsm xltx xltm ods ots fods csv tsv pptx pptm ppsx ppsm potx potm odp otp fodp odg otg fodg'));
export const canWrite = (ext: string) => WRITABLE.has(ext);
export const extOf = (name: string) => /\.([a-z0-9]+)$/i.exec(name)?.[1].toLowerCase() ?? '';
export const baseName = (name: string) => name.replace(/\.[a-z0-9]{1,5}$/i, '') || name;
export const modern = (k: Kind) => ({ doc: 'docx', sheet: 'xlsx', slides: 'pptx' }[k]);
const OOXML = /^(doc|dot|xls|xlt|ppt|pps|pot)[xm]$/;

/** Trust the contents over the name: phones often hand us files with a missing or wrong extension. */
async function sniff(b: Uint8Array, ext: string): Promise<string> {
  if (b[0] === 0x50 && b[1] === 0x4b) {
    let z: JSZip;
    try { z = await JSZip.loadAsync(b); } catch { return ext; }
    if (z.file('manifest.json') && z.file('content.json')) return 'lop';
    const m = (await z.file('mimetype')?.async('string'))?.trim();
    if (m?.includes('opendocument')) return OPEN.doc.concat(OPEN.sheet, OPEN.slides).includes(ext) && /^f?o/.test(ext) ? ext : m.includes('.text') ? 'odt' : m.includes('spreadsheet') ? 'ods' : m.includes('graphics') ? 'odg' : 'odp';
    if (z.file('xl/workbook.bin')) return 'xlsb';
    const family = z.file(/^word\//).length ? 'doc' : z.file(/^xl\//).length ? 'xls' : z.file(/^ppt\//).length ? 'ppt' : '';
    if (family && !(OOXML.test(ext) && { doc: /^do/, xls: /^xl/, ppt: /^p/ }[family]!.test(ext))) return family + 'x';
    return ext;
  }
  if (b[0] === 0xd0 && b[1] === 0xcf) {
    let names: string[] = [];
    try { names = (XLSX.CFB.read(b, { type: 'array' } as any) as any).FullPaths.map((p: string) => p.split('/').pop()); } catch { return ext; }
    return names.includes('WordDocument') ? 'doc' : names.includes('PowerPoint Document') ? 'ppt' : names.includes('Workbook') || names.includes('Book') ? 'xls' : ext;
  }
  const head = new TextDecoder('latin1').decode(b.subarray(0, 600));
  if (head.startsWith('{\\rtf')) return 'rtf';
  if (/<office:document\b/.test(head)) return /opendocument\.text/.test(new TextDecoder('latin1').decode(b.subarray(0, 8000))) ? 'fodt' : /opendocument\.spreadsheet/.test(new TextDecoder('latin1').decode(b.subarray(0, 8000))) ? 'fods' : ext || 'fodp';
  if (/^(xls|xlt)$/.test(ext)) return ext;
  if (!ext || !ALL_EXT.includes(ext)) return /^\s*(<!doctype html|<html)/i.test(head) ? 'html' : ext;
  return ext;
}

/** Formats that can carry a password when we write them. */
export const locks = (ext: string) => ext === 'lop' || OOXML.test(ext) || /^o[dt][tspg]$/.test(ext);

/** Throws PasswordError when the file needs a password, or a different one. */
export async function openFile(name: string, bytes: Uint8Array, password?: string): Promise<Project & { ext: string }> {
  const open = await unlock(bytes, password);
  if (!open) return read(name, bytes);
  const p = await read(name, open.bytes);
  return open.password == null ? p : { ...p, password: open.password };
}
async function read(name: string, bytes: Uint8Array): Promise<Project & { ext: string }> {
  const given = extOf(name), ext = await sniff(bytes, given), pname = baseName(name);
  const done = (r: { data: Project['data']; lossy?: string[] }, keep = false) => ({ name: pname, ext, data: r.data, lossy: r.lossy ?? [], ...(keep ? { origin: { ext, bytes } } : {}) });
  if (!bytes.length) throw new Error('This file is empty.');
  if (ext === 'lop') return { name: pname, ext, lossy: [], ...(await readLop(bytes)) };
  if (/^do[ct][xm]$/.test(ext)) return done(await readDocx(bytes), true);
  if (/^xl[st][xm]$/.test(ext)) return done(await readXlsx(bytes), true);
  if (/^(ppt|pps|pot)[xm]$/.test(ext)) return done(await readPptx(bytes), true);
  if (ext === 'doc' || ext === 'dot') return done(readDoc(bytes));
  if (ext === 'ppt' || ext === 'pps' || ext === 'pot') return done(readPpt(bytes));
  if (/^(odt|ott|fodt)$/.test(ext)) return done(await readOdt(bytes));
  if (/^(ods|ots|fods)$/.test(ext)) return done(await readOds(bytes, ext));
  if (/^(odp|otp|fodp|odg|otg|fodg)$/.test(ext)) return done(await readOdp(bytes));
  if (ext === 'rtf') return done(readRtf(bytes));
  if (ext === 'txt') return done({ data: readText(bytes) });
  if (ext === 'md') return done({ data: readMd(bytes) });
  if (ext === 'html' || ext === 'htm') return done({ data: readHtml(bytes), lossy: ['page styling and scripts'] });
  if (ext === 'xls' || ext === 'xlt') { const r = readOther(bytes, ext); return done({ data: addXlsStyles(bytes, r.data), lossy: r.lossy }); }
  if (OPEN.sheet.includes(ext)) return done(readOther(bytes, ext));
  throw new Error(`Lonewalker Office can't open ${given ? '.' + given : 'this kind of'} files.`);
}

export async function saveFile(p: Project, ext: string, sheet = 0): Promise<Uint8Array> {
  const b = await write(p, ext, sheet);
  return !p.password || !locks(ext) ? b : /^o/.test(ext) ? lockOdf(b, p.password) : lockPackage(b, p.password);
}
/** Formats without charts get a picture of them. */
async function drawn(n: Node, words: boolean): Promise<Node> {
  if (n.type === 'chart') {
    const { chart, width = 480, height = 288 } = n.attrs!, src = words ? null : await chartPng(chart, width, height);
    return src ? { type: 'image', attrs: { src, alt: chartLabel(chart), width, height } } : { type: 'text', text: `[${chartLabel(chart)}]` };
  }
  return n.content ? { ...n, content: await Promise.all(n.content.map((c) => drawn(c, words))) } : n;
}
async function write(p: Project, ext: string, sheet: number): Promise<Uint8Array> {
  const d = p.data.kind === 'doc' && ['rtf', 'md', 'txt'].includes(ext) ? { ...p.data, body: await drawn(p.data.body, ext === 'txt') } : p.data;
  if (ext === 'lop') return writeLop(p);
  const family = (e: string) => e.slice(0, 2).replace('po', 'pp');
  const origin = p.origin && OOXML.test(ext) && family(p.origin.ext) === family(ext) ? p.origin.bytes : undefined;
  if (d.kind === 'doc') {
    if (OOXML.test(ext)) return writeDocx(d, origin, ext);
    if (/^(odt|ott|fodt)$/.test(ext)) return writeOdt(d, ext);
    if (ext === 'rtf') return writeRtf(d);
    if (ext === 'html' || ext === 'htm') return writeHtml(d, p.name);
    if (ext === 'md') return writeMd(d);
    if (ext === 'txt') return writeText(d);
  } else if (d.kind === 'sheet') {
    if (OOXML.test(ext)) return writeXlsx(d, origin, ext);
    if (/^(ods|ots|fods)$/.test(ext)) return writeOds(d, ext);
    return writeOther(d, ext, sheet);
  } else {
    if (OOXML.test(ext)) return writePptx(d, origin, ext);
    if (/^f?[o][dt][pg]$/.test(ext)) return writeOdp(d, ext);
  }
  throw new Error(`Can't save as .${ext}.`);
}
