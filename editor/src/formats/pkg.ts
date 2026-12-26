import JSZip from 'jszip';
import { attr, docToXml, esc, kids, parseXml, XML_HEAD } from './xml';

export interface Rel { id: string; type: string; target: string; external: boolean }
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** An Office Open XML package. Parts we never touch are written back byte for byte. */
export class Pkg {
  files = new Map<string, Uint8Array | string>();

  static async open(bytes: Uint8Array): Promise<Pkg> {
    const p = new Pkg();
    let zip: JSZip;
    try {
      zip = await JSZip.loadAsync(bytes);
    } catch {
      throw new Error(
        bytes[0] === 0xd0 && bytes[1] === 0xcf
          ? 'This file is password-protected. Remove the password in the program that made it, then open it here.'
          : 'This file is damaged and could not be opened.',
      );
    }
    await Promise.all(
      Object.values(zip.files).filter((f) => !f.dir).map(async (f) => { p.files.set(f.name.replace(/^\//, ''), await f.async('uint8array')); }),
    );
    return p;
  }
  has(path: string) { return this.files.has(path); }
  bytes(path: string): Uint8Array | undefined {
    const f = this.files.get(path);
    return typeof f === 'string' ? new TextEncoder().encode(f) : f;
  }
  text(path: string): string | undefined {
    const f = this.files.get(path);
    if (f == null || typeof f === 'string') return f;
    const enc = f[0] === 0xff && f[1] === 0xfe ? 'utf-16le' : f[0] === 0xfe && f[1] === 0xff ? 'utf-16be' : 'utf-8';
    return new TextDecoder(enc).decode(f);
  }
  xml(path: string | undefined): Document | undefined {
    const t = path ? this.text(path) : undefined;
    return t == null ? undefined : parseXml(t);
  }
  set(path: string, v: string | Uint8Array | Document) {
    this.files.set(path, typeof v === 'string' || v instanceof Uint8Array ? v : docToXml(v));
  }
  delete(path: string) {
    this.files.delete(path);
    this.files.delete(relPath(path));
    this.editTypes((d) => { for (const o of kids(d.documentElement, 'Override')) if (attr(o, 'PartName') === '/' + path) o.remove(); });
  }
  rels(part: string): Rel[] {
    const d = this.xml(relPath(part));
    return kids(d?.documentElement, 'Relationship').map((r) => {
      const external = attr(r, 'TargetMode') === 'External', target = attr(r, 'Target') ?? '';
      return { id: attr(r, 'Id') ?? '', type: (attr(r, 'Type') ?? '').split('/').pop()!, target: external ? target : resolve(part, target), external };
    });
  }
  rel(part: string, type: string) { return this.rels(part).find((r) => r.type === type)?.target; }
  addRel(part: string, type: string, target: string, external = false): string {
    const path = relPath(part);
    const d = this.xml(path) ?? parseXml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>');
    const used = new Set(kids(d.documentElement).map((r) => attr(r, 'Id')));
    let i = used.size + 1;
    while (used.has(`rId${i}`)) i++;
    const r = d.createElementNS(d.documentElement.namespaceURI, 'Relationship');
    r.setAttribute('Id', `rId${i}`);
    r.setAttribute('Type', type.includes('/') ? type : `${REL}/${type}`);
    r.setAttribute('Target', external ? target : '/' + target);
    if (external) r.setAttribute('TargetMode', 'External');
    d.documentElement.appendChild(r);
    this.set(path, d);
    return `rId${i}`;
  }
  removeRel(part: string, id: string) {
    const d = this.xml(relPath(part));
    if (!d) return;
    for (const r of kids(d.documentElement)) if (attr(r, 'Id') === id) r.remove();
    this.set(relPath(part), d);
  }
  private editTypes(fn: (d: Document) => void) {
    const d = this.xml('[Content_Types].xml');
    if (!d) return;
    fn(d);
    this.set('[Content_Types].xml', d);
  }
  typeOf(part: string) { return attr(kids(this.xml('[Content_Types].xml')?.documentElement, 'Override').find((o) => attr(o, 'PartName') === '/' + part), 'ContentType'); }
  addType(part: string, type: string) {
    this.editTypes((d) => {
      if (kids(d.documentElement, 'Override').some((o) => attr(o, 'PartName') === '/' + part)) return;
      const o = d.createElementNS(d.documentElement.namespaceURI, 'Override');
      o.setAttribute('PartName', '/' + part);
      o.setAttribute('ContentType', type);
      d.documentElement.appendChild(o);
    });
  }
  addExt(ext: string, type: string) {
    this.editTypes((d) => {
      if (kids(d.documentElement, 'Default').some((o) => attr(o, 'Extension')?.toLowerCase() === ext)) return;
      const o = d.createElementNS(d.documentElement.namespaceURI, 'Default');
      o.setAttribute('Extension', ext);
      o.setAttribute('ContentType', type);
      d.documentElement.insertBefore(o, d.documentElement.firstChild);
    });
  }
  /** First unused name like word/media/image7.png. */
  free(prefix: string, suffix: string) {
    let i = 1;
    while (this.has(`${prefix}${i}${suffix}`)) i++;
    return `${prefix}${i}${suffix}`;
  }
  async save(): Promise<Uint8Array> {
    const z = new JSZip();
    // Content types first: some readers sniff the start of the archive.
    const names = [...this.files.keys()].sort((a, b) => +(b === '[Content_Types].xml') - +(a === '[Content_Types].xml'));
    for (const n of names) z.file(n, this.files.get(n)!, { createFolders: false });
    return z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }
  /** Swap in the plain (non-template, non-macro) type so the saved file matches its extension. */
  setMainType(part: string, type: string) {
    this.editTypes((d) => { for (const o of kids(d.documentElement, 'Override')) if (attr(o, 'PartName') === '/' + part) o.setAttribute('ContentType', type); });
  }

  static blank(main: string, mainType: string, types: Record<string, string>): Pkg {
    const p = new Pkg();
    p.set('[Content_Types].xml', `${XML_HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/${esc(main)}" ContentType="${mainType}"/>${Object.entries(types).map(([k, v]) => `<Override PartName="/${k}" ContentType="${v}"/>`).join('')}</Types>`);
    p.addRel('', 'officeDocument', main);
    return p;
  }
}
export const relPath = (part: string) => {
  if (!part) return '_rels/.rels';
  const i = part.lastIndexOf('/');
  return `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`;
};
function resolve(part: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const out = part.split('/').slice(0, -1);
  for (const s of target.split('/')) s === '..' ? out.pop() : s !== '.' && out.push(s);
  return out.join('/');
}
export const CT = 'application/vnd.openxmlformats-officedocument.';
