export const esc = (s: unknown) =>
  String(s ?? '')
    // Characters XML 1.0 cannot carry at all.
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

export function parseXml(text: string): Document {
  const doc = new DOMParser().parseFromString(text.replace(/^\uFEFF/, ''), 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw new Error('This file contains damaged XML.');
  return doc;
}
export const toXml = (n: globalThis.Node) => new XMLSerializer().serializeToString(n);
export const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
export const docToXml = (d: Document) => XML_HEAD + toXml(d.documentElement);

/** Child elements, optionally by local name. */
export function kids(el: Element | null | undefined, name?: string): Element[] {
  if (!el) return [];
  const out: Element[] = [];
  for (let c = el.firstElementChild; c; c = c.nextElementSibling) if (!name || c.localName === name) out.push(c);
  return out;
}
/** Follow a path of local names: kid(el, 'pPr', 'jc'). */
export function kid(el: Element | null | undefined, ...path: string[]): Element | null {
  let cur: Element | null = el ?? null;
  for (const name of path) {
    if (!cur) return null;
    let c = cur.firstElementChild;
    while (c && c.localName !== name) c = c.nextElementSibling;
    cur = c;
  }
  return cur;
}
/** Attribute by local name, whatever its prefix. */
export function attr(el: Element | null | undefined, name: string): string | null {
  if (!el) return null;
  const direct = el.getAttribute(name);
  if (direct != null) return direct;
  for (const a of Array.from(el.attributes)) if (a.localName === name && a.prefix !== 'xmlns') return a.value;
  return null;
}
export const num = (el: Element | null | undefined, name: string): number | undefined => {
  const v = attr(el, name);
  if (v == null || v === '') return undefined;
  const x = parseFloat(v);
  return Number.isFinite(x) ? x : undefined;
};
export const all = (el: Element | Document, name: string) => Array.from(el.getElementsByTagNameNS('*', name));
export const round = (x: number, d = 2) => Math.round(x * 10 ** d) / 10 ** d;

export function bytesToB64(b: Uint8Array): string {
  let s = '';
  for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode(...b.subarray(i, i + 0x8000));
  return btoa(s);
}
export function b64ToBytes(s: string): Uint8Array {
  const bin = atob(s.replace(/\s/g, ''));
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}
const MIME: Record<string, string> = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp',
  svg: 'image/svg+xml', webp: 'image/webp', tif: 'image/tiff', tiff: 'image/tiff', emf: 'image/x-emf', wmf: 'image/x-wmf',
};
export const mimeOf = (path: string) => MIME[path.split('.').pop()!.toLowerCase()] ?? 'application/octet-stream';
export const dataUrl = (path: string, b: Uint8Array) => `data:${mimeOf(path)};base64,${bytesToB64(b)}`;
export function parseDataUrl(u: string): { ext: string; mime: string; bytes: Uint8Array } | null {
  const m = /^data:([^;,]+)[^,]*;base64,(.*)$/s.exec(u);
  if (!m) return null;
  const ext = Object.keys(MIME).find((k) => MIME[k] === m[1] && k !== 'jpg') ?? 'png';
  return { ext, mime: m[1], bytes: b64ToBytes(m[2]) };
}
