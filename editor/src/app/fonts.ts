/** Fonts the user has added, from files or from the web. They stay on this device; documents only carry their names. */
import { inflate } from 'pako';
import { useSyncExternalStore } from 'react';
import { b64ToBytes, bytesToB64 } from '../formats/xml';

export interface Face { family: string; weight: string; style: 'normal' | 'italic'; range?: string; bytes: Uint8Array }

const clean = (s: string) => s.replace(/["'\\;<>{},\u0000-\u001f]/g, '').trim();
const tag = (b: Uint8Array, at = 0) => String.fromCharCode(...b.subarray(at, at + 4));
export const isFont = (b: Uint8Array) => ['\0\x01\0\0', 'OTTO', 'true', 'wOFF', 'wOF2'].includes(tag(b));

/** "Open_Sans-SemiBoldItalic.woff2", for files that don't give up their name. */
function fromName(file: string): Omit<Face, 'bytes'> {
  const base = file.replace(/^.*[\\/]/, '').replace(/\.[a-z0-9]+$/i, ''), m = /[-_ ]?((extra|ultra|semi|demi)?(thin|light|regular|medium|bold|black|heavy|book))?[-_ ]?(italic|oblique)?$/i.exec(base)!;
  const w = { thin: 100, extralight: 200, ultralight: 200, light: 300, medium: 500, semibold: 600, demibold: 600, bold: 700, extrabold: 800, ultrabold: 800, black: 900, heavy: 900 }[(m[1] ?? '').toLowerCase()] ?? 400;
  return { family: clean(base.slice(0, m.index).replace(/[-_]+/g, ' ').replace(/([a-z])([A-Z])/g, '$1 $2')) || clean(base) || 'Font', weight: String(w), style: m[4] ? 'italic' : 'normal' };
}
/** Read a font's own name, weight and slant. */
export function parseFont(b: Uint8Array, file: string): Face {
  if (tag(b) === 'ttcf') throw new Error(`“${file}” holds several fonts in one file. Split it into .ttf files first.`);
  if (!isFont(b)) throw new Error(`“${file}” isn't a font this app can use. Use .ttf, .otf, .woff or .woff2.`);
  const out: Face = { ...fromName(file), bytes: b };
  if (tag(b) === 'wOF2') return out;
  try {
    const v = new DataView(b.buffer, b.byteOffset, b.byteLength), woff = tag(b) === 'wOFF', count = v.getUint16(woff ? 12 : 4);
    const table = (name: string): DataView | null => {
      for (let i = 0; i < count; i++) {
        const at = woff ? 44 + i * 20 : 12 + i * 16;
        if (tag(b, at) !== name) continue;
        const from = v.getUint32(at + (woff ? 4 : 8)), size = v.getUint32(at + (woff ? 8 : 12));
        let t = b.subarray(from, from + size);
        if (woff && size < v.getUint32(at + 12)) t = inflate(t);
        return new DataView(t.buffer, t.byteOffset, t.byteLength);
      }
      return null;
    };
    const names = table('name')!, base = names.getUint16(4);
    let best = 0;
    for (let i = 0; i < names.getUint16(2); i++) {
      const at = 6 + i * 12, platform = names.getUint16(at), lang = names.getUint16(at + 4), id = names.getUint16(at + 6), len = names.getUint16(at + 8), from = base + names.getUint16(at + 10);
      // The full family name beats the four-style one, and English beats the rest.
      const score = (id === 16 ? 10 : id === 1 ? 1 : 0) * (platform === 3 && lang === 0x409 ? 4 : platform === 3 || platform === 0 ? 2 : 1);
      if (score <= best) continue;
      const raw = new Uint8Array(names.buffer, names.byteOffset + from, len), s = clean(new TextDecoder(platform === 1 ? 'latin1' : 'utf-16be').decode(raw));
      if (s) { best = score; out.family = s; }
    }
    const os = table('OS/2');
    if (os) { out.weight = String(Math.min(900, Math.max(1, os.getUint16(4))) || 400); out.style = os.getUint16(62) & 1 ? 'italic' : 'normal'; }
    // One file with every weight in it.
    const axes = table('fvar');
    if (axes) for (let i = 0, at = axes.getUint16(4); i < axes.getUint16(8); i++, at += axes.getUint16(10)) if (axes.getUint32(at) === 0x77676874) out.weight = `${axes.getInt32(at + 4) >> 16} ${axes.getInt32(at + 12) >> 16}`;
  } catch { /* odd tables: the file name will do */ }
  return out;
}

export interface Source { id: 'google' | 'bunny' | 'own'; url: string }
export const SOURCES = {
  google: { name: 'Google Fonts', url: 'https://fonts.googleapis.com/css2?family={name}:ital,wght@0,400;0,700;1,400;1,700', list: 'https://fonts.google.com/metadata/fonts' },
  bunny: { name: 'Bunny Fonts', url: 'https://fonts.bunny.net/css?family={name}:400,700,400i,700i', list: 'https://fonts.bunny.net/list' },
};
const KEY = 'fontSource';
export const loadSource = (): Source => { try { const s = JSON.parse(localStorage.getItem(KEY)!); if (['google', 'bunny', 'own'].includes(s?.id)) return { id: s.id, url: String(s.url ?? '') }; } catch { /* first run */ } return { id: 'google', url: '' }; };
export const saveSource = (s: Source) => { try { localStorage.setItem(KEY, JSON.stringify(s)); } catch { /* private mode */ } };
/** The address a source is asked at. A bare server is taken to speak Google's language. */
export function template(s: Source): string {
  if (s.id !== 'own') return SOURCES[s.id].url;
  let u: URL;
  try { u = new URL(/^[a-z]+:\/\//i.test(s.url.trim()) ? s.url.trim() : 'https://' + s.url.trim()); } catch { throw new Error("That address isn't valid."); }
  if (u.protocol !== 'https:') throw new Error('The address must start with https://.');
  return u.pathname === '/' && !u.search ? `${u.origin}/css2?family={name}` : u.href.replace(/%7Bname%7D/gi, '{name}');
}
type Get = (url: string) => Promise<Uint8Array>;
const text = (b: Uint8Array) => new TextDecoder().decode(b);

export interface Listed { name: string; kind: string }
/** Every font a source offers, most popular first where it says so. Kept for a month. */
export async function listFonts(id: 'google' | 'bunny', get: Get): Promise<Listed[]> {
  const key = `fontList:${id}`;
  try { const c = JSON.parse(localStorage.getItem(key)!); if (Date.now() - c.at < 30 * 864e5 && c.list.length) return c.list; } catch { /* not kept yet */ }
  const raw = text(await get(SOURCES[id].list)), d = JSON.parse(raw.slice(raw.indexOf('{')));
  const list: Listed[] = id === 'google'
    ? d.familyMetadataList.sort((a: any, b: any) => a.popularity - b.popularity).map((f: any) => ({ name: f.family, kind: f.category }))
    : Object.values<any>(d).map((f) => ({ name: f.familyName, kind: f.category }));
  try { localStorage.setItem(key, JSON.stringify({ at: Date.now(), list })); } catch { /* full: ask again next time */ }
  return list;
}

export interface CssFace { family: string; weight: string; style: 'normal' | 'italic'; range?: string; src: string }
export function parseCss(css: string, from: string): CssFace[] {
  const out: CssFace[] = [];
  for (const [, body] of css.replace(/\/\*[\s\S]*?\*\//g, '').matchAll(/@font-face\s*\{([^}]*)\}/gi)) {
    const prop = (n: string) => new RegExp(`(?:^|;)\\s*${n}\\s*:\\s*([^;]+)`, 'i').exec(body)?.[1].trim();
    // "data:" addresses hold semicolons, so look for addresses in the whole block.
    const urls = [...body.matchAll(/url\(\s*(["']?)(.*?)\1\s*\)(?:\s*format\(\s*["']?([\w-]+))?/gi)].map(([, , u, f]) => ({ u, f: (f ?? /\.(\w+)(?:[?#]|$)/.exec(u)?.[1] ?? '').toLowerCase() }));
    const rank = (f: string) => { const i = ['truetype', 'ttf', 'opentype', 'otf', 'woff2', 'woff', ''].findIndex((x) => x === f.replace(/-variations$/, '')); return i < 0 ? 99 : i; };
    const best = urls.filter((x) => rank(x.f) < 99).sort((a, b) => rank(a.f) - rank(b.f))[0], family = clean(prop('font-family') ?? '');
    if (!best || !family) continue;
    const w = (prop('font-weight') ?? '400').replace('normal', '400').replace('bold', '700');
    out.push({ family, weight: /^\d+(\s+\d+)?$/.test(w) ? w : '400', style: /italic|oblique/i.test(prop('font-style') ?? '') ? 'italic' : 'normal', range: prop('unicode-range'), src: new URL(best.u, from).href });
  }
  return out;
}
/** Download a font by name, or whatever the source's address points at if it has no place for a name. */
export async function download(source: Source, name: string, get: Get): Promise<Face[]> {
  const t = template(source), url = t.replaceAll('{name}', encodeURIComponent(name.trim()).replace(/%20/g, '+')), b = await get(url);
  if (isFont(b)) return [parseFont(b, decodeURIComponent(new URL(url).pathname))];
  let faces = parseCss(text(b), url);
  if (!faces.length) throw new Error('No font was found at this address.');
  // Chinese, Japanese and Korean fonts can come in hundreds of pieces.
  if (faces.length > 80) faces = faces.filter((f) => f.style === 'normal');
  if (faces.length > 400) throw new Error('This font comes in too many pieces. Download it as a file and add that instead.');
  const got = new Map<string, Promise<Uint8Array>>(), out: Face[] = [], queue = [...faces];
  const fetchOne = (src: string) => { if (!got.has(src)) got.set(src, src.startsWith('data:') ? Promise.resolve(b64ToBytes(src.slice(src.indexOf(',') + 1))) : get(src)); return got.get(src)!; };
  await Promise.all(Array.from({ length: 6 }, async () => {
    for (let f = queue.shift(); f; f = queue.shift()) {
      const { src, ...face } = f, bytes = await fetchOne(src);
      if (!isFont(bytes)) throw new Error('The source sent something that is not a font.');
      out.push({ ...face, bytes });
    }
  }));
  return out;
}

const id = (f: Face) => [f.family, f.weight, f.style, f.range ?? ''].join('|');
const db = () => new Promise<IDBDatabase>((ok, no) => { const r = indexedDB.open('lonewalker-fonts', 1); r.onupgradeneeded = () => r.result.createObjectStore('faces'); r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); });
async function tx<T>(mode: IDBTransactionMode, f: (s: IDBObjectStore) => IDBRequest<T> | void): Promise<T | undefined> {
  const d = await db();
  try { return await new Promise((ok, no) => { const t = d.transaction('faces', mode), r = f(t.objectStore('faces')); t.oncomplete = () => ok(r?.result); t.onerror = t.onabort = () => no(t.error); }); } finally { d.close(); }
}

const live = new Map<string, { face: Face; font: FontFace }>(), watchers = new Set<() => void>();
let names: string[] = [];
const changed = () => { names = [...new Set([...live.values()].map((x) => x.face.family))].sort((a, b) => a.localeCompare(b)); watchers.forEach((f) => f()); };
/** Families the user has added. */
export const useFonts = () => useSyncExternalStore((f) => { watchers.add(f); return () => watchers.delete(f); }, () => names);

async function use(face: Face) {
  const font = new FontFace(face.family, face.bytes as BufferSource, { weight: face.weight, style: face.style, ...(face.range ? { unicodeRange: face.range } : {}) });
  await font.load();
  const old = live.get(id(face));
  if (old) document.fonts.delete(old.font);
  document.fonts.add(font);
  live.set(id(face), { face, font });
}
/** Returns the families added. Nothing is kept unless every file works. */
export async function addFonts(faces: Face[]): Promise<string[]> {
  for (const f of faces) try { await use(f); } catch { throw new Error(`“${f.family}” is damaged or not a kind this app can use.`); } finally { changed(); }
  try { await tx('readwrite', (s) => { for (const f of faces) s.put(f, id(f)); }); } catch { throw new Error("The font works for now but couldn't be kept. There may be no space left."); }
  return [...new Set(faces.map((f) => f.family))];
}
export async function removeFont(family: string) {
  const gone = [...live].filter(([, x]) => x.face.family === family);
  for (const [k, x] of gone) { document.fonts.delete(x.font); live.delete(k); }
  changed();
  await tx('readwrite', (s) => { for (const [k] of gone) s.delete(k); }).catch(console.error);
}
export async function startFonts() {
  try { for (const f of (await tx<Face[]>('readonly', (s) => s.getAll())) ?? []) await use(f).catch(console.error); changed(); } catch { /* no storage here */ }
}
/** The added fonts that some page uses, written into a stylesheet. For PDFs on phones, which are made on a separate page. */
export function fontCss(html: string): string {
  return [...live.values()].filter((x) => html.includes(x.face.family)).map(({ face: f }) => `@font-face{font-family:"${f.family}";font-weight:${f.weight};font-style:${f.style};${f.range ? `unicode-range:${f.range.replace(/[^U+0-9a-f?,\s-]/gi, '')};` : ''}src:url(data:font/ttf;base64,${bytesToB64(f.bytes)})}`).join('');
}
