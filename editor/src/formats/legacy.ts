/** Readers for the binary Word 97-2003 (.doc) and PowerPoint 97-2003 (.ppt) formats. */
import * as XLSX from 'xlsx';
import { uid, type DocData, type Node, type ShapeKind, type Slide, type SlideEl, type SlidesData, type TextDefaults, SLIDE_DEFAULTS } from '../types';
import { baseFor, joinText, marksOf, nestLists, paraAttrs, safeHref, type ListInfo, type Para, type Run } from './rich';
import { bytesToB64, round } from './xml';

class Bin {
  v: DataView;
  constructor(public b: Uint8Array) { this.v = new DataView(b.buffer, b.byteOffset, b.byteLength); }
  u8(o: number) { return o < this.b.length ? this.b[o] : 0; }
  u16(o: number) { return o + 2 <= this.b.length ? this.v.getUint16(o, true) : 0; }
  i16(o: number) { return o + 2 <= this.b.length ? this.v.getInt16(o, true) : 0; }
  u32(o: number) { return o + 4 <= this.b.length ? this.v.getUint32(o, true) : 0; }
  i32(o: number) { return o + 4 <= this.b.length ? this.v.getInt32(o, true) : 0; }
}
function stream(cfb: any, name: string): Uint8Array | null {
  const e = XLSX.CFB.find(cfb, name) as any;
  return e?.content?.length ? Uint8Array.from(e.content) : null;
}
function openCfb(bytes: Uint8Array): any {
  try { return XLSX.CFB.read(bytes, { type: 'array' } as any); } catch { throw new Error('This file is damaged and could not be opened.'); }
}
const win1252 = new TextDecoder('windows-1252'), utf16 = new TextDecoder('utf-16le');
const rgb = (r: number, g: number, b: number) => '#' + [r, g, b].map((x) => x.toString(16).padStart(2, '0')).join('');

/** Find an embedded PNG or JPEG inside a byte range. */
function findImage(b: Uint8Array, from: number, to: number): string | null {
  to = Math.min(to, b.length);
  for (let i = from; i < to - 8; i++) {
    if (b[i] === 0x89 && b[i + 1] === 0x50 && b[i + 2] === 0x4e && b[i + 3] === 0x47) return 'data:image/png;base64,' + bytesToB64(b.subarray(i, to));
    if (b[i] === 0xff && b[i + 1] === 0xd8 && b[i + 2] === 0xff) return 'data:image/jpeg;base64,' + bytesToB64(b.subarray(i, to));
  }
  return null;
}

/* ---------- Word ---------- */

const ICO = ['#000000', '#000000', '#0000ff', '#00ffff', '#00ff00', '#ff00ff', '#ff0000', '#ffff00', '#ffffff', '#000080', '#008080', '#008000', '#800080', '#800000', '#808000', '#808080', '#c0c0c0'];
function* sprms(b: Bin, o: number, end: number): Generator<{ op: number; at: number; len: number }> {
  while (o + 2 < end + 1 && o + 2 <= b.b.length) {
    const op = b.u16(o); o += 2;
    const spra = op >> 13;
    let l = [1, 1, 2, 4, 2, 2, 0, 3][spra];
    if (spra === 6) {
      if (op === 0xd608) { l = b.u16(o) - 1; o += 2; } else { l = b.u8(o); o += 1; if (op === 0xc615 && l === 255) return; }
    }
    if (o + l > end) return;
    yield { op, at: o, len: l };
    o += l;
  }
}
interface Chp extends Run { data?: boolean; special?: boolean; pic?: number; hidden?: boolean }
interface Pap extends Para { table?: boolean; ttp?: boolean; ilfo?: number; ilvl?: number; brk?: boolean }

export function readDoc(bytes: Uint8Array): { data: DocData; lossy: string[] } {
  const cfb = openCfb(bytes);
  const raw = stream(cfb, 'WordDocument');
  if (!raw) throw new Error('This file is not a Word document, or it is damaged.');
  const w = new Bin(raw), flags = w.u16(0x0a);
  if (w.u16(0) !== 0xa5ec) throw new Error('This file was made by Word 95 or older, which is not supported.');
  if (flags & 0x100) throw new Error('This file is password-protected. Remove the password in the program that made it, then open it here.');
  const t = new Bin(stream(cfb, flags & 0x200 ? '1Table' : '0Table') ?? new Uint8Array());
  const fc = (i: number) => [w.u32(0x9a + i * 8), w.u32(0x9e + i * 8)] as const;

  const fonts: string[] = [];
  { const [o, l] = fc(15); let p = o + 4; for (let i = 0, n = t.u16(o); i < n && p < o + l; i++) { const cb = t.u8(p); let e = p + 40; while (e < p + 1 + cb && t.u16(e)) e += 2; fonts.push(utf16.decode(t.b.subarray(p + 40, e))); p += cb + 1; } }

  const chp = (b: Bin, o: number, e: number, base: Chp): Chp => {
    const r = { ...base };
    const tog = (v: number, d?: boolean) => (v === 0x80 ? d : v === 0x81 ? !d : !!v);
    for (const { op, at } of sprms(b, o, e)) switch (op) {
      case 0x4a30: { const s = styles[b.u16(at)]; if (s?.chpx) Object.assign(r, chp(t, s.chpx[0], s.chpx[1], r)); break; }
      case 0x0835: r.b = tog(b.u8(at), base.b); break;
      case 0x0836: r.i = tog(b.u8(at), base.i); break;
      case 0x0837: r.s = tog(b.u8(at), base.s); break;
      case 0x083c: r.hidden = tog(b.u8(at), base.hidden); break;
      case 0x0855: r.special = !!b.u8(at); break;
      case 0x0806: r.data = !!b.u8(at); break;
      case 0x6a03: r.pic = b.u32(at); break;
      case 0x2a3e: r.u = !!b.u8(at); break;
      case 0x4a43: r.size = b.u16(at) / 2; break;
      case 0x4a4f: r.font = fonts[b.u16(at)] ?? r.font; break;
      case 0x2a42: r.color = ICO[b.u8(at)] ?? r.color; break;
      case 0x6870: r.color = b.u8(at + 3) === 0xff ? '#000000' : rgb(b.u8(at), b.u8(at + 1), b.u8(at + 2)); break;
      case 0x2a0c: r.hl = b.u8(at) ? ICO[b.u8(at)] : undefined; break;
      case 0x2a48: r.va = b.u8(at) === 1 ? 'super' : b.u8(at) === 2 ? 'sub' : undefined; break;
    }
    return r;
  };
  const pap = (b: Bin, o: number, e: number, base: Pap): Pap => {
    const p = { ...base };
    for (const { op, at } of sprms(b, o, e)) switch (op) {
      case 0x2403: case 0x2461: p.align = ['left', 'center', 'right', 'justify', 'justify'][b.u8(at)] ?? 'left'; break;
      case 0x840f: case 0x845e: p.indent = b.i16(at) / 20; break;
      case 0x8411: case 0x8460: p.first = b.i16(at) / 20; break;
      case 0xa413: p.before = b.u16(at) / 20; break;
      case 0xa414: p.after = b.u16(at) / 20; break;
      case 0x6412: p.line = b.i16(at + 2) ? round(b.i16(at) / 240, 3) : 1; break;
      case 0x2416: p.table = !!b.u8(at); break;
      case 0x2417: p.ttp = !!b.u8(at); break;
      case 0x2407: p.brk = !!b.u8(at); break;
      case 0x460b: p.ilfo = b.u16(at); break;
      case 0x260a: p.ilvl = b.u8(at); break;
    }
    return p;
  };

  // Style sheet
  const styles: { base: number; papx?: [number, number]; chpx?: [number, number] }[] = [];
  let defFont = 0;
  {
    const [o, l] = fc(1);
    const cbS = t.u16(o), n = t.u16(o + 2), cbBase = t.u16(o + 4);
    defFont = t.u16(o + 2 + 12);
    let p = o + 2 + cbS;
    for (let i = 0; i < n && p < o + l; i++) {
      const cb = t.u16(p), s = p + 2;
      if (cb) {
        const kind = t.u16(s + 2) & 15, cupx = t.u16(s + 4) & 15;
        const st: (typeof styles)[0] = { base: t.u16(s + 2) >> 4 };
        let q = s + cbBase; q += 2 + t.u16(q) * 2 + 2;
        const upx: [number, number][] = [];
        for (let k = 0; k < cupx && q < s + cb; k++) { if ((q - s) & 1) q++; const c = t.u16(q); upx.push([q + 2, q + 2 + c]); q += 2 + c; }
        if (kind === 1) { if (upx[0]) st.papx = [upx[0][0] + 2, upx[0][1]]; st.chpx = upx[1]; } else if (kind === 2) st.chpx = upx[0];
        styles[i] = st;
      }
      p = s + cb;
    }
  }
  const cache = new Map<number, { c: Chp; p: Pap }>();
  const resolve = (i: number, d = 0): { c: Chp; p: Pap } => {
    const hit = cache.get(i);
    if (hit) return hit;
    const s = styles[i];
    const b = s && s.base !== 0xfff && d < 12 ? resolve(s.base, d + 1) : { c: { font: fonts[defFont] ?? 'Times New Roman', size: 10, color: '#000000' }, p: { align: 'left', before: 0, after: 0, line: 1 } };
    const out = { c: s?.chpx ? chp(t, s.chpx[0], s.chpx[1], b.c) : b.c, p: s?.papx ? pap(t, s.papx[0], s.papx[1], b.p) : b.p };
    cache.set(i, out);
    return out;
  };

  // List definitions: list override -> level -> numbered?
  const lists = new Map<number, { nfc: number; start: number }[]>(), lfo: number[] = [];
  {
    const [o, l] = fc(73);
    if (l) {
      const n = t.i16(o);
      let p = o + 2 + n * 28;
      for (let i = 0; i < n; i++) {
        const s = o + 2 + i * 28, lv: { nfc: number; start: number }[] = [];
        for (let k = 0; k < (t.u8(s + 26) & 1 ? 1 : 9); k++) { lv.push({ start: t.i32(p), nfc: t.u8(p + 4) }); const c = t.u8(p + 24) + t.u8(p + 25); p += 28 + c; p += 2 + t.u16(p) * 2; }
        lists.set(t.i32(s), lv);
      }
    }
    const [o2, l2] = fc(74);
    if (l2) for (let i = 0, n = t.i32(o2); i < n && i < 5000; i++) lfo.push(t.i32(o2 + 4 + i * 16));
  }

  // Formatted-disk pages: property runs keyed by file offset.
  const fkp = (i: number, papx: boolean) => {
    const [o, l] = fc(i), n = Math.floor((l - 4) / 8), out: { a: number; z: number; at: number; end: number; istd: number }[] = [];
    for (let k = 0; k < n; k++) {
      const pg = (t.u32(o + (n + 1) * 4 + k * 4) & 0x3fffff) * 512, c = w.u8(pg + 511);
      for (let j = 0; j < c; j++) {
        const r = { a: w.u32(pg + j * 4), z: w.u32(pg + j * 4 + 4), at: 0, end: 0, istd: 0 };
        const off = w.u8(pg + (c + 1) * 4 + j * (papx ? 13 : 1)) * 2;
        if (off) {
          let q = pg + off, cb = w.u8(q);
          if (papx) { if (cb) { q += 1; cb = cb * 2 - 1; } else { cb = w.u8(q + 1) * 2; q += 2; } r.istd = w.u16(q); r.at = q + 2; r.end = q + cb; }
          else { r.at = q + 1; r.end = q + 1 + cb; }
        }
        out.push(r);
      }
    }
    return out.sort((x, y) => x.a - y.a);
  };
  const cr = fkp(12, false), pr = fkp(13, true);
  const at = <T extends { a: number; z: number }>(rs: T[], f: number): T | undefined => { let lo = 0, hi = rs.length - 1; while (lo <= hi) { const m = (lo + hi) >> 1; if (f < rs[m].a) hi = m - 1; else if (f >= rs[m].z) lo = m + 1; else return rs[m]; } return undefined; };

  // Piece table
  let [cx, cl] = fc(33);
  const cEnd = cx + cl;
  while (cx < cEnd && t.u8(cx) === 1) cx += 3 + t.u16(cx + 1);
  const lcb = t.u32(cx + 1), pc = cx + 5, np = Math.floor((lcb - 4) / 12);
  const total = w.u32(0x4c);
  const data = stream(cfb, 'Data');

  const base = resolve(0);
  const D: TextDefaults = { font: base.c.font!, size: base.c.size!, color: base.c.color!, after: base.p.after!, line: base.p.line! };
  type Item = { node: Node; list?: ListInfo; p: Pap };
  const items: { node: Node; list?: ListInfo }[] = [];
  const lossy = new Set<string>();
  let cur: { text: string; c: Chp; node?: Node }[] = [];
  let cell: Item[] = [], row: Item[][] = [], rows: Item[][][] = [];
  const counters: Record<string, number> = {};
  const field: { code: string; res: boolean }[] = [];

  const flushTable = () => {
    if (!rows.length) return;
    items.push({ node: { type: 'table', content: rows.map((r) => ({ type: 'tableRow', content: r.map((c) => ({ type: 'tableCell', attrs: { colspan: 1, rowspan: 1 }, content: c.length ? nestLists(c) : [{ type: 'paragraph' }] })) })) } });
    rows = [];
  };
  const endPara = (f: number, mark: number) => {
    const px = at(pr, f), istd = px?.istd ?? 0, st = resolve(istd);
    const p = px?.at ? pap(w, px.at, px.end, st.p) : st.p;
    if (p.ttp && mark === 7) { if (cell.length) row.push(cell); if (row.length) rows.push(row); row = []; cell = []; cur = []; return; }
    const node: Node = istd >= 1 && istd <= 9 ? { type: 'heading', attrs: { level: Math.min(6, istd) } } : { type: 'paragraph' };
    let list: ListInfo | undefined, q: Pap = p;
    if (p.ilfo && node.type === 'paragraph') {
      const lv = lists.get(lfo[p.ilfo - 1])?.[p.ilvl ?? 0];
      const key = `${lfo[p.ilfo - 1]}`, k = `${key}:${p.ilvl ?? 0}`;
      const start = (counters[k] ??= lv?.start ?? 1);
      counters[k]++;
      list = { ordered: !!lv && lv.nfc !== 23 && lv.nfc !== 255, level: p.ilvl ?? 0, key, start, type: ({ 1: 'I', 2: 'i', 3: 'A', 4: 'a' } as Record<number, string>)[lv?.nfc ?? 0] ?? '1' };
      q = { ...p, indent: 0, first: 0 };
    }
    const a = { ...paraAttrs(q, node, D), ...(p.brk ? { breakBefore: true } : {}) };
    if (Object.keys(a).length) node.attrs = { ...node.attrs, ...a };
    const b = baseFor(node, D);
    const content = joinText(cur.map((r) => r.node ?? { type: 'text', text: r.text, marks: marksOf(r.c, b) }));
    if (content.length) node.content = content;
    cur = [];
    const it = { node, list, p };
    if (mark === 7) { cell.push(it); row.push(cell); cell = []; }
    else if (p.table) cell.push(it);
    else { flushTable(); items.push(it); }
  };

  for (let i = 0; i < np; i++) {
    const a = t.u32(pc + i * 4), z = Math.min(t.u32(pc + i * 4 + 4), total);
    if (a >= total) break;
    const f = t.u32(pc + (np + 1) * 4 + i * 8 + 2), comp = !!(f & 0x40000000), start = comp ? (f & 0x3fffffff) >> 1 : f, sz = comp ? 1 : 2;
    let c = a;
    while (c < z) {
      const o = start + (c - a) * sz, ch = at(cr, o);
      const stop = Math.min(z, ch ? a + Math.ceil((ch.z - start) / sz) : z, c + 4096);
      const n = Math.max(1, stop - c);
      const slice = w.b.subarray(o, o + n * sz), text = comp ? win1252.decode(slice) : utf16.decode(slice);
      let buf = '';
      const props = () => { const ist = at(pr, o)?.istd ?? 0; const b = resolve(ist).c; return ch?.at ? chp(w, ch.at, ch.end, b) : b; };
      let P = props();
      const push = () => {
        if (!buf) return;
        const top = field[field.length - 1];
        if (top && !top.res) top.code += buf;
        else if (!P.hidden) { const h = field.map((x) => /HYPERLINK\s+"([^"]+)"/.exec(x.code)?.[1]).filter(Boolean).pop(); cur.push({ text: buf, c: h && safeHref(h) ? { ...P, link: h } : P }); }
        buf = '';
      };
      for (let k = 0; k < text.length; k++) {
        const cc = text.charCodeAt(k), fo = o + k * sz;
        if (cc >= 32 && cc !== 0xa0) { buf += text[k]; continue; }
        push();
        if (cc === 13 || cc === 7) { endPara(fo, cc); }
        else if (cc === 12) { cur.push({ text: '', c: P, node: { type: 'pageBreak' } }); }
        else if (cc === 11) cur.push({ text: '', c: P, node: { type: 'hardBreak' } });
        else if (cc === 9) buf = '\t';
        else if (cc === 0xa0) buf = '\u00a0';
        else if (cc === 30) buf = '\u2011';
        else if (cc === 0x13) field.push({ code: '', res: false });
        else if (cc === 0x14) { const x = field[field.length - 1]; if (x) x.res = true; }
        else if (cc === 0x15) field.pop();
        else if (cc === 1 && P.pic != null && data && !P.data) {
          const d = new Bin(data), l = d.u32(P.pic);
          const src = findImage(data, P.pic + d.u16(P.pic + 4), P.pic + l);
          if (src) cur.push({ text: '', c: P, node: { type: 'image', attrs: { src, width: Math.round((d.u16(P.pic + 28) / 15) * (d.u16(P.pic + 32) / 1000)) || null, height: Math.round((d.u16(P.pic + 30) / 15) * (d.u16(P.pic + 34) / 1000)) || null } } });
          else lossy.add('some old-style pictures');
        } else if (cc === 8) lossy.add('floating drawings');
        else if (cc === 2) lossy.add('footnotes');
        else if (cc === 5) lossy.add('comments');
        if (cc === 13 || cc === 7) P = (() => { const ist = at(pr, fo + sz)?.istd ?? 0; const b = resolve(ist).c; return ch?.at ? chp(w, ch.at, ch.end, b) : b; })();
      }
      push();
      c += n;
    }
  }
  if (cur.length) endPara(0, 13);
  flushTable();
  const body = nestLists(items);

  const page = { width: 612, height: 792, top: 72, right: 90, bottom: 72, left: 90 };
  { // Page size comes from the last section.
    const [o, l] = fc(6), n = Math.floor((l - 4) / 16);
    const sp = n > 0 ? t.i32(o + (n + 1) * 4 + (n - 1) * 12 + 2) : -1;
    if (sp > 0) for (const { op, at } of sprms(w, sp + 2, sp + 2 + w.u16(sp))) { const k = ({ 0xb01f: 'width', 0xb020: 'height', 0xb021: 'left', 0xb022: 'right', 0x9023: 'top', 0x9024: 'bottom' } as Record<number, keyof typeof page>)[op]; if (k) page[k] = Math.abs(w.i16(at)) / 20; }
  }
  return { data: { kind: 'doc', body: { type: 'doc', content: body.length ? body : [{ type: 'paragraph' }] }, page, defaults: D }, lossy: [...lossy] };
}

/* ---------- PowerPoint ---------- */

interface Rec { ver: number; inst: number; type: number; at: number; end: number }
export function readPpt(bytes: Uint8Array): { data: SlidesData; lossy: string[] } {
  const cfb = openCfb(bytes);
  const s = stream(cfb, 'PowerPoint Document'), cu = stream(cfb, 'Current User');
  if (!s || !cu) throw new Error('This file is not a PowerPoint presentation, or it is damaged.');
  const b = new Bin(s), c = new Bin(cu), pics = stream(cfb, 'Pictures');
  if (c.u32(12) === 0xf3d1c4df) throw new Error('This file is password-protected. Remove the password in the program that made it, then open it here.');
  const rec = (o: number): Rec => ({ ver: b.u16(o) & 15, inst: b.u16(o) >> 4, type: b.u16(o + 2), at: o + 8, end: Math.min(s.length, o + 8 + b.u32(o + 4)) });
  const kids = (r: Rec | undefined): Rec[] => { const out: Rec[] = []; if (r) for (let o = r.at; o + 8 <= r.end; ) { const k = rec(o); out.push(k); o = k.end; } return out; };
  const kid = (r: Rec | undefined, ...path: number[]) => path.reduce<Rec | undefined>((x, t) => kids(x).find((k) => k.type === t), r);

  // Follow the edit chain: newest version of each object wins.
  const persist = new Map<number, number>();
  let docId = 0;
  for (let o = c.u32(16), n = 0; o && n < 1000; n++) {
    const e = rec(o);
    if (e.type !== 4085) break;
    docId ||= b.u32(e.at + 16);
    const d = rec(b.u32(e.at + 12));
    for (let p = d.at; p < d.end; ) { const h = b.u32(p); p += 4; for (let i = 0; i < h >>> 20; i++, p += 4) if (!persist.has((h & 0xfffff) + i)) persist.set((h & 0xfffff) + i, b.u32(p)); }
    o = b.u32(e.at + 8);
  }
  if (!persist.has(docId)) throw new Error('This file is damaged and could not be opened.');
  const doc = rec(persist.get(docId)!);
  const da = kid(doc, 1001);
  const px = (v: number) => round(v / 6, 2); // 576 units per inch -> 96
  const w = px(b.i32(da!.at)), h = px(b.i32(da!.at + 4));
  const fonts = kids(kid(doc, 1010, 2005)).filter((r) => r.type === 4023).map((r) => utf16.decode(s.subarray(r.at, r.at + 64)).split('\0')[0]);
  const blips = kids(kid(doc, 1035, 0xf000, 0xf001)).map((r) => {
    const o = b.u32(r.at + 28);
    if (!pics || o + 8 > pics.length) return null;
    return findImage(pics, o + 8, o + 8 + new Bin(pics).u32(o + 4));
  });
  const lossy = new Set<string>();

  interface Txt { type: number; text: string; style?: Rec }
  const texts = (rs: Rec[]): Txt[] => {
    const out: Txt[] = [];
    for (const r of rs) {
      if (r.type === 3999) out.push({ type: b.u32(r.at), text: '' });
      const l = out[out.length - 1];
      if (!l) continue;
      if (r.type === 4000) l.text = utf16.decode(s.subarray(r.at, r.end));
      else if (r.type === 4008) l.text = win1252.decode(s.subarray(r.at, r.end));
      else if (r.type === 4001) l.style = r;
    }
    return out;
  };
  interface PF { bullet?: boolean; align?: string; before?: number; line?: number }
  /** TextPFException / TextCFException: a mask, then only the fields it names. */
  const readPF = (o: number): [PF, number] => {
    const m = b.u32(o), q: PF = {}; o += 4;
    if (m & 0xf) { if (m & 1) q.bullet = !!(b.u16(o) & 1); o += 2; }
    for (const bit of [7, 4, 6]) if (m & (1 << bit)) o += 2;
    if (m & 0x20) o += 4;
    if (m & 0x800) { q.align = ['left', 'center', 'right', 'justify'][b.u16(o)] ?? 'left'; o += 2; }
    if (m & 0x1000) { const v = b.i16(o); if (v > 0) q.line = round(v / 100, 2); o += 2; }
    if (m & 0x2000) { const v = b.i16(o); q.before = v < 0 ? round(-v / 8, 1) : round((v / 100) * 18, 1); o += 2; }
    for (const bit of [14, 8, 10, 15]) if (m & (1 << bit)) o += 2;
    if (m & 0x100000) o += 2 + b.u16(o) * 4;
    if (m & 0x10000) o += 2;
    if (m & 0xe0000) o += 2;
    if (m & 0x200000) o += 2;
    return [q, o];
  };
  const readCF = (o: number, tcolor: (v: number) => string | undefined): [Run, number] => {
    const m = b.u32(o), r: Run = {}; o += 4;
    if (m & 0xffff) { const f = b.u16(o); if (m & 1) r.b = !!(f & 1); if (m & 2) r.i = !!(f & 2); if (m & 4) r.u = !!(f & 4); o += 2; }
    if (m & 0x10000) { if (fonts[b.u16(o)]) r.font = fonts[b.u16(o)]; o += 2; }
    for (const bit of [21, 22, 23]) if (m & (1 << bit)) o += 2;
    if (m & 0x20000) { r.size = b.u16(o); o += 2; }
    if (m & 0x40000) { const c = tcolor(b.u32(o)); if (c) r.color = c; o += 4; }
    if (m & 0x80000) { const v = b.i16(o); r.va = v > 0 ? 'super' : v < 0 ? 'sub' : undefined; o += 2; }
    return [r, o];
  };
  const slideRefs: { id: number; sid: number; texts: Txt[] }[] = [];
  const swt = (inst: number) => {
    const out: typeof slideRefs = [];
    let group: Rec[] = [];
    const done = () => { if (out.length) out[out.length - 1].texts = texts(group); group = []; };
    for (const r of kids(kids(doc).find((k) => k.type === 4080 && k.inst === inst))) { if (r.type === 1011) { done(); out.push({ id: b.u32(r.at), sid: b.u32(r.at + 12), texts: [] }); } else group.push(r); }
    done();
    return out;
  };
  slideRefs.push(...swt(0));
  const masters = new Map(swt(1).map((m) => [m.sid, m.id]));

  const slideOf = (ref: number, outline: Txt[], decor: boolean, fallbackScheme?: string[], fromMaster?: Map<number, [PF, Run][]>): { master: Map<number, [PF, Run][]>; els: SlideEl[]; bg?: string; scheme: string[] } => {
    const sl = rec(persist.get(ref) ?? 0);
    const cs = kids(sl).find((r) => r.type === 2032 && r.inst === 1);
    const scheme = cs ? Array.from({ length: 8 }, (_, i) => rgb(b.u8(cs.at + i * 4), b.u8(cs.at + i * 4 + 1), b.u8(cs.at + i * 4 + 2))) : fallbackScheme ?? ['#ffffff', '#000000', '#808080', '#000000', '#bbe0e3', '#333399', '#009999', '#99cc00'];
    const color = (v: number): string | undefined => { const f = v >>> 24; if (f === 8 || (f < 8 && f > 0 && false)) return scheme[v & 7]; if (f & 0x10) return undefined; return rgb(v & 255, (v >> 8) & 255, (v >> 16) & 255); };
    const tcolor = (v: number) => { const f = v >>> 24; return f < 8 ? scheme[f] : f === 0xfe ? rgb(v & 255, (v >> 8) & 255, (v >> 16) & 255) : undefined; };
    const props = (r: Rec | undefined) => { const m = new Map<number, number>(); if (r) for (let i = 0; i < r.inst; i++) m.set(b.u16(r.at + i * 6) & 0x3fff, b.u32(r.at + i * 6 + 2)); return m; };

    // A master slide carries the default look of each kind of text.
    const master = new Map(fromMaster);
    for (const r of kids(sl).filter((k) => k.type === 4003)) {
      const lv: [PF, Run][] = [];
      let o = r.at + 2;
      for (let i = 0; i < b.u16(r.at) && o < r.end; i++) { if (r.inst >= 5) o += 2; const [p, e] = readPF(o), [c, z] = readCF(e, tcolor); lv.push([p, c]); o = z; }
      master.set(r.inst, r.inst >= 5 && r.inst !== 5 && master.has(r.inst === 6 ? 0 : 1) ? [...(master.get(r.inst === 6 ? 0 : 1) ?? []).map((q, i): [PF, Run] => [{ ...q[0], ...lv[i]?.[0] }, { ...q[1], ...lv[i]?.[1] }])] : lv);
    }

    const rich = (t: Txt): Node => {
      const title = t.type === 0 || t.type === 6, body = [1, 5, 7, 8].includes(t.type);
      const levels = master.get(t.type) ?? [];
      const defs = (lvl: number): [PF, Run] => {
        let p: PF = { bullet: body && t.type !== 5, align: title && !levels.length ? 'center' : 'left' };
        let r: Run = { font: fonts[0] ?? 'Arial', size: title ? 44 : body ? 28 : 18, color: (title ? scheme[3] : scheme[1]) ?? '#000000' };
        for (const [q, c] of levels.slice(0, lvl + 1)) { p = { ...p, ...q }; r = { ...r, ...c }; }
        return [p, r];
      };
      const text = t.text.replace(/\r$/, '');
      const ps: { n: number; lvl: number; p: PF }[] = [], cs: { n: number; r: Run }[] = [];
      if (t.style) {
        let o = t.style.at;
        for (let left = t.text.length + 1; left > 0 && o < t.style.end; ) { const n = b.u32(o), lvl = b.u16(o + 4); const [p, e] = readPF(o + 6); ps.push({ n, lvl, p }); o = e; left -= n || 1; }
        for (let left = t.text.length + 1; left > 0 && o < t.style.end; ) { const n = b.u32(o); const [r, e] = readCF(o + 4, tcolor); cs.push({ n, r }); o = e; left -= n || 1; }
      }
      const pick = <T extends { n: number }>(a: T[], i: number) => { for (const x of a) { if (i < x.n) return x; i -= x.n; } return a[a.length - 1]; };
      let pos = 0;
      const items = text.split('\r').map((line) => {
        const own = pick(ps, pos), lvl = own?.lvl ?? 0, [dp, def] = defs(lvl), p = { ...dp, ...own?.p }, node: Node = { type: 'paragraph' };
        const a = paraAttrs({ align: p.align, before: p.before, line: p.line }, node, SLIDE_DEFAULTS);
        const content: Node[] = [];
        for (let i = 0; i < line.length; ) {
          let j = i;
          const r = pick(cs, pos + i);
          while (j < line.length && line[j] !== '\u000b' && pick(cs, pos + j) === r) j++;
          if (j > i) content.push({ type: 'text', text: line.slice(i, j), marks: marksOf({ ...def, ...r?.r }, SLIDE_DEFAULTS) });
          if (line[j] === '\u000b') { content.push({ type: 'hardBreak' }); j++; }
          i = j;
        }
        pos += line.length + 1;
        if (Object.keys(a).length) node.attrs = a;
        if (content.length) node.content = joinText(content); else node.attrs = { ...node.attrs, fontSize: def.size };
        return { node, list: p.bullet && line ? { ordered: false, level: lvl } : undefined };
      });
      return { type: 'doc', content: nestLists(items) };
    };

    let bg: string | undefined;
    const els: SlideEl[] = [];
    type Tf = (x: number, y: number) => [number, number];
    const shape = (sp: Rec, tf: Tf, isBg: boolean) => {
      const ks = kids(sp), fsp = ks.find((k) => k.type === 0xf00a), o = props(ks.find((k) => k.type === 0xf00b));
      const kind = fsp?.inst ?? 0, fl = b.u32((fsp?.at ?? 0) + 4);
      const fb = o.get(0x1bf) ?? 0, lb = o.get(0x1ff) ?? 0;
      const filled = fb & 0x100000 ? !!(fb & 0x10) : o.has(0x181) || ![0, 20, 75, 202].includes(kind);
      const pib = o.get(0x186) ? blips[o.get(0x186)! - 1] : null;
      const fill = filled ? (pib ? `url("${pib}") center/100% 100%` : color(o.get(0x181) ?? 0x8000004) ?? scheme[4]) : undefined;
      if (isBg) { if (filled && (o.has(0x181) || pib)) bg = fill; return; }
      if (fl & 0x8) return; // deleted
      const ca = ks.find((k) => k.type === 0xf010), ch = ks.find((k) => k.type === 0xf00f);
      let r: number[];
      if (ch) r = [b.i32(ch.at), b.i32(ch.at + 4), b.i32(ch.at + 8), b.i32(ch.at + 12)];
      else if (ca) { const g = ca.end - ca.at >= 16 ? (i: number) => b.i32(ca.at + i * 4) : (i: number) => b.i16(ca.at + i * 2); r = [g(1), g(0), g(2), g(3)]; }
      else return;
      const [x1, y1] = tf(r[0], r[1]), [x2, y2] = tf(r[2], r[3]);
      const rot = Math.round((o.get(4) ?? 0) / 65536) | 0;
      const geo = { id: uid(), x: px(x1), y: px(y1), w: px(x2 - x1), h: px(y2 - y1), ...(rot ? { rot } : {}) };
      const cd = ks.find((k) => k.type === 0xf011), ph = kids(cd).find((k) => k.type === 3011);
      if (decor && ph) return;
      const pic = o.get(0x104) ? blips[o.get(0x104)! - 1] : null;
      if (kind === 75 || pic) { if (pic) els.push({ ...geo, type: 'image', src: pic }); else lossy.add('old-style (WMF/EMF) pictures and embedded charts'); return; }
      const tb = ks.find((k) => k.type === 0xf00d);
      let t: Txt | undefined;
      if (tb) { const rs = kids(tb), ref = rs.find((k) => k.type === 3998); t = ref ? outline[b.u32(ref.at)] : texts(rs)[0]; }
      const line = lb & 0x80000 ? !!(lb & 8) : o.has(0x1c0) || ![0, 202, 75].includes(kind);
      const sh: ShapeKind = ({ 1: 'rect', 2: 'roundRect', 3: 'ellipse', 4: 'diamond', 5: 'triangle', 13: 'rightArrow', 20: 'line', 32: 'line' } as Record<number, ShapeKind>)[kind] ?? 'rect';
      const isPh = !!ph && !decor;
      if (!t?.text && !fill && !line && !isPh) return;
      if (![0, 1, 2, 3, 4, 5, 13, 20, 32, 202].includes(kind)) lossy.add('some custom shapes (they become rectangles)');
      const anchor = o.get(0x87);
      els.push({
        ...geo, type: 'shape', shape: sh, fill: sh === 'line' ? undefined : isPh && !o.has(0x181) ? undefined : fill, flipV: !!(fl & 0x80) !== !!(fl & 0x40) || undefined,
        ...(line && !(isPh && !o.has(0x1c0)) ? { stroke: color(o.get(0x1c0) ?? 0x8000001) ?? '#000000', strokeW: Math.max(1, round((o.get(0x1cb) ?? 9525) / 9525, 1)) } : {}),
        doc: t?.text ? rich(t) : { type: 'doc', content: [{ type: 'paragraph' }] }, anchor: anchor === 1 || anchor === 4 || (anchor == null && t && (t.type === 0 || t.type === 6)) ? 'middle' : anchor === 2 ? 'bottom' : 'top', inset: [9.6, 4.8, 9.6, 4.8],
      });
    };
    const group = (g: Rec, tf: Tf) => {
      const ks = kids(g), head = ks[0], hk = kids(head);
      const gr = hk.find((k) => k.type === 0xf009), ca = hk.find((k) => k.type === 0xf010), ch = hk.find((k) => k.type === 0xf00f);
      let inner = tf;
      if (gr && (ca || ch)) {
        const [a0, a1, a2, a3] = [0, 4, 8, 12].map((i) => b.i32(gr.at + i));
        const r = ch ? [0, 4, 8, 12].map((i) => b.i32(ch.at + i)) : [2, 0, 4, 6].map((i) => b.i16(ca!.at + i));
        const [X1, Y1] = tf(r[0], r[1]), [X2, Y2] = tf(r[2], r[3]);
        inner = (x, y) => [X1 + ((x - a0) * (X2 - X1)) / (a2 - a0 || 1), Y1 + ((y - a1) * (Y2 - Y1)) / (a3 - a1 || 1)];
      }
      for (const k of ks.slice(1)) k.type === 0xf003 ? group(k, inner) : k.type === 0xf004 && shape(k, inner, false);
    };
    const dg = kid(sl, 1036, 0xf002);
    for (const k of kids(dg)) k.type === 0xf003 ? group(k, (x, y) => [x, y]) : k.type === 0xf004 && shape(k, (x, y) => [x, y], true);
    if (kids(sl).some((r) => r.type === 5000)) lossy.add('animations');
    return { els, bg, scheme, master };
  };

  const slides = slideRefs.map((r): Slide => {
    const sl = rec(persist.get(r.id) ?? 0), sa = kid(sl, 1007);
    const mid = masters.get(b.u32((sa?.at ?? 0) + 12)), fl = b.u16((sa?.at ?? 0) + 20);
    const m = mid != null ? slideOf(mid, [], true) : null;
    const me = slideOf(r.id, r.texts, false, m?.scheme, m?.master);
    return { id: uid(), bg: (fl & 4 ? m?.bg : me.bg) ?? me.bg ?? m?.bg ?? me.scheme[0], els: [...(fl & 1 && m ? m.els : []), ...me.els] };
  });
  return { data: { kind: 'slides', w, h, slides: slides.length ? slides : [{ id: uid(), bg: '#ffffff', els: [] }] }, lossy: [...lossy] };
}
