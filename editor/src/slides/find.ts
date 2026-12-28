import type { Node, SlidesData } from '../types';

export interface Hit { slide: number; el: string; /** Which paragraph of the box, and where in it. */ block: number; from: number; to: number }
const isBlock = (n: Node) => ['paragraph', 'heading', 'codeBlock'].includes(n.type);
const text = (n: Node) => (n.content ?? []).map((c) => (c.type === 'text' ? c.text ?? '' : '\ufffc')).join('');
const blocks = (n: Node, out: Node[] = []): Node[] => { if (isBlock(n)) out.push(n); else n.content?.forEach((c) => blocks(c, out)); return out; };

export function findSlides(d: SlidesData, re: RegExp | null): Hit[] {
  if (!re) return [];
  return d.slides.flatMap((s, slide) => s.els.flatMap((e) => (e.doc ? blocks(e.doc) : []).flatMap((b, block) => [...text(b).matchAll(re)].filter((m) => m[0]).map((m) => ({ slide, el: e.id, block, from: m.index, to: m.index + m[0].length })))));
}
/** New words take the look of the first letter they replace. */
function splice(b: Node, from: number, to: number, by: string): Node {
  const out: Node[] = [];
  let p = 0, put = false;
  for (const c of b.content ?? []) {
    const t = c.type === 'text' ? c.text ?? '' : null, len = t == null ? 1 : t.length, a = Math.max(0, from - p), z = Math.min(len, to - p);
    p += len;
    if (t == null || a >= z) { out.push(c); continue; }
    const n = t.slice(0, a) + (put ? '' : by) + t.slice(z);
    put = true;
    if (n) out.push({ ...c, text: n });
  }
  return { ...b, content: out };
}
export function replaceSlides(d: SlidesData, hits: Hit[], by: string): SlidesData {
  const put = (n: Node, at: { i: number }, list: Hit[]): Node => {
    if (isBlock(n)) { const i = at.i++; return list.filter((h) => h.block === i).sort((a, b) => b.from - a.from).reduce((x, h) => splice(x, h.from, h.to, by), n); }
    return n.content ? { ...n, content: n.content.map((c) => put(c, at, list)) } : n;
  };
  return { ...d, slides: d.slides.map((s, i) => { const l = hits.filter((h) => h.slide === i); return l.length ? { ...s, els: s.els.map((e) => { const q = l.filter((h) => h.el === e.id); return q.length ? { ...e, doc: put(e.doc!, { i: 0 }, q) } : e; }) } : s; }) };
}
