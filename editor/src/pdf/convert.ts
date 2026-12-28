/**
 * Turns a PDF into an editable document. PDFs only say where each piece of text sits, so lines, paragraphs, columns,
 * lists and tables are worked out from positions. Distances are in points from the top left of the page.
 */
import { marksOf, baseFor, type Run } from '../formats/rich';
import { DOC_DEFAULTS, docOf, type DocData, type Node, type Strip } from '../types';
import { rectOn, type Lib, type Pdf } from './lib';

interface Piece extends Run { t: string }
interface Seg { x: number; r: number; y: number; size: number; runs: Piece[]; rtl?: boolean; img?: Node; top?: number }
interface Row { x: number; r: number; y: number; size: number; cells: Seg[]; img?: Node }
interface Para { rows: Row[]; runs: Piece[]; x: number; first: number; size: number; align?: string; indent: number; marker?: string }
type Block = { p: Para } | { node: Node };
interface Box { x: number; y: number; r: number; b: number }
/** Lines drawn on the page: upright ones separate table cells, level ones separate rows. */
interface Rules { up: Box[]; level: Box[] }
interface Page { w: number; h: number; segs: Seg[]; rules: Rules }

const median = (a: number[]) => (a.length ? [...a].sort((x, y) => x - y)[a.length >> 1] : 0);
const textOf = (r: Piece[]) => r.map((x) => x.t).join('');
const BULLET = /^\s*([•◦▪■□●○‣⁃∙·➢✓\uf0b7\uf0a7\uf0d8\uf0fc]|[-–*o](?=\s))\s*/, NUMBER = /^\s*(\d{1,2})[.)]\s+/;
const MARK = /^\s*([•◦▪■□●○‣⁃∙·➢✓\uf0b7\uf0a7\uf0d8\uf0fc–*o-]|\(?[\da-z]{1,4}[.)])\s*$/i;

const KNOWN: [RegExp, string][] = [[/^timesnewroman|^times/, 'Times New Roman'], [/^arial|^liberationsans/, 'Arial'], [/^helvetica/, 'Helvetica'], [/^couriernew|^courier/, 'Courier New'], [/^calibri|^carlito/, 'Calibri'], [/^cambria|^caladea/, 'Cambria'], [/^trebuchet/, 'Trebuchet MS']];
/** "ABCDEF+TimesNewRomanPS-BoldMT" is Times New Roman. */
export function fontName(raw: string, family = ''): string {
  const n = raw.replace(/^[A-Z]{6}\+/, '').replace(/[-,](Bold|Italic|Oblique|Regular|Roman|Light|Medium|Semi|Black|Book|Narrow|Cond).*$/i, '').replace(/(PS)?MT$/, '').trim();
  const known = KNOWN.find(([re]) => re.test(n.toLowerCase().replace(/[^a-z]/g, '')));
  if (known) return known[1];
  // Made-up names such as "g_d0_f1" or "CMR10" mean nothing outside the PDF.
  if (/^[A-Z][a-z]{2,}( ?[A-Z][A-Za-z]*)*$/.test(n)) return n.replace(/([a-z])([A-Z])/g, '$1 $2');
  return /mono/.test(family) ? 'Courier New' : /sans/.test(family) || !family ? 'Arial' : 'Times New Roman';
}

/** What is drawn on the page besides text. Slices of one picture come back as a single box. */
async function drawings(lib: Lib, page: any, view: any): Promise<{ boxes: Box[]; rules: Rules; dots: Box[] }> {
  const { fnArray, argsArray } = await page.getOperatorList(), O = lib.OPS, mul = lib.Util.transform;
  let m: number[] = view.transform;
  const stack: number[][] = [], out: Box[] = [], rules: Rules = { up: [], level: [] }, dots: Box[] = [];
  const shape = ([x1, y1, x2, y2]: number[]) => {
    const b = rectOn({ transform: m }, [x1, y1, x2, y2]), w = b.r - b.x, h = b.b - b.y;
    if (w > 1.5 && w < 9 && Math.abs(w - h) < 1) dots.push(b);
    if (h > 6) rules.up.push(...(w < 2.5 ? [b] : [{ ...b, r: b.x }, { ...b, x: b.r }]));
    if (w > 6) rules.level.push(...(h < 2.5 ? [b] : [{ ...b, b: b.y }, { ...b, y: b.b }]));
  };
  const add = (k: number[]) => { const xs = [k[4], k[4] + k[0], k[4] + k[2], k[4] + k[0] + k[2]], ys = [k[5], k[5] + k[1], k[5] + k[3], k[5] + k[1] + k[3]]; out.push({ x: Math.max(0, Math.min(...xs)), y: Math.max(0, Math.min(...ys)), r: Math.min(view.width, Math.max(...xs)), b: Math.min(view.height, Math.max(...ys)) }); };
  fnArray.forEach((f: number, i: number) => {
    const a = argsArray[i];
    if (f === O.save || f === O.beginGroup) stack.push(m);
    else if (f === O.restore || f === O.paintFormXObjectEnd || f === O.endGroup) m = stack.pop() ?? m;
    else if (f === O.transform) m = mul(m, a);
    else if (f === O.paintFormXObjectBegin) { stack.push(m); if (a?.[0]) m = mul(m, a[0]); }
    else if (f === O.constructPath) { if (a[2] && a[0] !== O.endPath && a[0] !== O.clip && a[0] !== O.eoClip) shape(a[2]); }
    else if (f === O.paintImageXObject || f === O.paintInlineImageXObject) add(m);
  });
  const boxes = out.filter((b) => b.r - b.x > 0 && b.b - b.y > 0);
  for (let i = 0; i < boxes.length; i++) for (let j = i + 1; j < boxes.length; j++) {
    const a = boxes[i], b = boxes[j];
    if (a.x > b.r + 1 || b.x > a.r + 1 || a.y > b.b + 1 || b.y > a.b + 1) continue;
    boxes[i] = { x: Math.min(a.x, b.x), y: Math.min(a.y, b.y), r: Math.max(a.r, b.r), b: Math.max(a.b, b.b) };
    boxes.splice(j, 1); i = -1; break;
  }
  return { boxes: boxes.filter((b) => b.r - b.x >= 8 && b.b - b.y >= 8), rules, dots };
}
/** Cut the pictures out of the drawn page, so they look as they do in the PDF. */
async function crop(page: any, boxes: Box[]): Promise<(Node | null)[]> {
  const big = page.getViewport({ scale: 1 }), scale = Math.min(2.5, 4000 / Math.max(big.width, big.height)), view = page.getViewport({ scale });
  const canvas = document.createElement('canvas');
  canvas.width = Math.ceil(view.width); canvas.height = Math.ceil(view.height);
  if (!canvas.getContext('2d')) return boxes.map(() => null);
  await page.render({ canvas, viewport: view }).promise;
  const out = boxes.map((b) => {
    const c = document.createElement('canvas'), w = b.r - b.x, h = b.b - b.y;
    c.width = Math.max(1, Math.round(w * scale)); c.height = Math.max(1, Math.round(h * scale));
    c.getContext('2d')!.drawImage(canvas, -Math.round(b.x * scale), -Math.round(b.y * scale));
    const png = c.toDataURL('image/png'), jpg = c.toDataURL('image/jpeg', 0.9);
    c.width = 0;
    return { type: 'image', attrs: { src: jpg.length < png.length * 0.7 ? jpg : png, width: Math.round(w / 0.75), height: Math.round(h / 0.75) } };
  });
  canvas.width = 0;
  return out;
}

async function readPage(lib: Lib, page: any): Promise<Page> {
  const view = page.getViewport({ scale: 1 }), { boxes, rules, dots } = await drawings(lib, page, view);
  const [{ items, styles }, notes] = await Promise.all([page.getTextContent(), page.getAnnotations().catch(() => [])]);
  const links = notes.filter((a: any) => a.subtype === 'Link' && a.url).map((a: any) => ({ url: a.url as string, ...rectOn(view, a.rect) }));
  const fonts = new Map<string, Run>();
  await Promise.all([...new Set<string>(items.map((i: any) => i.fontName).filter(Boolean))].map(async (id) => {
    // Fonts arrive a little after the text. One that never does only costs its name.
    const o: any = await Promise.race([new Promise((ok) => page.commonObjs.get(id, ok)), new Promise((ok) => setTimeout(ok, 3000))]), name: string = o?.name ?? '';
    fonts.set(id, { font: fontName(name, styles[id]?.fontFamily), b: !!(o?.bold || o?.black || /bold|black|heavy/i.test(name)), i: !!(o?.italic || /italic|oblique/i.test(name)) });
  }));
  // Letters that only mean something in the PDF's own font are dropped, except the usual bullets.
  const clean = (s: string): string => s.replace(/[\u0000-\u0008\u00ad]|(?![\uf0b7\uf0a7\uf0d8\uf0fc])[\ue000-\uf8ff]/g, '').replace(/[\ufb00-\ufb06\ufb50-\ufdff\ufe70-\ufefc]+/g, (x) => x.normalize('NFKC'));
  let segs: Seg[] = [], last: Seg | null = null;
  const turned: Seg[] = [];
  for (const it of items) {
    if (!it.str?.trim()) continue;
    const m = lib.Util.transform(view.transform, it.transform), size = Math.round(Math.hypot(m[2], m[3]) * 2) / 2, x = m[4], y = m[5], r = x + it.width;
    if (size < 1) continue;
    const base = { ...fonts.get(it.fontName), size }, t = clean(it.str);
    if (!t.trim()) continue;
    if (Math.abs(m[1]) > 0.1 * Math.abs(m[0]) || m[0] < 0) { turned.push({ x: 0, r: 0, y: 1e6 + turned.length, size, runs: [{ ...base, t }] }); continue; }
    let runs: Piece[] = [{ ...base, t }];
    const l = links.find((k: any) => y - size * 0.3 > k.y - 2 && y - size * 0.3 < k.b + 2 && x < k.r - 1 && r > k.x + 1);
    if (l) {
      // A link may cover only part of this piece; letters are close enough to equally wide to find its words.
      const at = (px: number, end: boolean) => { const n = Math.round(((px - x) / (r - x)) * t.length); if (n <= 1) return end ? n : 0; if (n >= t.length - 1) return t.length; const a = t.lastIndexOf(' ', n), b = t.indexOf(' ', n); return n - a < (b < 0 ? t.length : b) - n ? a + (end ? 0 : 1) : b < 0 ? t.length : b + (end ? 0 : 1); };
      const a = Math.max(0, at(l.x, false)), b = Math.max(a, at(l.r, true));
      runs = [{ ...base, t: t.slice(0, a) }, { ...base, t: t.slice(a, b), link: l.url }, { ...base, t: t.slice(b) }].filter((k) => k.t).flatMap((k) => { const s = /\s+$/.exec(k.t)?.[0]; return 'link' in k && s ? [{ ...k, t: k.t.trimEnd() }, { ...base, t: s }] : [k]; });
    }
    if (last && Math.abs(last.y - y) < 0.1 * size && x > last.r - size && x - last.r < size && last.size === size && it.dir !== 'rtl') {
      if (x - last.r > 0.15 * size && !/\s$/.test(textOf(last.runs)) && !/^\s/.test(t)) last.runs.push({ ...base, t: ' ' });
      last.runs.push(...runs); last.r = Math.max(last.r, r);
    } else segs.push(last = { x, r, y, size, runs, rtl: it.dir === 'rtl' });
  }
  // Some programs draw their bullets instead of typing them.
  for (const b of dots) {
    const y = (b.y + b.b) / 2, s = segs.find((q) => q.x > b.r && q.x - b.r < q.size * 2.5 && y > q.y - q.size * 0.7 && y < q.y && b.b - b.y < q.size * 0.7);
    if (s && !segs.some((q) => q !== s && Math.abs(q.y - s.y) < 2 && q.x < s.x && q.r > b.x - s.size * 3)) segs.push({ x: b.x, r: b.r, y: s.y, size: s.size, runs: [{ ...s.runs[0], link: undefined, t: '•' }] });
  }
  const letters = segs.reduce((n, s) => n + textOf(s.runs).length, 0), area = view.width * view.height;
  // Behind real text, a page-sized picture is a background, or a scan whose text has already been recognised.
  const keep = boxes.filter((b) => (b.r - b.x) * (b.b - b.y) < 0.7 * area || letters < 40);
  const nodes = keep.length ? await crop(page, keep) : [];
  keep.forEach((b, i) => {
    if (!nodes[i]) return;
    // Labels drawn on top of a picture are part of it now.
    segs = segs.filter((s) => s.img || !(s.x > b.x - 1 && s.r < b.r + 1 && s.y - s.size * 0.3 > b.y && s.y - s.size * 0.3 < b.b));
    segs.push({ x: b.x, r: b.r, y: b.b, top: b.y, size: 0, runs: [], img: nodes[i]! });
  });
  page.cleanup();
  return { w: view.width, h: view.height, segs: [...segs, ...turned], rules };
}

/** Page numbers and running titles, the same words in the same place on most pages, become the header and footer. */
function takeRunning(pages: Page[]): { header?: Strip; footer?: Strip } {
  if (pages.length < 3) return {};
  const seen = new Map<string, Set<number>>();
  const key = (s: Seg, p: Page) => (s.img || (s.y > p.h * 0.1 && s.y < p.h * 0.9) || s.y > p.h ? '' : `${Math.round(s.y / 4)}|${textOf(s.runs).trim().replace(/\d+/g, '#')}`);
  pages.forEach((p, i) => p.segs.forEach((s) => { const k = key(s, p); if (k) seen.set(k, (seen.get(k) ?? new Set()).add(i)); }));
  const often = (s: Seg, p: Page) => (seen.get(key(s, p))?.size ?? 0) >= Math.max(3, pages.length / 2), found = new Map<string, { s: Seg; p: Page; texts: string[] }>();
  for (const p of pages) for (const s of p.segs) if (often(s, p)) { const k = key(s, p), f = found.get(k); f ? f.texts.push(textOf(s.runs).trim()) : found.set(k, { s, p, texts: [textOf(s.runs).trim()] }); }
  const strips: Strip[] = [['', '', ''], ['', '', '']];
  for (const { s, p, texts } of [...found.values()].sort((a, b) => a.s.y - b.s.y || a.s.x - b.s.x)) {
    // A number that differs from page to page is the page number; one that never does and fits is how many there are.
    const all = texts.map((t) => t.match(/\d+/g) ?? []), turns = all[0].map((n, i) => all.some((a) => a[i] !== n));
    let i = 0;
    const words = texts[0].replace(/\d+/g, (n) => { const k = i++; return turns[k] ? '{page}' : turns.includes(true) && +n === pages.length ? '{pages}' : n; });
    const mid = (s.x + s.r) / 2, slot = Math.abs(mid - p.w / 2) < p.w * 0.06 ? 1 : mid < p.w / 2 ? 0 : 2, strip = strips[s.y < p.h / 2 ? 0 : 1];
    strip[slot] += (strip[slot] ? ' ' : '') + words;
  }
  for (const p of pages) p.segs = p.segs.filter((s) => !often(s, p));
  const [header, footer] = strips;
  return { ...(header.some(Boolean) ? { header } : {}), ...(footer.some(Boolean) ? { footer } : {}) };
}

/** Split into areas read one after the other: whole width, then left column, then right column. */
function areas(segs: Seg[]): Seg[][] {
  const text = segs.filter((s) => !s.img && s.y < 1e6);
  const L = Math.min(...text.map((s) => s.x)), R = Math.max(...text.map((s) => s.r)), W = R - L;
  let best: { x: number; cross: number } | null = null;
  if (text.length > 14) for (let x = L + W * 0.2; x < R - W * 0.2; x += 2) {
    const cross = text.filter((s) => s.x < x && s.r > x).length;
    if (cross > text.length * 0.25 || (best && cross >= best.cross)) continue;
    // Columns are filled with running text; table cells mostly aren't.
    const left = text.filter((s) => s.r <= x), right = text.filter((s) => s.x >= x), full = (a: Seg[], w: number) => a.filter((s) => s.r - s.x > w * 0.4).length;
    if (full(left, x - L) >= Math.max(5, left.length * 0.6) && full(right, R - x) >= Math.max(5, right.length * 0.6)) best = { x, cross };
  }
  if (!best) return segs.length ? [segs] : [];
  const x = best.x, across = segs.filter((s) => (s.x < x && s.r > x) || s.y >= 1e6).sort((a, b) => a.y - b.y), rest = segs.filter((s) => !across.includes(s));
  const out: Seg[][] = [];
  let wide: Seg[] = [], from = -Infinity;
  const flush = (to: number) => {
    const band = rest.filter((s) => s.y > from && s.y <= to);
    if (band.length) { if (wide.length) out.push(wide); wide = []; out.push(...areas(band.filter((s) => s.r <= x)), ...areas(band.filter((s) => s.x >= x))); }
    from = to;
  };
  for (const s of across) { flush(s.y); wide.push(s); }
  flush(Infinity);
  if (wide.length) out.push(wide);
  return out;
}

function rowsOf(segs: Seg[], rules: Rules): Row[] {
  const groups: Seg[][] = [];
  for (const s of [...segs].sort((a, b) => a.y - b.y)) {
    const g = groups.at(-1), m = g?.reduce((a, b) => (b.size > a.size ? b : a));
    // Small text may sit a little higher or lower: footnote marks and the like.
    if (m && !m.img && !s.img && Math.abs(s.y - m.y) < (s.size > m.size * 0.95 && m.size > s.size * 0.95 ? 0.2 : 0.5) * Math.max(s.size, m.size)) g!.push(s); else groups.push([s]);
  }
  return groups.map((g) => {
    const main = g.reduce((a, b) => (b.size > a.size ? b : a)), { size, y } = main, rtl = g.filter((s) => s.rtl).length > g.length / 2;
    if (main.img) return { x: main.x, r: main.r, y, size: 0, cells: [], img: main.img };
    g.sort((a, b) => a.x - b.x);
    const cells: Seg[] = [];
    for (const s of g) {
      const off = y - s.y, runs = s.size < size * 0.95 && Math.abs(off) > size * 0.1 ? s.runs.map((r) => ({ ...r, size, va: off > 0 ? 'super' as const : 'sub' as const })) : s.runs;
      const c = cells.at(-1), gap = c ? s.x - c.r : 0;
      const marker = c && cells.length === 1 && gap < size * 5 && MARK.test(textOf(c.runs));
      const wall = c && rules.up.some((b) => b.x > c.r - 1 && b.r < s.x + 1 && b.y < y - size * 0.3 && b.b > y - size * 0.3);
      if (c && !wall && (gap < size * 1.6 || marker)) {
        const space: Piece[] = marker ? [{ ...runs[0], link: undefined, t: ' ' }] : gap > size * 0.15 && !/\s$/.test(textOf(c.runs)) && !/^\s/.test(runs[0].t) ? [{ ...runs[0], link: undefined, t: ' ' }] : [];
        c.runs = rtl ? [...runs, ...space, ...c.runs] : [...c.runs, ...space, ...runs];
        c.r = Math.max(c.r, s.r);
      } else cells.push({ ...s, runs: [...runs], rtl });
    }
    if (rtl) cells.reverse();
    return { x: Math.min(...g.map((s) => s.x)), r: Math.max(...g.map((s) => s.r)), y, size, cells };
  });
}

/** Rows whose pieces line up under each other. Returns the table and the row after it. */
function tableAt(rows: Row[], i: number): { rows: Row[]; cols: { x: number; r: number }[]; end: number } | null {
  if (rows[i].cells.length < 2) return null;
  let cols = rows[i].cells.map(({ x, r }) => ({ x, r })), end = i + 1, multi = 1, sure = 0;
  for (let j = i + 1; j < rows.length; j++) {
    const w = rows[j], gap = w.y - rows[j - 1].y;
    if (w.img || !w.cells.length || gap > Math.max(w.size, rows[j - 1].size) * 4) break;
    if (w.cells.length === 1) {
      // The rest of a long cell.
      const c = w.cells[0];
      if (gap > w.size * 1.6 || cols.filter((k) => c.x < k.r && c.r > k.x).length !== 1 || (c.x < cols[0].x + 2 && c.r > cols[0].r + 2)) break;
      end = j + 1; continue;
    }
    const next = [...cols, ...w.cells.map(({ x, r }) => ({ x, r }))].sort((a, b) => a.x - b.x).reduce<{ x: number; r: number }[]>((o, c) => { const p = o.at(-1); if (p && c.x < p.r + 2) p.r = Math.max(p.r, c.r); else o.push({ ...c }); return o; }, []);
    if (next.length < Math.max(2, cols.length)) break;
    cols = next; multi++; end = j + 1; sure = end;
  }
  return multi > 1 ? { rows: rows.slice(i, end), cols, end: Math.max(end, sure) } : null;
}
function tableNode(t: { rows: Row[]; cols: { x: number; r: number }[] }, d: DocData, rules: Rules): Node {
  const L = t.cols[0].x, R = t.cols.at(-1)!.r, line = (i: number) => rules.level.some((b) => b.x < R && b.r > L && (b.y + b.b) / 2 > t.rows[i - 1].y - 1 && (b.y + b.b) / 2 < t.rows[i].y - t.rows[i].size * 0.5), ruled = t.rows.some((_, i) => i > 0 && line(i));
  const gaps = t.rows.slice(1).map((r, i) => r.y - t.rows[i].y), min = Math.min(...gaps), spread = Math.max(...gaps) > min * 1.35;
  const lines: Piece[][][] = [];
  t.rows.forEach((r, i) => {
    // Lines much closer together than the rest are one row whose cells wrap.
    const more = i > 0 && (ruled ? !line(i) : r.cells.length === 1 || (spread && gaps[i - 1] <= Math.min(min * 1.15, r.size * 1.5)));
    if (!more) lines.push(t.cols.map(() => []));
    for (const c of r.cells) { const k = t.cols.findIndex((q) => c.x < q.r && c.r > q.x), cell = lines.at(-1)![Math.max(0, k)]; if (cell.length) cell.push({ ...c.runs[0], t: ' ' }); cell.push(...c.runs); }
  });
  const edge = [L, ...t.cols.slice(1).map((c, i) => (c.x + t.cols[i].r) / 2), R], width = (i: number) => Math.max(24, Math.round((edge[i + 1] - edge[i]) / 0.75) + 14);
  return { type: 'table', content: lines.map((row) => ({ type: 'tableRow', content: row.map((runs, i) => { const p: Node = { type: 'paragraph', attrs: { after: 0 } }; return { type: 'tableCell', attrs: { colspan: 1, rowspan: 1, colwidth: [width(i)] }, content: [{ ...p, ...inline(runs, p, d) }] }; }) })) };
}

function inline(runs: Piece[], node: Node, d: DocData): { content?: Node[] } {
  const base = baseFor(node, d.defaults), out: Node[] = [];
  const all = runs.map((r) => ({ ...r, t: r.t.replace(/[\u00a0\s]+/g, (s) => (s.includes('\t') ? '\t' : ' ')) }));
  if (all.length) { all[0].t = all[0].t.trimStart(); all[all.length - 1].t = all.at(-1)!.t.trimEnd(); }
  let key = '';
  for (const { t, ...r } of all) {
    if (!t) continue;
    // Spaces take on the look of the words before them.
    const marks = marksOf({ ...r, color: '#000000' }, base), k = JSON.stringify(marks), p = out.at(-1);
    if (p && (k === key || (!t.trim() && !p.marks?.some((m) => /link|script/.test(m.type))))) p.text += t; else { out.push({ type: 'text', text: t, ...(marks.length ? { marks } : {}) }); key = k; }
  }
  return out.length ? { content: out } : {};
}

const rowRuns = (r: Row) => r.cells.flatMap((c, i) => (i ? [{ ...c.runs[0], link: undefined, t: '\t' }, ...c.runs] : c.runs));
const bold = (r: Row) => r.cells.every((c) => c.runs.every((x) => x.b || !x.t.trim()));

function blocks(rows: Row[], L: number, R: number, d: DocData, rules: Rules): Block[] {
  const pitch = median(rows.slice(1).map((r, i) => (r.size && rows[i].size === r.size ? (r.y - rows[i].y) / r.size : 0)).filter((g) => g > 0.8 && g < 2.2)) || 1.2;
  const out: Block[] = [], W = R - L;
  const joins = (p: Para, b: Row) => {
    const a = p.rows.at(-1)!, gap = b.y - a.y, words = textOf(rowRuns(b)).trim(), first = (b.r - b.x) * ((words.split(' ')[0].length + 1) / Math.max(1, words.length));
    if (Math.abs(a.size - b.size) > a.size * 0.08 || bold(a) !== bold(b) || a.y >= 1e6 || a.cells.length > 1 || b.cells.length > 1 || b.cells[0].rtl !== a.cells[0].rtl) return false;
    if (gap > a.size * Math.max(1.35, pitch * 1.18) || BULLET.test(words + ' ') || NUMBER.test(words + ' ')) return false;
    const mid = (r: Row) => Math.abs(r.x - L - (R - r.r)) < W * 0.03 && r.x - L > W * 0.04;
    if (mid(a) && mid(b)) return true;
    // If the next word would have fitted, the line was ended on purpose.
    if ((b.cells[0].rtl ? a.x - L : R - a.r) > first + a.size * 0.5) return false;
    return p.marker || p.rows.length > 1 ? Math.abs(b.x - (p.rows.length > 1 ? a.x : p.x)) < a.size * 1.2 || !!b.cells[0].rtl : b.x < a.x + a.size * 0.8 || !!b.cells[0].rtl;
  };
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (r.img) {
      const max = (d.page.width - d.page.left - d.page.right) / 0.75, a = r.img.attrs!, k = Math.min(1, max / a.width), mid = Math.abs((r.x + r.r) / 2 - (L + R) / 2) < W * 0.05 && r.x - L > W * 0.05;
      out.push({ node: { type: 'paragraph', attrs: mid ? { textAlign: 'center' } : {}, content: [{ type: 'image', attrs: { ...a, width: Math.round(a.width * k), height: Math.round(a.height * k) } }] } });
      continue;
    }
    const t = tableAt(rows, i);
    if (t) { out.push({ node: tableNode(t, d, rules) }); i = t.end - 1; continue; }
    const prev = out.at(-1), runs = rowRuns(r), text = textOf(runs), marker = BULLET.exec(text)?.[0] ?? NUMBER.exec(text)?.[0];
    if (prev && 'p' in prev && joins(prev.p, r)) {
      const p = prev.p, z = p.runs.at(-1)!;
      // "exam-" + "ple" is one word again.
      if (/[a-z]-$/.test(z.t) && /^[a-z]/.test(text)) z.t = z.t.slice(0, -1); else if (!/\s$/.test(z.t)) p.runs.push({ ...z, t: ' ' });
      p.runs.push(...runs); p.rows.push(r);
      continue;
    }
    out.push({ p: { rows: [r], runs: [...runs], x: marker ? r.x + (r.r - r.x) * (marker.length / Math.max(1, text.length)) : r.x, first: r.x, size: r.size, indent: 0, marker } });
  }
  for (const b of out) if ('p' in b) {
    const { rows: q, marker } = b.p, x = Math.min(...(q.length > 1 ? q.slice(1) : q).map((r) => r.x)), off = q.map((r) => r.x - L), end = q.map((r) => R - r.r);
    if (q[0].cells[0].rtl) b.p.align = 'right';
    else if (q[0].cells.length === 1 && off.every((o, i) => o > W * 0.04 && Math.abs(o - end[i]) < W * 0.03)) b.p.align = 'center';
    else if (off.every((o, i) => o > W * 0.3 && end[i] < 3)) b.p.align = 'right';
    else {
      if (q.length > 2 && end.slice(0, -1).every((e) => e < 2)) b.p.align = 'justify';
      if (!marker) { b.p.indent = Math.max(0, Math.round(x - L)); b.p.first = q.length > 1 ? Math.round(q[0].x - x) : 0; }
    }
    if (b.p.indent < 4) b.p.indent = 0;
    if (Math.abs(b.p.first) < 4 || marker || b.p.align === 'center' || b.p.align === 'right') b.p.first = 0;
  }
  return out;
}

/** Bullets and numbers in a row become a real list, deeper ones nested. */
function listNode(items: { p: Para; x: number }[], d: DocData): Node[] {
  const out: Node[] = [];
  for (let i = 0; i < items.length; ) {
    const { p, x } = items[i], text = textOf(p.runs), num = NUMBER.exec(text), cut = (num ?? BULLET.exec(text))![0].length;
    let n = cut;
    const runs = p.runs.map((r) => { const k = Math.min(n, r.t.length); n -= k; return { ...r, t: r.t.slice(k) }; }).filter((r) => r.t);
    const para: Node = { type: 'paragraph' }, item: Node = { type: 'listItem', content: [{ ...para, ...inline(runs, para, d) }] };
    let j = i + 1;
    while (j < items.length && items[j].x > x + 6) j++;
    if (j > i + 1) item.content!.push(...listNode(items.slice(i + 1, j), d));
    const list = out.at(-1), type = num ? 'orderedList' : 'bulletList';
    if (list?.type === type && (!num || +num[1] === (list.attrs?.start ?? 1) + list.content!.length)) list.content!.push(item);
    else out.push({ type, ...(num ? { attrs: { start: +num[1] } } : {}), content: [item] });
    i = j;
  }
  return out;
}

export async function pdfToDoc({ lib, doc }: Pdf, onPage?: (n: number) => void): Promise<{ data: DocData; words: boolean }> {
  const pages: Page[] = [];
  for (let n = 1; n <= doc.numPages; n++) { onPage?.(n); pages.push(await readPage(lib, await doc.getPage(n))); }
  const running = takeRunning(pages);
  const text = pages.flatMap((p) => p.segs.filter((s) => !s.img && s.y < 1e6)), count = new Map<string, number>(), sizes = new Map<number, number>();
  for (const s of text) for (const r of s.runs) { count.set(r.font!, (count.get(r.font!) ?? 0) + r.t.length); sizes.set(s.size, (sizes.get(s.size) ?? 0) + r.t.length); }
  const most = <T,>(m: Map<T, number>, or: T) => [...m].sort((a, b) => b[1] - a[1])[0]?.[0] ?? or;
  const size = most(sizes, DOC_DEFAULTS.size), { w, h } = pages[0], margin = (v: number[], or: number) => Math.round(Math.min(108, Math.max(28, v.length ? median(v) : or)));
  const full = pages.filter((p) => p.segs.some((s) => !s.img && s.y < 1e6)), edge = (f: (s: Seg) => number, max: boolean) => full.map((p) => p.segs.filter((s) => !s.img && s.y < 1e6).reduce((a, s) => (max ? Math.max(a, f(s)) : Math.min(a, f(s))), max ? -Infinity : Infinity));
  const lefts = edge((s) => s.x, false), rights = edge((s) => s.r, true);
  const d: DocData = {
    kind: 'doc', ...running, body: docOf(), defaults: { ...DOC_DEFAULTS, font: most(count, DOC_DEFAULTS.font), size },
    page: { width: w, height: h, left: margin(lefts, 36), right: margin(rights.map((r) => w - r), 36), top: margin(edge((s) => s.y - s.size, false), 36), bottom: margin([], 36) },
  };
  d.page.bottom = Math.min(72, d.page.top);
  const all: Block[] = [], lineGaps: number[] = [], paraGaps: number[] = [];
  pages.forEach((p, k) => {
    const parts = areas(p.segs);
    for (const segs of parts) {
      const rows = rowsOf(segs, p.rules), t = rows.filter((r) => !r.img && r.y < 1e6);
      let L = Math.min(...t.map((r) => r.x)), R = Math.max(...t.map((r) => r.r));
      if (parts.length === 1 || !t.length) { L = Math.min(L, lefts.length ? median(lefts) : d.page.left); R = Math.max(R, rights.length ? median(rights) : w - d.page.right); }
      const got = blocks(rows, L, R, d, p.rules);
      got.forEach((b, i) => { if (!('p' in b) || b.p.size !== size) return; const q = b.p.rows; q.slice(1).forEach((r, j) => lineGaps.push(r.y - q[j].y)); const nx = got[i + 1]; if (nx && 'p' in nx && nx.p.size === size) paraGaps.push(nx.p.rows[0].y - q.at(-1)!.y); });
      // A sentence that runs on in the next column or page is one paragraph.
      const a = all.at(-1), b = got[0];
      if (a && b && 'p' in a && 'p' in b && a.p.size === b.p.size && !b.p.marker && a.p.align !== 'center' && b.p.align !== 'center' && !/[.!?:]\s*$/.test(textOf(a.p.runs)) && /^\s*[a-z]/.test(textOf(b.p.runs))) { a.p.runs.push({ ...a.p.runs.at(-1)!, t: ' ' }, ...b.p.runs); got.shift(); }
      all.push(...got);
    }
    // A page left part empty was ended on purpose.
    const low = Math.max(0, ...p.segs.filter((s) => s.y < 1e6).map((s) => s.y));
    if (k < pages.length - 1 && p.segs.length && pages[k + 1].segs.length && low < p.h * 0.72) all.push({ node: { type: 'pageBreak' } });
  });
  const lead = median(lineGaps) || size * 1.38;
  d.defaults.line = Math.round(Math.min(2.2, Math.max(0.9, lead / (size * 1.2))) * 100) / 100;
  d.defaults.after = Math.round(Math.min(14, Math.max(0, (paraGaps.length ? median(paraGaps) : lead + 8) - lead)));

  const heads = [...new Set(all.flatMap((b) => ('p' in b && b.p.size >= size * 1.15 && textOf(b.p.runs).length < 200 ? [b.p.size] : [])))].sort((a, b) => b - a);
  const out: Node[] = [];
  let list: { p: Para; x: number }[] = [], brk = false;
  const flush = () => { if (list.length) out.push(...listNode(list, d)); list = []; };
  const put = (n: Node) => { if (brk) { brk = false; n = n.type === 'paragraph' || n.type === 'heading' ? { ...n, content: [{ type: 'pageBreak' }, ...(n.content ?? [])] } : (out.push({ type: 'paragraph', attrs: { after: 0 }, content: [{ type: 'pageBreak' }] }), n); } out.push(n); };
  for (const b of all) {
    if ('node' in b) { flush(); if (b.node.type === 'pageBreak') brk = true; else put(b.node); continue; }
    const p = b.p, level = heads.indexOf(p.size) + 1;
    if (p.marker && !level) { if (brk) { brk = false; flush(); out.push({ type: 'paragraph', attrs: { after: 0 }, content: [{ type: 'pageBreak' }] }); } list.push({ p, x: p.rows[0].x }); continue; }
    flush();
    const attrs: Record<string, any> = {};
    if (p.align) attrs.textAlign = p.align;
    if (p.indent) attrs.indent = p.indent;
    if (p.first) attrs.first = p.first;
    const node: Node = level ? { type: 'heading', attrs: { ...attrs, level: Math.min(level, 6) } } : { type: 'paragraph', attrs };
    put({ ...node, ...inline(p.runs, node, d) });
  }
  flush();
  d.body = docOf(...out);
  return { data: d, words: text.length > 0 };
}
