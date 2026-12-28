import JSZip from 'jszip';
import { A4, HEADINGS, SLIDE_DEFAULTS, uid, type Chart, type DocData, type Node, type ShapeKind, type Slide, type SlideEl, type SlidesData, type Strip, type TextDefaults, type Transition } from '../types';
import { Pkg } from './pkg';
import { blankStrip, headings, pieces } from './docparts';
import { chartLabel } from '../chart/model';
import { odfChartBody, readOdfChart } from './odfchart';
import { enhancedPath } from './odfpath';
import { baseFor, cleanFont, flattenLists, nestLists, hex, joinText, marksOf, paraAttrs, paraOf, plainText, runOf, safeHref, type Para, type Run } from './rich';
import { all, attr, dataUrl, esc, kid, kids, num, parseDataUrl, parseXml, round, toXml, XML_HEAD } from './xml';

const U = 'urn:oasis:names:tc:opendocument:xmlns:';
export const ODF_NS = `xmlns:office="${U}office:1.0" xmlns:style="${U}style:1.0" xmlns:text="${U}text:1.0" xmlns:table="${U}table:1.0" xmlns:draw="${U}drawing:1.0" xmlns:fo="${U}xsl-fo-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:svg="${U}svg-compatible:1.0" xmlns:presentation="${U}presentation:1.0" xmlns:chart="${U}chart:1.0" xmlns:number="${U}datastyle:1.0" xmlns:of="${U}of:1.2" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" xmlns:config="${U}config:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:smil="${U}smil-compatible:1.0"`;

/** Length to points. */
export function len(v: string | null | undefined): number | undefined {
  const m = /^(-?[\d.]+)(cm|mm|in|pt|pc|px)$/.exec(v ?? '');
  return m ? round(parseFloat(m[1]) * { cm: 28.3465, mm: 2.83465, in: 72, pt: 1, pc: 12, px: 0.75 }[m[2] as 'cm'], 2) : undefined;
}

const chartNode = (chart: Chart, e: Element): Node => ({ type: 'chart', attrs: { chart, width: Math.round((len(attr(e, 'width')) ?? 360) / 0.75), height: Math.round((len(attr(e, 'height')) ?? 216) / 0.75) } });

export class Odf {
  styles = new Map<string, Element>(); defaults = new Map<string, Element>();
  fonts = new Map<string, string>(); lists = new Map<string, Element>();
  constructor(public content: Document, public styleDoc: Document | undefined, public pkg?: Pkg) {
    for (const d of [styleDoc, content]) {
      if (!d) continue;
      for (const f of all(d, 'font-face')) this.fonts.set(attr(f, 'name') ?? '', cleanFont(attr(f, 'font-family')) ?? '');
      for (const s of all(d, 'style')) this.styles.set(`${attr(s, 'family')}:${attr(s, 'name')}`, s);
      for (const s of all(d, 'default-style')) this.defaults.set(attr(s, 'family') ?? '', s);
      for (const s of all(d, 'list-style')) this.lists.set(attr(s, 'name') ?? '', s);
    }
  }
  static async open(bytes: Uint8Array): Promise<Odf> {
    if (bytes[0] !== 0x50) {
      const d = parseXml(new TextDecoder().decode(bytes));
      return new Odf(d, undefined);
    }
    const pkg = await Pkg.open(bytes);
    if (/encryption-data/.test(pkg.text('META-INF/manifest.xml') ?? '')) throw new Error('This file is password-protected. Remove the password in the program that made it, then open it here.');
    const c = pkg.xml('content.xml');
    if (!c) throw new Error('This file is damaged and could not be opened.');
    return new Odf(c, pkg.xml('styles.xml'), pkg);
  }
  chain(family: string, name: string | null): Element[] {
    const out: Element[] = [];
    for (let s = name ? this.styles.get(`${family}:${name}`) : undefined; s && out.length < 20; s = this.styles.get(`${family}:${attr(s, 'parent-style-name')}`)) out.unshift(s);
    const d = this.defaults.get(family);
    return d ? [d, ...out] : out;
  }
  run(els: Element[], base: Run): Run {
    const r = { ...base };
    for (const s of els) {
      const t = kid(s, 'text-properties');
      if (!t) continue;
      const g = (n: string) => attr(t, n);
      if (g('font-weight')) r.b = g('font-weight') === 'bold' || +g('font-weight')! >= 600;
      if (g('font-style')) r.i = g('font-style') !== 'normal';
      if (g('text-underline-style')) r.u = g('text-underline-style') !== 'none';
      if (g('text-line-through-style') || g('text-line-through-type')) r.s = (g('text-line-through-style') ?? g('text-line-through-type')) !== 'none';
      if (hex(g('color'))) r.color = hex(g('color'));
      const fs = g('font-size');
      if (fs) r.size = fs.endsWith('%') ? round((r.size ?? 12) * parseFloat(fs) / 100, 1) : len(fs) ?? r.size;
      const f = g('font-name') ? this.fonts.get(g('font-name')!) || g('font-name')! : t.getAttribute('fo:font-family');
      if (f) r.font = cleanFont(f);
      const bg = g('background-color');
      if (bg) r.hl = hex(bg);
      const tp = g('text-position');
      if (tp) r.va = /^(sub|-)/.test(tp) ? 'sub' : /^0%/.test(tp) ? undefined : 'super';
    }
    return r;
  }
  para(els: Element[], base: Para): Para {
    const p = { ...base };
    for (const s of els) {
      const t = kid(s, 'paragraph-properties');
      if (!t) continue;
      const al = attr(t, 'text-align');
      if (al) p.align = ({ start: 'left', end: 'right', center: 'center', justify: 'justify' } as Record<string, string>)[al] ?? al;
      p.indent = len(attr(t, 'margin-left')) ?? p.indent;
      p.first = len(attr(t, 'text-indent')) ?? p.first;
      const m = len(t.getAttribute('fo:margin'));
      p.before = len(attr(t, 'margin-top')) ?? m ?? p.before;
      p.after = len(attr(t, 'margin-bottom')) ?? m ?? p.after;
      const lh = attr(t, 'line-height');
      if (lh?.endsWith('%')) p.line = parseFloat(lh) / 100;
    }
    return p;
  }
  /** The chart in a frame, if that is what it holds. */
  chart(frame: Element, book = false): Chart | null {
    const ob = kid(frame, 'object'), href = attr(ob, 'href')?.replace(/^\.\//, '').replace(/\/$/, '');
    try { return ob ? readOdfChart(kid(ob, 'document') ?? this.pkg?.xml(`${href}/content.xml`)?.documentElement, book) : null; } catch { return null; }
  }
  image(frame: Element): string | null {
    for (const im of kids(frame, 'image')) {
      const href = attr(im, 'href');
      const b64 = kid(im, 'binary-data')?.textContent;
      if (b64) return 'data:image/png;base64,' + b64.replace(/\s/g, '');
      const b = href && this.pkg?.bytes(href.replace(/^\.\//, ''));
      if (b && /\.(png|jpe?g|gif|bmp|svg|webp)$/i.test(href!)) return dataUrl(href!, b);
    }
    return null;
  }

  /** Paragraphs, lists and tables under `parent`. `family`/`own` add a shape's own text formatting. */
  blocks(parent: Element, D: TextDefaults, own: Element[] = [], slide = false): Node[] {
    const inlines = (p: Element, r0: Run, node: Node): Node[] => {
      const b = baseFor(node, D), out: Node[] = [];
      const walk = (el: Element, r: Run) => {
        for (let c = el.firstChild; c; c = c.nextSibling) {
          if (c.nodeType === 3) { out.push({ type: 'text', text: (c.nodeValue ?? '').replace(/[ \t\r\n]+/g, ' '), marks: marksOf(r, b) }); continue; }
          if (c.nodeType !== 1) continue;
          const e = c as Element;
          const t = (text: string) => out.push({ type: 'text', text, marks: marksOf(r, b) });
          switch (e.localName) {
            case 'span': walk(e, this.run(this.chain('text', attr(e, 'style-name')).filter((s) => s.localName !== 'default-style'), r)); break;
            case 'a': walk(e, { ...r, link: safeHref(attr(e, 'href')) ?? undefined }); break;
            case 's': t(' '.repeat(num(e, 'c') ?? 1)); break;
            case 'tab': t('\t'); break;
            case 'line-break': out.push({ type: 'hardBreak' }); break;
            case 'frame': {
              const ch = this.chart(e);
              if (ch) { out.push(chartNode(ch, e)); break; }
              const src = this.image(e);
              if (src) out.push({ type: 'image', attrs: { src, width: Math.round((len(attr(e, 'width')) ?? 200) / 0.75), height: Math.round((len(attr(e, 'height')) ?? 150) / 0.75) } });
              else if (kid(e, 'text-box')) for (const x of all(e, 'p')) walk(x, r);
              break;
            }
            case 'note': out.push({ type: 'footnote', attrs: { text: kids(kid(e, 'note-body')).map((x) => x.textContent).join('\n').trim() } }); break;
            case 'page-number': if (slide) out.push({ type: 'slideNum', marks: marksOf(r, b) }); else walk(e, r); break;
            case 'annotation': case 'annotation-end': case 'bookmark': case 'bookmark-start': case 'bookmark-end': case 'soft-page-break': case 'tracked-changes': break;
            default: walk(e, r);
          }
        }
      };
      walk(p, r0);
      const j = joinText(out);
      // ODF collapses leading and trailing white space in a paragraph.
      if (j[0]?.type === 'text') j[0].text = j[0].text!.replace(/^ /, '');
      return joinText(j);
    };
    const para = (p: Element, inList: boolean): Node[] => {
      const lvl = p.localName === 'h' ? Math.min(6, num(p, 'outline-level') ?? 1) : 0;
      const node: Node = lvl ? { type: 'heading', attrs: { level: lvl } } : { type: 'paragraph' };
      const ch = this.chain('paragraph', attr(p, 'style-name'));
      const styles = [...(own.length ? own : []), ...(own.length ? ch.filter((s) => s.localName !== 'default-style') : ch)];
      const pr = this.para(styles, { align: 'left', before: 0, after: 0, line: 1 });
      if (inList) { pr.indent = 0; pr.first = 0; }
      const brk = !slide && styles.some((s) => attr(kid(s, 'paragraph-properties'), 'break-before') === 'page');
      const a = { ...paraAttrs(pr, node, D), ...(brk ? { breakBefore: true } : {}) };
      if (Object.keys(a).length) node.attrs = { ...node.attrs, ...a };
      const c = inlines(p, this.run(styles, { font: D.font, size: slide ? D.size : 12, color: '#000000' }), node);
      if (c.length) node.content = c;
      return [node];
    };
    const list = (l: Element, level: number, name: string | null): Node => {
      const nm = attr(l, 'style-name') ?? name;
      const def = kids(this.lists.get(nm ?? '')).find((x) => num(x, 'level') === level);
      const ordered = def?.localName === 'list-level-style-number' && !!attr(def, 'num-format');
      const fmt = attr(def, 'num-format');
      return {
        type: ordered ? 'orderedList' : 'bulletList',
        ...(ordered ? { attrs: { start: num(kid(l, 'list-item'), 'start-value') ?? num(def!, 'start-value') ?? 1, type: fmt && fmt !== '1' ? fmt : null } } : {}),
        content: kids(l).filter((x) => x.localName === 'list-item' || x.localName === 'list-header').map((it) => {
          const c = kids(it).flatMap((x) => (x.localName === 'list' ? [list(x, level + 1, nm)] : x.localName === 'p' || x.localName === 'h' ? para(x, true) : []));
          if (!c.length || c[0].type.endsWith('List')) c.unshift({ type: 'paragraph', attrs: { filler: true } });
          if (c[0].type === 'heading') c[0] = { ...c[0], type: 'paragraph' };
          return { type: 'listItem', content: c };
        }),
      };
    };
    const visit = (el: Element): Node[] => kids(el).flatMap((c): Node[] => {
      switch (c.localName) {
        case 'p': case 'h': return para(c, false);
        // Office wraps ordinary slide text in lists whose levels have no bullet.
        case 'list': {
          const def = kids(this.lists.get(attr(c, 'style-name') ?? '')).find((x) => num(x, 'level') === 1);
          if (slide && !(attr(def, 'bullet-char') || attr(def, 'num-format') || def?.localName === 'list-level-style-image')) return all(c, 'p').flatMap((x) => para(x, false));
          const l = list(c, 1, null); return l.content!.length ? [l] : [];
        }
        case 'table': { const t = this.table(c, D, slide); return t ? [t] : []; }
        case 'table-of-content': return [{ type: 'toc', attrs: { title: all(c, 'index-title').flatMap((x) => (x.localName === 'index-title' ? kids(x) : [])).map((x) => x.textContent).join(' ') } }];
        case 'section': case 'index-body': case 'illustration-index': case 'alphabetical-index': case 'bibliography': case 'index-title': case 'user-index': case 'table-index': return visit(c);
        case 'frame': { const ch = this.chart(c); if (ch) return [{ type: 'paragraph', content: [chartNode(ch, c)] }]; const src = this.image(c); return src ? [{ type: 'paragraph', content: [{ type: 'image', attrs: { src, width: Math.round((len(attr(c, 'width')) ?? 200) / 0.75), height: Math.round((len(attr(c, 'height')) ?? 150) / 0.75) } }] }] : []; }
        default: return [];
      }
    });
    const out = visit(parent);
    // Impress writes one list per bullet; stitch them back together.
    const flat = flattenLists(out).filter((x) => !x.node.attrs?.filler);
    return slide && flat.some((x) => x.list) ? nestLists(flat.map(({ node, list: l }) => ({ node, list: l && { ordered: l.ordered, level: l.level, type: l.type, start: l.start + l.index } }))) : out;
  }
  table(t: Element, D: TextDefaults, slide = false): Node | null {
    const cols = all(t, 'table-column').flatMap((c) => {
      const w = len(attr(kid(this.styles.get(`table-column:${attr(c, 'style-name')}`), 'table-column-properties'), 'column-width'));
      return Array(Math.min(100, num(c, 'number-columns-repeated') ?? 1)).fill(w ? Math.round(w / 0.75) : null);
    });
    const rows = [...kids(kid(t, 'table-header-rows'), 'table-row'), ...kids(t, 'table-row'), ...kids(kid(t, 'table-rows'), 'table-row')].map((r) => {
      let col = 0;
      const cells: Node[] = [];
      for (const c of kids(r)) {
        const rep = Math.min(100, num(c, 'number-columns-repeated') ?? 1);
        if (c.localName !== 'table-cell') { col += rep; continue; }
        for (let i = 0; i < rep; i++) {
          const cs = num(c, 'number-columns-spanned') ?? 1;
          const st = this.chain('table-cell', attr(c, 'style-name'));
          const bg = st.map((s) => attr(kid(s, 'table-cell-properties'), 'background-color') ?? attr(kid(s, 'graphic-properties'), 'fill-color')).filter(Boolean).pop();
          const w = cols.slice(col, col + cs);
          const inner = this.blocks(c, D, slide ? st : [], slide);
          cells.push({ type: 'tableCell', attrs: { colspan: cs, rowspan: num(c, 'number-rows-spanned') ?? 1, colwidth: w.length === cs && w.every(Boolean) ? w : null, background: hex(bg) ?? null }, content: inner.length ? inner : [{ type: 'paragraph' }] });
          col++;
        }
      }
      return { type: 'tableRow', content: cells } as Node;
    }).filter((r) => r.content!.length);
    return rows.length ? { type: 'table', content: rows } : null;
  }
}

export async function readOdt(bytes: Uint8Array): Promise<{ data: DocData; lossy: string[] }> {
  const o = await Odf.open(bytes);
  const body = all(o.content, 'text').find((e) => e.parentElement?.localName === 'body');
  if (!body) throw new Error('This file has no document text in it.');
  const std = o.chain('paragraph', 'Standard');
  const r = o.run(std, { font: 'Liberation Serif', size: 12, color: '#000000' }), p = o.para(std, { after: 0, line: 1 });
  const D: TextDefaults = { font: r.font!, size: r.size!, color: r.color!, after: p.after!, line: p.line! };
  const sd = o.styleDoc ?? o.content;
  const master = all(sd, 'master-page').find((m) => attr(m, 'name') === 'Standard') ?? all(sd, 'master-page')[0];
  const pl = all(sd, 'page-layout').find((x) => attr(x, 'name') === attr(master, 'page-layout-name'));
  const g = (n: string) => len(attr(kid(pl, 'page-layout-properties'), n)) ?? len(attr(kid(pl, 'page-layout-properties'), 'margin'));
  const blocks = o.blocks(body, D);
  const lossy: string[] = [];
  const has = (n: string) => all(o.content, n).length > 0;
  const strip = (k: 'header' | 'footer'): Strip | undefined => {
    const ps = kids(kid(master, k));
    if (!ps.length) return undefined;
    if (ps.length > 1 || ps[0].localName !== 'p' || all(ps[0], 'frame').length || kids(master).some((e) => /^(header|footer)-(left|first)$/.test(e.localName))) lossy.push(`part of the ${k}`);
    const p = ps.find((x) => x.localName === 'p');
    if (!p) return undefined;
    const say = (n: globalThis.Node): string => (n.nodeType === 3 ? (n.nodeValue ?? '').replace(/\s+/g, ' ') : n.nodeType !== 1 ? '' : (n as Element).localName === 'page-number' ? '{page}' : (n as Element).localName === 'page-count' ? '{pages}' : (n as Element).localName === 'tab' ? '\t' : (n as Element).localName === 's' ? ' '.repeat(num(n as Element, 'c') ?? 1) : (n as Element).localName === 'frame' ? '' : Array.from(n.childNodes).map(say).join(''));
    const t = say(p).split('\t').map((x) => x.trim()), al = o.para(o.chain('paragraph', attr(p, 'style-name')), { align: 'left' } as Para).align;
    const s: Strip = t.length > 1 ? [t[0], t[1], t.slice(2).join(' ')] : al === 'center' ? ['', t[0], ''] : al === 'right' ? ['', '', t[0]] : [t[0], '', ''];
    return s.some(Boolean) ? s : undefined;
  };
  const header = strip('header'), footer = strip('footer');
  // The body starts below the header, which has its own height inside the page.
  const room = (k: string) => { const e = kid(pl, k + '-style', 'header-footer-properties'); return kid(master, k) && attr(kid(master, k), 'display') !== 'false' ? (len(attr(e, 'height')) ?? len(attr(e, 'min-height')) ?? 0) : 0; };
  if (all(o.content, 'note').some((n) => attr(n, 'note-class') === 'endnote')) lossy.push('endnotes (they become footnotes)');
  if (has('annotation')) lossy.push('comments');
  if (has('tracked-changes')) lossy.push('tracked changes');
  if (has('custom-shape') || all(o.content, 'object').some((e) => !o.chart(e.parentElement!))) lossy.push('drawings and embedded objects');
  return {
    lossy,
    data: {
      kind: 'doc', body: { type: 'doc', content: blocks.length ? blocks : [{ type: 'paragraph' }] }, defaults: D, ...(header ? { header } : {}), ...(footer ? { footer } : {}),
      page: { width: len(attr(kid(pl, 'page-layout-properties'), 'page-width')) ?? A4.width, height: len(attr(kid(pl, 'page-layout-properties'), 'page-height')) ?? A4.height, top: round((g('margin-top') ?? 57) + room('header'), 1), right: g('margin-right') ?? 57, bottom: round((g('margin-bottom') ?? 57) + room('footer'), 1), left: g('margin-left') ?? 57 },
    },
  };
}

/* ---------- writing ---------- */

/** Collects automatic styles, one per distinct property set. */
export class AutoStyles {
  private m = new Map<string, string>();
  /** Notes numbered so far, and the headings a contents list shows. */
  notes = 0; toc: ReturnType<typeof headings> = [];
  media = new Map<string, { path: string; bytes: Uint8Array; mime: string }>();
  get(family: string, props: string, parent = '', prefix = family[0].toUpperCase(), extra = ''): string {
    const key = `style:family="${family}"${parent ? ` style:parent-style-name="${parent}"` : ''}${extra}>${props}`;
    let n = this.m.get(key);
    if (!n) this.m.set(key, (n = `${prefix}${this.m.size + 1}`));
    return n;
  }
  xml() { return [...this.m].map(([k, n]) => `<style:style style:name="${n}" ${k}</style:style>`).join(''); }
  objects: string[] = [];
  /** Embed a chart; returns the element that shows it. */
  chart(c: Chart, w: number, h: number): string {
    this.objects.push(odfChartBody(c, w, h));
    return `<draw:object xlink:href="./Object ${this.objects.length}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>`;
  }
  image(src: string): string | null {
    const have = this.media.get(src);
    if (have) return have.path;
    const im = parseDataUrl(src);
    if (!im) return null;
    const path = `Pictures/img${this.media.size + 1}.${im.ext}`;
    this.media.set(src, { path, bytes: im.bytes, mime: im.mime });
    return path;
  }
}
const pt = (n: number) => `${round(n, 2)}pt`;

export function textProps(r: Run, b?: Run): string {
  const x: string[] = [];
  const d = (k: keyof Run) => !b || r[k] !== b[k];
  if (d('font')) x.push(`fo:font-family="${esc(r.font)}"`);
  if (d('size')) x.push(`fo:font-size="${r.size}pt"`);
  if (d('color')) x.push(`fo:color="${r.color}"`);
  if (r.b) x.push('fo:font-weight="bold"');
  if (r.i) x.push('fo:font-style="italic"');
  if (r.u) x.push('style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"');
  if (r.s) x.push('style:text-line-through-style="solid"');
  if (r.hl) x.push(`fo:background-color="${r.hl}"`);
  if (r.va) x.push(`style:text-position="${r.va} 58%"`);
  return x.length ? `<style:text-properties ${x.join(' ')}/>` : '';
}
export const spaces = (t: string) => esc(t).replace(/\t/g, '<text:tab/>').replace(/ {2,}/g, (m) => ` <text:s text:c="${m.length - 1}"/>`).replace(/^ /, '<text:s/>').replace(/ $/, '<text:s/>');

export function odfBlocks(nodes: Node[], D: TextDefaults, au: AutoStyles, slide = false): string {
  const inline = (n: Node): string => {
    const b = baseFor(n, D);
    const base: Run = { font: b.font, size: b.size, color: b.color };
    return (n.content ?? []).map((c) => {
      if (c.type === 'text') {
        const r = runOf(c.marks, b);
        const pr = textProps(r, base);
        const t = pr ? `<text:span text:style-name="${au.get('text', pr)}">${spaces(c.text!)}</text:span>` : spaces(c.text!);
        return r.link && safeHref(r.link) ? `<text:a xlink:type="simple" xlink:href="${esc(r.link)}">${t}</text:a>` : t;
      }
      if (c.type === 'hardBreak') return '<text:line-break/>';
      if (c.type === 'image') {
        const path = au.image(c.attrs?.src ?? '');
        return path ? `<draw:frame text:anchor-type="as-char" svg:width="${pt((c.attrs!.width || 300) * 0.75)}" svg:height="${pt((c.attrs!.height || 200) * 0.75)}"><draw:image xlink:href="${path}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>` : '';
      }
      if (c.type === 'chart') { const { chart, width = 480, height = 288 } = c.attrs!; return `<draw:frame text:anchor-type="as-char" svg:width="${pt(width * 0.75)}" svg:height="${pt(height * 0.75)}">${au.chart(chart, width, height)}<svg:title>${esc(chartLabel(chart))}</svg:title></draw:frame>`; }
      if (c.type === 'slideNum') return inline({ ...n, content: [{ type: 'text', text: '\ue000', marks: c.marks }] }).replace('\ue000', '<text:page-number>1</text:page-number>');
      if (c.type === 'footnote') { const k = ++au.notes; return `<text:note text:id="ftn${k}" text:note-class="footnote"><text:note-citation>${k}</text:note-citation><text:note-body>${String(c.attrs?.text ?? '').split('\n').map((l) => `<text:p text:style-name="Footnote">${spaces(l)}</text:p>`).join('')}</text:note-body></text:note>`; }
      return c.type === 'rawInline' ? esc(c.attrs?.label ?? '') : '';
    }).join('');
  };
  const block = (n: Node, brk = false): string => {
    switch (n.type) {
      case 'paragraph': case 'heading': {
        const pb = (n.content ?? []).findIndex((c) => c.type === 'pageBreak');
        if (pb >= 0 && !slide) return block({ ...n, content: n.content!.slice(0, pb) }, brk) + block({ ...n, content: n.content!.slice(pb + 1) }, true);
        const w = paraOf(n, D), b = baseFor(n, D), a: string[] = [];
        if (w.align !== 'left') a.push(`fo:text-align="${w.align === 'right' ? 'end' : w.align}"`);
        if (w.indent) a.push(`fo:margin-left="${pt(w.indent)}"`);
        if (w.first) a.push(`fo:text-indent="${pt(w.first)}"`);
        if (slide || w.before !== b.before) a.push(`fo:margin-top="${pt(w.before)}"`);
        if (slide || w.after !== b.after) a.push(`fo:margin-bottom="${pt(w.after)}"`);
        if (w.line !== b.line) a.push(`fo:line-height="${Math.round(w.line * 100)}%"`);
        if (brk || n.attrs?.breakBefore) a.push('fo:break-before="page"');
        const props = (a.length ? `<style:paragraph-properties ${a.join(' ')}/>` : '') + (slide ? textProps({ font: b.font, size: b.size, color: b.color }) : '');
        const h = n.type === 'heading' ? n.attrs?.level ?? 1 : 0;
        const parent = slide ? '' : h ? `Heading_20_${h}` : 'Standard';
        const st = props ? au.get('paragraph', props, parent) : parent;
        return `<text:${h ? 'h' : 'p'} text:style-name="${st}"${h ? ` text:outline-level="${h}"` : ''}>${inline(n)}</text:${h ? 'h' : 'p'}>`;
      }
      case 'bulletList': case 'orderedList': {
        const st = n.type === 'bulletList' ? 'LBullet' : `LNum${({ a: 'a', A: 'UA', i: 'i', I: 'UI' } as Record<string, string>)[n.attrs?.type] ?? '1'}`;
        const start = n.attrs?.start ?? 1;
        return `<text:list text:style-name="${st}">${(n.content ?? []).map((it, i) => `<text:list-item${i === 0 && start > 1 ? ` text:start-value="${start}"` : ''}>${(it.content ?? []).map((c) => block(c)).join('')}</text:list-item>`).join('')}</text:list>`;
      }
      case 'blockquote': return (n.content ?? []).map((c) => block({ ...c, attrs: { ...c.attrs, indent: (c.attrs?.indent ?? 0) + 24 } })).join('');
      case 'codeBlock': return (n.content?.map((c) => c.text).join('') ?? '').split('\n').map((l) => block({ type: 'paragraph', attrs: { after: 0 }, content: l ? [{ type: 'text', text: l, marks: [{ type: 'code' }] }] : [] })).join('');
      case 'horizontalRule': return `<text:p text:style-name="${au.get('paragraph', '<style:paragraph-properties fo:border-bottom="0.75pt solid #a6a6a6"/>', slide ? '' : 'Standard')}"/>`;
      case 'image': return block({ type: 'paragraph', content: [n] });
      case 'rawBlock': return n.attrs?.label ? String(n.attrs.label).split('\n').map((l) => `<text:p>${esc(l)}</text:p>`).join('') : '';
      case 'table': return odfTable(n, D, au, slide);
      case 'toc': return `<text:table-of-content text:name="Contents${++au.notes}" text:protected="true"><text:table-of-content-source text:outline-level="3">${n.attrs?.title ? `<text:index-title-template>${esc(n.attrs.title)}</text:index-title-template>` : ''}</text:table-of-content-source><text:index-body>${n.attrs?.title ? `<text:index-title text:name="Contents_Head${au.notes}"><text:p text:style-name="Standard">${esc(n.attrs.title)}</text:p></text:index-title>` : ''}${au.toc.map((h) => `<text:p text:style-name="${au.get('paragraph', `<style:paragraph-properties fo:margin-left="${pt((h.level - 1) * 14)}" fo:margin-bottom="4pt"/>`, 'Standard')}">${spaces(h.text)}</text:p>`).join('')}</text:index-body></text:table-of-content>`;
      default: return '';
    }
  };
  return nodes.map((n) => block(n)).join('');
}
export function odfTable(t: Node, D: TextDefaults, au: AutoStyles, slide = false): string {
  const taken: Record<string, boolean> = {};
  const widths: number[] = [];
  let ncol = 1;
  const rows = (t.content ?? []).map((r, ri) => {
    let c = 0, x = '';
    const skip = () => { while (taken[`${ri},${c}`]) { x += '<table:covered-table-cell/>'; c++; } };
    for (const cell of r.content ?? []) {
      skip();
      const a = cell.attrs ?? {}, cs = a.colspan ?? 1, rs = a.rowspan ?? 1;
      (a.colwidth ?? []).forEach((w: number, i: number) => (widths[c + i] ||= w));
      const st = au.get('table-cell', slide
        ? `<style:graphic-properties draw:fill="${a.background ? 'solid' : 'none'}"${a.background ? ` draw:fill-color="${a.background}"` : ''}/><style:paragraph-properties fo:border="0.5pt solid #bfbfbf"/>`
        : `<style:table-cell-properties fo:padding="4pt" fo:border="0.5pt solid #bfbfbf"${a.background ? ` fo:background-color="${a.background}"` : ''}/>`, '', 'TC');
      x += `<table:table-cell table:style-name="${st}" office:value-type="string"${cs > 1 ? ` table:number-columns-spanned="${cs}"` : ''}${rs > 1 ? ` table:number-rows-spanned="${rs}"` : ''}>${odfBlocks(cell.content ?? [], D, au, slide)}</table:table-cell>`;
      for (let i = 0; i < rs; i++) for (let j = 0; j < cs; j++) if (i || j) taken[`${ri + i},${c + j}`] = true;
      c++;
    }
    skip();
    ncol = Math.max(ncol, c);
    return `<table:table-row>${x}</table:table-row>`;
  });
  // Word rejects tables whose columns have no width.
  const cols = Array.from({ length: ncol }, (_, i) => `<table:table-column table:style-name="${au.get('table-column', `<style:table-column-properties style:column-width="${pt((widths[i] || 600 / ncol) * 0.75)}"/>`, '', 'CO')}"/>`).join('');
  return `<table:table>${cols}${rows.join('')}</table:table>`;
}
const LISTS = (() => {
  const lv = (f: (i: number) => string) => Array.from({ length: 9 }, (_, i) => f(i + 1)).join('');
  const prop = (i: number) => `<style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" fo:text-indent="-18pt" fo:margin-left="${36 * i}pt"/></style:list-level-properties>`;
  const n = (name: string, f: string) => `<text:list-style style:name="${name}">${lv((i) => `<text:list-level-style-number text:level="${i}" style:num-suffix="." style:num-format="${f}">${prop(i)}</text:list-level-style-number>`)}</text:list-style>`;
  return `<text:list-style style:name="LBullet">${lv((i) => `<text:list-level-style-bullet text:level="${i}" text:bullet-char="•">${prop(i)}</text:list-level-style-bullet>`)}</text:list-style>${n('LNum1', '1')}${n('LNuma', 'a')}${n('LNumUA', 'A')}${n('LNumi', 'i')}${n('LNumUI', 'I')}`;
})();

const CHART_MIME = 'application/vnd.oasis.opendocument.chart';
export async function odfZip(ext: string, content: string, styles: string, au: AutoStyles, flat: boolean, settings = ''): Promise<Uint8Array> {
  const base = ({ odt: 'text', ott: 'text-template', fodt: 'text', ods: 'spreadsheet', ots: 'spreadsheet-template', fods: 'spreadsheet', odp: 'presentation', otp: 'presentation-template', fodp: 'presentation', odg: 'graphics', otg: 'graphics-template', fodg: 'graphics' } as Record<string, string>)[ext] ?? 'text';
  const mime = 'application/vnd.oasis.opendocument.' + base;
  const v = 'office:version="1.3"';
  if (flat) {
    let x = `${XML_HEAD}<office:document ${ODF_NS} ${v} office:mimetype="${mime}">${settings}${styles}${content}</office:document>`;
    // One automatic-styles element is allowed: fold the page layout into the content's.
    const m = /<office:automatic-styles>(.*?)<\/office:automatic-styles>/s.exec(styles)?.[1] ?? '';
    if (m) x = x.replace(/<office:automatic-styles>.*?<\/office:automatic-styles>/s, '').replace('<office:automatic-styles>', () => '<office:automatic-styles>' + m);
    const ms = /<office:master-styles>.*?<\/office:master-styles>/s.exec(x)?.[0];
    if (ms) x = x.replace(ms, '').replace('<office:body>', () => ms + '<office:body>');
    for (const { path, bytes } of au.media.values()) {
      const { bytesToB64 } = await import('./xml');
      x = x.replaceAll(new RegExp(`<draw:image xlink:href="${path.replace('.', '\\.')}"[^>]*/>`, 'g'), () => `<draw:image><office:binary-data>${bytesToB64(bytes)}</office:binary-data></draw:image>`);
    }
    au.objects.forEach((b, i) => { x = x.replace(new RegExp(`<draw:object xlink:href="\\./Object ${i + 1}"[^>]*/>`), () => `<draw:object><office:document ${v} office:mimetype="${CHART_MIME}">${b}</office:document></draw:object>`); });
    return new TextEncoder().encode(x);
  }
  const z = new JSZip();
  z.file('mimetype', mime, { compression: 'STORE' });
  z.file('content.xml', `${XML_HEAD}<office:document-content ${ODF_NS} ${v}>${content}</office:document-content>`);
  if (settings) z.file('settings.xml', `${XML_HEAD}<office:document-settings xmlns:ooo="http://openoffice.org/2004/office" ${ODF_NS} ${v}>${settings}</office:document-settings>`);
  z.file('styles.xml', `${XML_HEAD}<office:document-styles ${ODF_NS} ${v}>${styles}</office:document-styles>`);
  for (const { path, bytes } of au.media.values()) z.file(path, bytes, { createFolders: false });
  au.objects.forEach((b, i) => z.file(`Object ${i + 1}/content.xml`, `${XML_HEAD}<office:document-content ${ODF_NS} ${v}>${b}</office:document-content>`, { createFolders: false }));
  // Office ignores a chart that has no styles part, even an empty one.
  au.objects.forEach((_, i) => z.file(`Object ${i + 1}/styles.xml`, `${XML_HEAD}<office:document-styles ${ODF_NS} ${v}><office:styles/></office:document-styles>`, { createFolders: false }));
  const M = 'manifest:file-entry manifest:full-path';
  z.file('META-INF/manifest.xml', `${XML_HEAD}<manifest:manifest xmlns:manifest="${U}manifest:1.0" manifest:version="1.3"><${M}="/" manifest:version="1.3" manifest:media-type="${mime}"/><${M}="content.xml" manifest:media-type="text/xml"/><${M}="styles.xml" manifest:media-type="text/xml"/>${settings ? `<${M}="settings.xml" manifest:media-type="text/xml"/>` : ''}${[...au.media.values()].map((i) => `<${M}="${i.path}" manifest:media-type="${i.mime}"/>`).join('')}${au.objects.map((_, i) => `<${M}="Object ${i + 1}/" manifest:version="1.3" manifest:media-type="${CHART_MIME}"/><${M}="Object ${i + 1}/content.xml" manifest:media-type="text/xml"/><${M}="Object ${i + 1}/styles.xml" manifest:media-type="text/xml"/>`).join('')}</manifest:manifest>`, { createFolders: false });
  return z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

export async function writeOdt(d: DocData, ext = 'odt'): Promise<Uint8Array> {
  const au = new AutoStyles(), D = d.defaults, P = d.page;
  au.toc = headings(d.body);
  const hf = (k: 'header' | 'footer') => { const s = d[k]; return blankStrip(s) ? '' : `<style:${k}><text:p text:style-name="HF">${s!.map((x) => pieces(x).map((p) => (p === '{page}' ? '<text:page-number text:select-page="current">1</text:page-number>' : p === '{pages}' ? '<text:page-count>1</text:page-count>' : spaces(p))).join('')).join('<text:tab/>')}</text:p></style:${k}>`; };
  const wide = P.width - P.left - P.right, head = hf('header'), foot = hf('footer'), edge = (m: number, on: string) => pt(on ? m / 2 : m), rim = (k: string, m: number, on: string) => (on ? `<style:${k}-style><style:header-footer-properties fo:min-height="${pt(m / 2)}" fo:margin-${k === 'header' ? 'bottom' : 'top'}="0pt"/></style:${k}-style>` : '');
  const body = odfBlocks(d.body.content ?? [], D, au);
  const styles = `<office:styles><style:default-style style:family="paragraph"><style:paragraph-properties style:tab-stop-distance="36pt"/>${textProps({ font: D.font, size: D.size, color: D.color })}</style:default-style><style:style style:name="Standard" style:family="paragraph" style:class="text"><style:paragraph-properties fo:margin-top="0pt" fo:margin-bottom="${pt(D.after)}" fo:line-height="${Math.round(D.line * 100)}%"/></style:style>${Object.entries(HEADINGS)
    .map(([n, h]) => `<style:style style:name="Heading_20_${n}" style:display-name="Heading ${n}" style:family="paragraph" style:parent-style-name="Standard" style:next-style-name="Standard" style:default-outline-level="${n}" style:class="text"><style:paragraph-properties fo:margin-top="${h.before}pt" fo:margin-bottom="${h.after}pt" fo:keep-with-next="always"/><style:text-properties fo:font-size="${h.size}pt" fo:color="${h.color}"/></style:style>`)
    .join('')}<style:style style:name="Footnote" style:family="paragraph" style:parent-style-name="Standard" style:class="extra"><style:paragraph-properties fo:margin-bottom="0pt"/><style:text-properties fo:font-size="10pt"/></style:style><style:style style:name="HF" style:display-name="Header and footer" style:family="paragraph" style:parent-style-name="Standard" style:class="extra"><style:paragraph-properties fo:margin-bottom="0pt"><style:tab-stops><style:tab-stop style:position="${pt(wide / 2)}" style:type="center"/><style:tab-stop style:position="${pt(wide)}" style:type="right"/></style:tab-stops></style:paragraph-properties></style:style></office:styles><office:automatic-styles><style:page-layout style:name="pm1"><style:page-layout-properties fo:page-width="${pt(P.width)}" fo:page-height="${pt(P.height)}" style:print-orientation="${P.width > P.height ? 'landscape' : 'portrait'}" fo:margin-top="${edge(P.top, head)}" fo:margin-bottom="${edge(P.bottom, foot)}" fo:margin-left="${pt(P.left)}" fo:margin-right="${pt(P.right)}"/>${rim('header', P.top, head)}${rim('footer', P.bottom, foot)}</style:page-layout></office:automatic-styles><office:master-styles><style:master-page style:name="Standard" style:page-layout-name="pm1">${head}${foot}</style:master-page></office:master-styles>`;
  return odfZip(ext, `<office:automatic-styles>${au.xml()}${LISTS}</office:automatic-styles><office:body><office:text>${body}</office:text></office:body>`, styles, au, ext === 'fodt');
}

/* ---------- presentations and drawings ---------- */

const SMIL: Record<Transition, [string, string]> = { fade: ['fade', 'crossfade'], push: ['pushWipe', 'fromRight'], wipe: ['barWipe', 'leftToRight'], cover: ['slideWipe', 'fromRight'] };
export async function readOdp(bytes: Uint8Array): Promise<{ data: SlidesData; lossy: string[] }> {
  const o = await Odf.open(bytes);
  const sd = o.styleDoc ?? o.content;
  const pages = all(o.content, 'page').filter((p) => p.localName === 'page' && ['presentation', 'drawing'].includes(p.parentElement?.localName ?? ''));
  const masters = new Map(all(sd, 'master-page').map((m) => [attr(m, 'name') ?? '', m]));
  const m0 = masters.get(attr(pages[0], 'master-page-name') ?? '') ?? [...masters.values()][0];
  const pl = all(sd, 'page-layout').find((x) => attr(x, 'name') === attr(m0, 'page-layout-name'));
  const px = (v: string | null | undefined) => (len(v) ?? 0) / 0.75;
  const w = px(attr(kid(pl, 'page-layout-properties'), 'page-width')) || 1058, h = px(attr(kid(pl, 'page-layout-properties'), 'page-height')) || 595;
  const lossy = new Set<string>();
  const fillImage = (name: string | null) => { const f = all(sd, 'fill-image').find((x) => attr(x, 'name') === name); const href = attr(f, 'href'); const b = href && o.pkg?.bytes(href); return b ? `url("${dataUrl(href!, b)}") center/100% 100%` : null; };
  const fillOf = (st: Element[], def?: string): string | undefined => {
    let kind: string | null = null, col: string | null = null, img: string | null = null, grad: string | null = null;
    for (const s of st) for (const g of [kid(s, 'graphic-properties'), kid(s, 'drawing-page-properties')]) {
      kind = attr(g, 'fill') ?? kind; col = attr(g, 'fill-color') ?? col; img = attr(g, 'fill-image-name') ?? img; grad = attr(g, 'fill-gradient-name') ?? grad;
    }
    if (kind === 'none') return undefined;
    if (kind === 'bitmap') return fillImage(img) ?? def;
    if (kind === 'gradient') { const g = all(sd, 'gradient').find((x) => attr(x, 'name') === grad); return g ? `linear-gradient(${hex(attr(g, 'start-color')) ?? '#ffffff'}, ${hex(attr(g, 'end-color')) ?? '#ffffff'})` : def; }
    return kind === 'solid' || col ? hex(col) ?? def : def;
  };

  const shapes = (parent: Element, decor: boolean): SlideEl[] => kids(parent).flatMap((e): SlideEl[] => {
    if (e.localName === 'g') return shapes(e, decor);
    if (!['frame', 'custom-shape', 'rect', 'ellipse', 'circle', 'line', 'connector', 'path', 'polygon', 'polyline', 'text-box'].includes(e.localName)) return [];
    const cls = attr(e, 'class');
    if (decor && cls) return [];
    const st = [...o.chain('graphic', attr(e, 'style-name')), ...o.chain('presentation', e.getAttribute('presentation:style-name'))];
    let x = px(attr(e, 'x')), y = px(attr(e, 'y')), W = px(attr(e, 'width')), H = px(attr(e, 'height')), rot = 0, flipV = false;
    const tr = attr(e, 'transform');
    if (tr) {
      const r = /rotate\s*\((-?[\d.e-]+)/.exec(tr), t = /translate\s*\((-?[\d.]+\w+)[ ,]+(-?[\d.]+\w+)/.exec(tr);
      const a = r ? -parseFloat(r[1]) : 0;
      rot = Math.round((a * 180) / Math.PI);
      if (t) { const cx = W / 2, cy = H / 2; x = px(t[1]) + cx * Math.cos(a) - cy * Math.sin(a) - cx; y = px(t[2]) + cx * Math.sin(a) + cy * Math.cos(a) - cy; }
    }
    if (e.localName === 'line' || e.localName === 'connector') {
      const x1 = px(attr(e, 'x1')), x2 = px(attr(e, 'x2')), y1 = px(attr(e, 'y1')), y2 = px(attr(e, 'y2'));
      x = Math.min(x1, x2); y = Math.min(y1, y2); W = Math.abs(x2 - x1); H = Math.abs(y2 - y1); flipV = (x2 - x1) * (y2 - y1) < 0;
    }
    const base = { id: uid(), x: round(x), y: round(y), w: round(W), h: round(H), ...(rot ? { rot } : {}), ...(flipV ? { flipV } : {}) };
    const tbl = kid(e, 'table');
    if (tbl) { const t = o.table(tbl, SLIDE_DEFAULTS, true); return t ? [{ ...base, type: 'table', doc: { type: 'doc', content: [t] } }] : []; }
    const img = e.localName === 'frame' ? o.image(e) : null;
    if (img && !kid(e, 'object')) return [{ ...base, type: 'image', src: img }];
    const chart = e.localName === 'frame' ? o.chart(e) : null;
    if (chart) return [{ ...base, type: 'chart', chart }];
    if (kid(e, 'object') || kid(e, 'plugin')) { lossy.add('embedded objects'); return img ? [{ ...base, type: 'image', src: img }] : []; }
    const g = (n: string) => { let v: string | null = null; for (const s of st) v = attr(kid(s, 'graphic-properties'), n) ?? v; return v; };
    const box = kid(e, 'text-box') ?? e;
    if (attr(e, 'placeholder') === 'true' && !decor) return [{ ...base, type: 'shape', shape: 'rect', label: cls === 'title' ? 'Title' : 'Text', doc: { type: 'doc', content: [{ type: 'paragraph', attrs: { fontSize: cls === 'title' ? 36 : 22 } }] }, anchor: 'top', inset: [10, 5, 10, 5] }];
    const blocks = o.blocks(box, SLIDE_DEFAULTS, st, true);
    const et = attr(kid(e, 'enhanced-geometry'), 'type') ?? '';
    const custom = et && !/^(rectangle|mso-spt1|mso-spt202)$/.test(et) ? enhancedPath(kid(e, 'enhanced-geometry')!, W, H) : null;
    const known: ShapeKind = e.localName === 'ellipse' || e.localName === 'circle' || et === 'ellipse' ? 'ellipse' : e.localName === 'line' || e.localName === 'connector' ? 'line'
      : /round-rectangle/.test(et) ? 'roundRect' : /triangle/.test(et) ? 'triangle' : /diamond/.test(et) ? 'diamond' : /right-arrow/.test(et) ? 'rightArrow' : 'rect';
    const path = known === 'rect' && custom && !/^M0 0L100 0L100 100L0 100(L0 0)?Z$/.test(custom) ? custom : undefined;
    const round1 = path && (path.match(/-?[\d.]+ -?[\d.]+/g) ?? []).every((q) => { const [a, b] = q.split(' ').map(Number); return Math.abs(((a - 50) / 50) ** 2 + ((b - 50) / 50) ** 2 - 1) < 0.03; }) && !/[CQ]/.test(path);
    const shape: ShapeKind = round1 ? 'ellipse' : path ? 'path' : known;
    if ((known === 'rect' && et && !custom && !/rectangle|text|mso-spt/.test(et)) || ['path', 'polygon', 'polyline'].includes(e.localName)) lossy.add('some custom shapes (they become rectangles)');
    const isText = e.localName === 'frame';
    const stroke = g('stroke');
    const va = g('textarea-vertical-align');
    return [{
      ...base, type: 'shape', shape, ...(shape === 'path' ? { path } : {}), fill: shape === 'line' ? undefined : fillOf(st, isText ? undefined : '#729fcf'),
      ...(stroke === 'none' || (isText && !stroke) ? {} : { stroke: hex(g('stroke-color')) ?? '#3465a4', strokeW: Math.max(1, round(px(g('stroke-width')), 1)) }),
      doc: { type: 'doc', content: blocks.length ? blocks : [{ type: 'paragraph' }] },
      anchor: va === 'middle' ? 'middle' : va === 'bottom' ? 'bottom' : 'top', inset: ['left', 'top', 'right', 'bottom'].map((s, i) => (len(g('padding-' + s)) ?? [7.1, 3.5, 7.1, 3.5][i]) / 0.75) as any,
    }];
  });

  const slides = pages.map((p): Slide => {
    const m = masters.get(attr(p, 'master-page-name') ?? '');
    const bg = fillOf(o.chain('drawing-page', attr(p, 'style-name'))) ?? fillOf(o.chain('drawing-page', attr(m, 'style-name'))) ?? '#ffffff';
    // LibreOffice repeats the slide's own transition among its animations.
    if (all(p, 'par').some((x) => kids(x).some((c) => !['par', 'seq', 'transitionFilter'].includes(c.localName)))) lossy.add('animations');
    const inNotes = kids(kid(p, 'notes')), marked = inNotes.filter((e) => attr(e, 'class') === 'notes');
    const notes = inNotes.length ? (marked.length ? marked : inNotes).flatMap((e) => all(e, 'p')).map((x) => plainText({ type: 'doc', content: o.blocks(parseXml(`<x ${ODF_NS}>${toXml(x)}</x>`).documentElement, SLIDE_DEFAULTS, [], true) }).trimEnd()).join('\n').trim() : '';
    const smil = [...o.chain('drawing-page', attr(p, 'style-name')).map((s) => attr(kid(s, 'drawing-page-properties'), 'type')), attr(all(p, 'transitionFilter')[0], 'type')].filter(Boolean).pop(), transition = (Object.keys(SMIL) as Transition[]).find((k) => SMIL[k][0] === smil);
    // Master-page artwork is part of the slide's look; keep it as ordinary shapes.
    return { id: uid(), bg, ...(notes ? { notes } : {}), ...(transition ? { transition } : {}), els: [...(m ? shapes(m, true) : []), ...shapes(p, false)] };
  });
  return { data: { kind: 'slides', w: round(w), h: round(h), slides: slides.length ? slides : [{ id: uid(), bg: '#ffffff', els: [] }] }, lossy: [...lossy] };
}

export async function writeOdp(d: SlidesData, ext = 'odp'): Promise<Uint8Array> {
  const au = new AutoStyles();
  const drawing = /^f?o[dt]g$/.test(ext);
  const bgs: string[] = [];
  const P = (n: number) => pt(n * 0.75);
  /** CSS fills back to ODF: gradients and pictures need a named definition. */
  const fill = (f: string | undefined): string => {
    if (!f) return 'draw:fill="none"';
    if (f.startsWith('url(')) {
      const path = au.image(/url\("(.*?)"\)/s.exec(f)?.[1] ?? '');
      if (!path) return 'draw:fill="none"';
      const n = `Img${path.replace(/\W/g, '')}`;
      if (!bgs.some((b) => b.includes(`"${n}"`))) bgs.push(`<draw:fill-image draw:name="${n}" xlink:href="${path}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>`);
      return `draw:fill="bitmap" draw:fill-image-name="${n}" style:repeat="stretch"`;
    }
    if (f.includes('gradient')) {
      const c = f.match(/#[0-9a-f]{6}/gi) ?? ['#ffffff', '#ffffff'];
      bgs.push(`<draw:gradient draw:name="Grad${bgs.length}" draw:style="linear" draw:start-color="${c[0]}" draw:end-color="${c[c.length - 1]}" draw:start-intensity="100%" draw:end-intensity="100%" draw:angle="0" draw:border="0%"/>`);
      return `draw:fill="gradient" draw:fill-gradient-name="Grad${bgs.length - 1}"`;
    }
    return `draw:fill="solid" draw:fill-color="${hex(f) ?? '#ffffff'}"`;
  };
  const el = (e: SlideEl): string => {
    const rot = e.rot ? -((e.rot * Math.PI) / 180) : 0;
    let pos = `svg:x="${P(e.x)}" svg:y="${P(e.y)}"`;
    if (rot) {
      const a = -rot, cx = e.w / 2, cy = e.h / 2;
      pos = `draw:transform="rotate (${rot}) translate (${P(e.x + cx - (cx * Math.cos(a) - cy * Math.sin(a)))} ${P(e.y + cy - (cx * Math.sin(a) + cy * Math.cos(a)))})"`;
    }
    const box = `svg:width="${P(e.w)}" svg:height="${P(e.h)}" ${pos}`;
    if (e.type === 'raw') return '';
    if (e.type === 'image') {
      const path = au.image(e.src ?? '');
      return path ? `<draw:frame ${box}><draw:image xlink:href="${path}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>` : '';
    }
    if (e.type === 'chart') return `<draw:frame ${box}>${au.chart(e.chart!, e.w, e.h)}</draw:frame>`;
    if (e.type === 'table') return `<draw:frame ${box}>${odfTable(e.doc!.content![0], SLIDE_DEFAULTS, au, true)}</draw:frame>`;
    const ins = e.inset ?? [10, 5, 10, 5];
    const st = au.get('graphic', `<style:graphic-properties ${fill(e.fill)} ${e.stroke ? `draw:stroke="solid" svg:stroke-color="${hex(e.stroke)}" svg:stroke-width="${P(e.strokeW ?? 1)}"` : 'draw:stroke="none"'} draw:textarea-vertical-align="${e.anchor ?? 'top'}" fo:padding-left="${P(ins[0])}" fo:padding-top="${P(ins[1])}" fo:padding-right="${P(ins[2])}" fo:padding-bottom="${P(ins[3])}" draw:auto-grow-height="false" fo:wrap-option="wrap"/>`);
    if (e.shape === 'line') return `<draw:line draw:style-name="${st}" svg:x1="${P(e.x)}" svg:y1="${P(e.flipV ? e.y + e.h : e.y)}" svg:x2="${P(e.x + e.w)}" svg:y2="${P(e.flipV ? e.y : e.y + e.h)}"/>`;
    const text = odfBlocks(e.doc?.content ?? [], SLIDE_DEFAULTS, au, true);
    if ((e.shape ?? 'rect') === 'rect' && !e.fill && !e.stroke) return `<draw:frame draw:style-name="${st}" ${box}><draw:text-box>${text}</draw:text-box></draw:frame>`;
    const geo: Record<string, [string, string]> = {
      rect: ['rectangle', 'M 0 0 L 21600 0 21600 21600 0 21600 0 0 Z N'], roundRect: ['round-rectangle', 'M 3600 0 L 18000 0 Q 21600 0 21600 3600 L 21600 18000 Q 21600 21600 18000 21600 L 3600 21600 Q 0 21600 0 18000 L 0 3600 Q 0 0 3600 0 Z N'],
      ellipse: ['ellipse', 'U 10800 10800 10800 10800 0 360 Z N'], triangle: ['isosceles-triangle', 'M 10800 0 L 21600 21600 0 21600 10800 0 Z N'], diamond: ['diamond', 'M 10800 0 L 21600 10800 10800 21600 0 10800 10800 0 Z N'],
      rightArrow: ['right-arrow', 'M 0 5400 L 10800 5400 10800 0 21600 10800 10800 21600 10800 16200 0 16200 Z N'],
      path: ['non-primitive', (e.path ?? '').replace(/([MLCQZ])/g, ' $1 ').replace(/-?[\d.]+/g, (v) => String(Math.round(+v * 216))) + ' N'],
    };
    const [t, path] = geo[e.shape ?? 'rect'] ?? geo.rect;
    return `<draw:custom-shape draw:style-name="${st}" ${box}>${text}<draw:enhanced-geometry svg:viewBox="0 0 21600 21600" draw:type="${t}" draw:enhanced-path="${path}"/></draw:custom-shape>`;
  };
  const pages = d.slides.map((s, i) => `<draw:page draw:name="page${i + 1}" draw:style-name="${au.get('drawing-page', `<style:drawing-page-properties ${fill(s.bg)} draw:background-size="full"${s.transition ? ` presentation:transition-speed="medium" smil:type="${SMIL[s.transition][0]}" smil:subtype="${SMIL[s.transition][1]}"` : ''}/>`, '', 'dp')}" draw:master-page-name="Default">${[...(s.decor ?? []), ...s.els].map(el).join('')}${s.notes && !drawing ? `<presentation:notes><draw:frame presentation:class="notes" svg:x="60pt" svg:y="380pt" svg:width="480pt" svg:height="360pt"><draw:text-box>${s.notes.split('\n').map((l) => `<text:p>${spaces(l)}</text:p>`).join('')}</draw:text-box></draw:frame></presentation:notes>` : ''}</draw:page>`).join('');
  const styles = `<office:styles>${bgs.join('')}<style:default-style style:family="graphic"><style:paragraph-properties/><style:text-properties fo:font-size="18pt"/></style:default-style></office:styles><office:automatic-styles><style:page-layout style:name="PM1"><style:page-layout-properties fo:margin="0pt" fo:page-width="${P(d.w)}" fo:page-height="${P(d.h)}" style:print-orientation="${d.w > d.h ? 'landscape' : 'portrait'}"/></style:page-layout></office:automatic-styles><office:master-styles><style:master-page style:name="Default" style:page-layout-name="PM1"/></office:master-styles>`;
  const tag = drawing ? 'drawing' : 'presentation';
  return odfZip(ext, `<office:automatic-styles>${au.xml()}${LISTS}</office:automatic-styles><office:body><office:${tag}>${pages}</office:${tag}></office:body>`, styles, au, ext.startsWith('f'));
}
