import type { Strip } from '../types';
import { blankStrip, headings, pieces, walk } from './docparts';
import { A4, DOC_DEFAULTS, HEADINGS, type Chart, type DocData, type Node, type TextDefaults } from '../types';
import { chartLabel } from '../chart/model';
import { CT, Pkg } from './pkg';
import { baseFor, flattenLists, joinText, marksOf, nestLists, paraAttrs, paraOf, runOf, safeHref, type ListInfo, type Para, type Run } from './rich';
import { addChart, chartBook, chartGraphic, chartRid, dropCharts, readChart, schemeColors, setChartRid } from './ooxmlchart';
import { all, attr, dataUrl, esc, kid, kids, num, parseDataUrl, parseXml, round, toXml, XML_HEAD } from './xml';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS = `xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"`;

const HL: Record<string, string> = {
  yellow: '#ffff00', green: '#00ff00', cyan: '#00ffff', magenta: '#ff00ff', blue: '#0000ff', red: '#ff0000', darkBlue: '#000080', darkCyan: '#008080',
  darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000', darkYellow: '#808000', darkGray: '#808080', lightGray: '#c0c0c0', black: '#000000', white: '#ffffff',
};

/* ---------- styles ---------- */

class Styles {
  private map = new Map<string, Element>();
  private defR: Element | null; private defP: Element | null;
  normal = 'Normal';
  private fonts: Record<string, string> = {};
  private cache = new Map<string, { r: Run; p: Para; num?: Element }>();

  constructor(d: Document | undefined, theme: Document | undefined) {
    const root = d?.documentElement;
    this.defR = kid(root, 'docDefaults', 'rPrDefault', 'rPr');
    this.defP = kid(root, 'docDefaults', 'pPrDefault', 'pPr');
    for (const s of kids(root, 'style')) {
      this.map.set(attr(s, 'styleId') ?? '', s);
      if (attr(s, 'type') === 'paragraph' && on(s, 'default')) this.normal = attr(s, 'styleId') ?? 'Normal';
    }
    if (theme) {
      const f = all(theme, 'fontScheme')[0];
      this.fonts.minor = attr(kid(f, 'minorFont', 'latin'), 'typeface') ?? '';
      this.fonts.major = attr(kid(f, 'majorFont', 'latin'), 'typeface') ?? '';
    }
  }
  run(rPr: Element | null, base: Run): Run {
    const r = { ...base };
    for (const e of kids(rPr)) {
      const v = attr(e, 'val');
      switch (e.localName) {
        case 'b': r.b = truthy(v); break;
        case 'i': r.i = truthy(v); break;
        case 'strike': case 'dstrike': r.s = truthy(v); break;
        case 'u': r.u = v !== 'none'; break;
        case 'color': r.color = v && v !== 'auto' ? '#' + v.toLowerCase() : '#000000'; break;
        case 'sz': r.size = parseFloat(v ?? '') / 2 || r.size; break;
        case 'highlight': r.hl = v === 'none' ? undefined : HL[v ?? '']; break;
        case 'shd': { const f = attr(e, 'fill'); if (f && /^[0-9a-f]{6}$/i.test(f) && f.toLowerCase() !== 'ffffff') r.hl = '#' + f.toLowerCase(); break; }
        case 'vertAlign': r.va = v === 'subscript' ? 'sub' : v === 'superscript' ? 'super' : undefined; break;
        case 'rFonts': {
          const th = attr(e, 'asciiTheme') ?? attr(e, 'hAnsiTheme');
          const f = th ? this.fonts[th.startsWith('major') ? 'major' : 'minor'] : attr(e, 'ascii') ?? attr(e, 'hAnsi');
          if (f) r.font = f;
        }
      }
    }
    return r;
  }
  para(pPr: Element | null, base: Para): Para {
    const p = { ...base };
    const jc = attr(kid(pPr, 'jc'), 'val');
    if (jc) p.align = ({ both: 'justify', distribute: 'justify', end: 'right', start: 'left' } as Record<string, string>)[jc] ?? (['left', 'right', 'center'].includes(jc) ? jc : 'left');
    const ind = kid(pPr, 'ind');
    if (ind) {
      const l = num(ind, 'left') ?? num(ind, 'start');
      if (l != null) p.indent = l / 20;
      const h = num(ind, 'hanging'), f = num(ind, 'firstLine');
      if (h != null) p.first = -h / 20; else if (f != null) p.first = f / 20;
    }
    const sp = kid(pPr, 'spacing');
    if (sp) {
      const b = num(sp, 'before'), a = num(sp, 'after'), l = num(sp, 'line');
      if (b != null) p.before = b / 20;
      if (a != null) p.after = a / 20;
      if (l != null && (attr(sp, 'lineRule') ?? 'auto') === 'auto') p.line = round(l / 240, 3);
    }
    return p;
  }
  /** Formatting a style produces on its own, defaults and inheritance included. */
  resolve(id: string | null | undefined, seen = 0): { r: Run; p: Para; num?: Element } {
    const key = id ?? '';
    const hit = this.cache.get(key);
    if (hit) return hit;
    const s = this.map.get(key);
    let out: { r: Run; p: Para; num?: Element };
    if (!s) out = { r: this.run(this.defR, { font: 'Times New Roman', size: 10, color: '#000000' }), p: this.para(this.defP, { before: 0, after: 0, line: 1, align: 'left' }) };
    else {
      const parent = seen < 20 ? this.resolve(attr(kid(s, 'basedOn'), 'val'), seen + 1) : this.resolve('');
      out = { r: this.run(kid(s, 'rPr'), parent.r), p: this.para(kid(s, 'pPr'), parent.p), num: kid(s, 'pPr', 'numPr') ?? parent.num };
    }
    this.cache.set(key, out);
    return out;
  }
  charStyle(id: string | null, base: Run): Run {
    const chain: Element[] = [];
    for (let s = id ? this.map.get(id) : undefined; s && chain.length < 20; s = this.map.get(attr(kid(s, 'basedOn'), 'val') ?? '')) chain.unshift(s);
    return chain.reduce((r, s) => this.run(kid(s, 'rPr'), r), base);
  }
  level(id: string | null): number {
    for (let s = id ? this.map.get(id) : undefined, i = 0; s && i < 20; s = this.map.get(attr(kid(s, 'basedOn'), 'val') ?? ''), i++) {
      const m = /^heading (\d)$/i.exec(attr(kid(s, 'name'), 'val') ?? '');
      if (m) return Math.min(6, +m[1]);
      const o = num(kid(s, 'pPr', 'outlineLvl'), 'val');
      if (o != null && o < 6) return o + 1;
    }
    return 0;
  }
  headingId(level: number): string | null {
    for (const [id, s] of this.map) if ((attr(kid(s, 'name'), 'val') ?? '').toLowerCase() === `heading ${level}`) return id;
    return null;
  }
}
const truthy = (v: string | null) => v == null || !['0', 'false', 'none', 'off'].includes(v);
const on = (e: Element, a: string) => { const v = attr(e, a); return v != null && truthy(v); };

class Numbering {
  private abs = new Map<string, Element>(); private nums = new Map<string, Element>();
  counters: Record<string, number> = {};
  constructor(d: Document | undefined) {
    for (const a of kids(d?.documentElement, 'abstractNum')) this.abs.set(attr(a, 'abstractNumId') ?? '', a);
    for (const n of kids(d?.documentElement, 'num')) this.nums.set(attr(n, 'numId') ?? '', n);
  }
  level(numId: string, ilvl: number) {
    const n = this.nums.get(numId);
    const ov = kids(n, 'lvlOverride').find((l) => num(l, 'ilvl') === ilvl);
    const a = this.abs.get(attr(kid(n, 'abstractNumId'), 'val') ?? '');
    const lvl = kid(ov, 'lvl') ?? kids(a, 'lvl').find((l) => num(l, 'ilvl') === ilvl) ?? null;
    if (!lvl) return null;
    const fmt = attr(kid(lvl, 'numFmt'), 'val') ?? 'decimal';
    return {
      ordered: fmt !== 'bullet' && fmt !== 'none',
      type: ({ lowerLetter: 'a', upperLetter: 'A', lowerRoman: 'i', upperRoman: 'I' } as Record<string, string>)[fmt] ?? '1',
      start: num(kid(ov, 'startOverride'), 'val') ?? num(kid(lvl, 'start'), 'val') ?? 1,
    };
  }
}

/* ---------- reading ---------- */

export async function readDocx(bytes: Uint8Array): Promise<{ data: DocData; lossy: string[] }> {
  const pkg = await Pkg.open(bytes);
  const main = pkg.rel('', 'officeDocument') ?? 'word/document.xml';
  const doc = pkg.xml(main);
  const body = kid(doc?.documentElement, 'body');
  if (!body) throw new Error('This file has no document text in it.');
  const rels = new Map(pkg.rels(main).map((r) => [r.id, r]));
  const theme = pkg.xml(pkg.rel(main, 'theme'));
  const styles = new Styles(pkg.xml(pkg.rel(main, 'styles')), theme);
  const numbering = new Numbering(pkg.xml(pkg.rel(main, 'numbering')));
  const base = styles.resolve(styles.normal);
  const defaults: TextDefaults = {
    font: base.r.font ?? DOC_DEFAULTS.font, size: base.r.size ?? 11, after: base.p.after ?? 0, line: base.p.line ?? 1, color: base.r.color ?? '#000000',
  };
  const lossy = new Set<string>();

  let scheme: Record<string, string> | undefined;
  const picture = (d: Element): Node | null => {
    const cid = chartRid(d), part = cid && rels.get(cid)?.target;
    if (part) {
      let chart = null;
      try { chart = readChart(pkg.xml(part), (scheme ??= schemeColors(theme))); } catch { /* shown as a placeholder */ }
      const e = all(d, 'extent')[0];
      return chart && { type: 'chart', attrs: { chart, width: Math.round((num(e, 'cx') ?? 0) / 9525), height: Math.round((num(e, 'cy') ?? 0) / 9525), raw: toXml(d), was: JSON.stringify(chart) } };
    }
    const id = attr(all(d, 'blip')[0], 'embed');
    const rel = id ? rels.get(id) : null;
    const ext = all(d, 'extent')[0];
    if (!rel || rel.external || !ext || all(d, 'pic').length !== 1) return null;
    const b = pkg.bytes(rel.target);
    if (!b || /\.(emf|wmf|tiff?)$/i.test(rel.target)) return null;
    return {
      type: 'image',
      attrs: { src: dataUrl(rel.target, b), alt: attr(all(d, 'docPr')[0], 'descr') ?? '', width: Math.round((num(ext, 'cx') ?? 0) / 9525), height: Math.round((num(ext, 'cy') ?? 0) / 9525), raw: toXml(d) },
    };
  };
  const footText = new Map(kids(pkg.xml(pkg.rel(main, 'footnotes'))?.documentElement, 'footnote').map((f) => [attr(f, 'id') ?? '', kids(f).map((p) => all(p, 'r').map((r) => kids(r).map((c) => (c.localName === 't' ? c.textContent : c.localName === 'tab' ? '\t' : c.localName === 'br' ? '\n' : '')).join('')).join('')).join('\n').trim()]));
  const rawIn = (xml: string, label = ''): Node => ({ type: 'rawInline', attrs: { xml, label } });
  const LABEL: Record<string, string> = { drawing: 'Drawing', pict: 'Drawing', object: 'Embedded object', oMath: 'Equation', oMathPara: 'Equation', footnoteReference: '†', endnoteReference: '†', AlternateContent: 'Drawing', commentReference: '', sym: '•', ptab: '' };

  function inlines(p: Element, pBase: Run, headBase: { color: string; size: number; font: string }): Node[] {
    const out: Node[] = [];
    let field: { xml: string; code: string; text: string; nodes: Node[]; depth: number; inResult: boolean } | null = null;

    const emit = (n: Node, xml: string, text = '') => {
      if (field) { if (field.inResult) { field.nodes.push(n); field.text += text; } }
      else out.push(n);
    };
    const run = (r: Element, link?: string) => {
      const rPr = kid(r, 'rPr');
      const f = styles.run(rPr, styles.charStyle(attr(kid(rPr, 'rStyle'), 'val'), pBase));
      if (link) f.link = link;
      const rp = rPr ? toXml(rPr) : '';
      const wrap = (inner: string) => `<w:r xmlns:w="${W}">${rp}${inner}</w:r>`;
      if (kid(r, 'fldChar') || kid(r, 'instrText')) {
        const type = attr(kid(r, 'fldChar'), 'fldCharType');
        if (type === 'begin' && !field) field = { xml: '', code: '', text: '', nodes: [], depth: 0, inResult: false };
        if (!field) { out.push(rawIn(toXml(r))); return; }
        field.xml += toXml(r);
        if (type === 'begin') field.depth++;
        if (kid(r, 'instrText') && field.depth === 1) field.code += kid(r, 'instrText')!.textContent;
        if (type === 'separate' && field.depth === 1) field.inResult = true;
        if (type === 'end' && --field.depth === 0) {
          const done = field;
          field = null;
          const href = /^\s*HYPERLINK\s+"([^"]+)"/i.exec(done.code)?.[1];
          if (href && safeHref(href)) for (const n of done.nodes) out.push(n.type === 'text' ? { ...n, marks: [{ type: 'link', attrs: { href } }, ...(n.marks ?? []).filter((m) => m.type !== 'underline')] } : n);
          else out.push(rawIn(done.xml, done.text || (/FORMCHECKBOX/.test(done.code) ? '☐' : '')));
        }
        return;
      }
      if (field) (field as { xml: string }).xml += toXml(r);
      for (const c of kids(r)) {
        switch (c.localName) {
          case 't': emit({ type: 'text', text: c.textContent ?? '', marks: marksOf(f, headBase) }, '', c.textContent ?? ''); break;
          case 'tab': emit({ type: 'text', text: '\t', marks: marksOf(f, headBase) }, '', '\t'); break;
          case 'noBreakHyphen': emit({ type: 'text', text: '\u2011', marks: marksOf(f, headBase) }, '', '-'); break;
          case 'cr': emit({ type: 'hardBreak' }, ''); break;
          case 'br': {
            const t = attr(c, 'type');
            emit(t === 'page' ? { type: 'pageBreak' } : t === 'column' ? rawIn(wrap(toXml(c))) : { type: 'hardBreak' }, '');
            break;
          }
          case 'footnoteReference': { const t = footText.get(attr(c, 'id') ?? ''); emit(t != null && !attr(c, 'customMarkFollows') ? { type: 'footnote', attrs: { text: t, was: t, xml: wrap(toXml(c)) } } : rawIn(wrap(toXml(c)), '†'), ''); break; }
          case 'drawing': emit(picture(c) ?? rawIn(wrap(toXml(c)), 'Drawing'), ''); break;
          case 'rPr': case 'lastRenderedPageBreak': case 'softHyphen': case 'delText': case 'annotationRef': case 'footnoteRef': case 'endnoteRef': break;
          default: emit(rawIn(wrap(toXml(c)), LABEL[c.localName] ?? ''), '');
        }
      }
    };
    const walk = (el: Element, link?: string) => {
      for (const c of kids(el)) {
        switch (c.localName) {
          case 'pPr': case 'proofErr': case 'sdtPr': case 'sdtEndPr': case 'smartTagPr': break;
          case 'r': run(c, link); break;
          case 'hyperlink': {
            const rel = rels.get(attr(c, 'id') ?? '');
            const anchor = attr(c, 'anchor');
            const href = rel ? rel.target + (anchor ? '#' + anchor : '') : anchor ? '#' + anchor : undefined;
            walk(c, safeHref(href) ?? link);
            break;
          }
          case 'ins': case 'moveTo': lossy.add('tracked changes (they are accepted)'); walk(c, link); break;
          case 'del': case 'moveFrom': lossy.add('tracked changes (they are accepted)'); break;
          case 'smartTag': case 'sdt': case 'sdtContent': case 'customXml': case 'dir': case 'bdo': walk(c, link); break;
          case 'fldSimple': emit(rawIn(toXml(c), c.textContent ?? ''), '', c.textContent ?? ''); break;
          default:
            if (field) (field as { xml: string }).xml += toXml(c);
            else out.push(rawIn(toXml(c), LABEL[c.localName] ?? (c.localName.startsWith('oMath') ? 'Equation' : '')));
        }
      }
    };
    walk(p);
    if (field) {
      // Field continues in a later paragraph (e.g. a table of contents): keep its codes, show its text.
      const f = field as { xml: string; nodes: Node[] };
      const codes = kids(parseXml(`<x>${f.xml}</x>`).documentElement).filter((r) => kid(r, 'fldChar') || kid(r, 'instrText')).map(toXml).join('');
      out.push(rawIn(codes), ...f.nodes);
    }
    return joinText(out);
  }

  function paragraph(p: Element): { node: Node; list?: ListInfo } {
    const pPr = kid(p, 'pPr');
    const styleId = attr(kid(pPr, 'pStyle'), 'val') ?? styles.normal;
    const st = styles.resolve(styleId);
    const level = styles.level(styleId) || ((o) => (o != null && o < 6 ? o + 1 : 0))(num(kid(pPr, 'outlineLvl'), 'val'));
    const node: Node = level ? { type: 'heading', attrs: { level } } : { type: 'paragraph' };
    const pr = styles.para(pPr, st.p);
    const attrs: Record<string, any> = {};
    if (styleId !== styles.normal) attrs.pStyle = styleId;
    let list: ListInfo | undefined;
    const direct = kid(pPr, 'numPr');
    const np = direct ?? st.num;
    const numId = attr(kid(np, 'numId'), 'val') ?? attr(kid(st.num, 'numId'), 'val');
    if (numId && numId !== '0') {
      const ilvl = num(kid(np, 'ilvl'), 'val') ?? 0;
      const l = numbering.level(numId, ilvl);
      if (l) {
        attrs.numPr = `${numId}:${ilvl}`;
        if (!level) {
          const k = `${numId}:${ilvl}`;
          const c = (numbering.counters[k] ??= l.start);
          numbering.counters[k]++;
          for (const o of Object.keys(numbering.counters)) if (o.startsWith(numId + ':') && +o.split(':')[1] > ilvl) delete numbering.counters[o];
          list = { ordered: l.ordered, level: ilvl, type: l.type, start: c, key: numId };
          // The list itself supplies the indent.
          pr.indent = 0; pr.first = 0;
        }
      }
    }
    Object.assign(attrs, paraAttrs(pr, node, defaults));
    const sect = kid(pPr, 'sectPr');
    if (sect) attrs.sectPr = toXml(sect);
    if (kid(pPr, 'pageBreakBefore') && truthy(attr(kid(pPr, 'pageBreakBefore'), 'val'))) attrs.breakBefore = true;
    if (kid(pPr, 'pBdr')) attrs.pBdr = toXml(kid(pPr, 'pBdr')!);
    node.attrs = { ...node.attrs, ...attrs };
    if (!Object.keys(node.attrs).length) delete node.attrs;
    const content = inlines(p, st.r, baseFor(node, defaults));
    if (content.length) node.content = content;
    return { node, list };
  }

  function table(t: Element): Node {
    const grid = kids(kid(t, 'tblGrid'), 'gridCol').map((g) => Math.round((num(g, 'w') ?? 0) / 15));
    const open: (Node | null)[] = [];
    const rows = kids(t, 'tr').map((tr) => {
      let col = 0;
      const before = num(kid(tr, 'trPr', 'gridBefore'), 'val') ?? 0;
      const cells: Node[] = [];
      for (let i = 0; i < before; i++) { cells.push({ type: 'tableCell', content: [{ type: 'paragraph' }] }); open[col++] = null; }
      for (const tc of kids(tr).flatMap((c) => (c.localName === 'tc' ? [c] : c.localName === 'sdt' ? kids(kid(c, 'sdtContent'), 'tc') : []))) {
        const pr = kid(tc, 'tcPr');
        const span = num(kid(pr, 'gridSpan'), 'val') ?? 1;
        const vm = kid(pr, 'vMerge');
        if (vm && attr(vm, 'val') !== 'restart' && open[col]) {
          open[col]!.attrs!.rowspan++;
          col += span;
          continue;
        }
        const fill = attr(kid(pr, 'shd'), 'fill');
        const w = grid.slice(col, col + span);
        const cell: Node = {
          type: 'tableCell',
          attrs: { colspan: span, rowspan: 1, colwidth: w.length === span && w.every((x) => x > 0) ? w : null, background: fill && /^[0-9a-f]{6}$/i.test(fill) ? '#' + fill.toLowerCase() : null, props: pr ? toXml(pr) : null },
          content: blocks(tc),
        };
        if (!cell.content!.length) cell.content = [{ type: 'paragraph' }];
        for (let i = 0; i < span; i++) open[col + i] = i === 0 && vm ? cell : null;
        cells.push(cell);
        col += span;
      }
      return { type: 'tableRow', attrs: { props: kid(tr, 'trPr') ? toXml(kid(tr, 'trPr')!) : null }, content: cells } as Node;
    }).filter((r) => r.content!.length);
    return { type: 'table', attrs: { props: kid(t, 'tblPr') ? toXml(kid(t, 'tblPr')!) : null }, content: rows };
  }

  function blocks(parent: Element): Node[] {
    const items: { node: Node; list?: ListInfo }[] = [];
    const visit = (el: Element) => {
      for (const c of kids(el)) {
        switch (c.localName) {
          case 'p': items.push(paragraph(c)); break;
          case 'tbl': { const t = table(c); if (t.content!.length) items.push({ node: t }); break; }
          case 'sdt': {
            if (/Table of Contents/.test(attr(all(c, 'docPartGallery')[0], 'val') ?? ''))
              { const p = kids(kid(c, 'sdtContent'), 'p')[0]; items.push({ node: { type: 'toc', attrs: { xml: toXml(c), title: p && !all(p, 'fldChar').length ? all(p, 't').map((t) => t.textContent).join('') : '' } } }); }
            else visit(kid(c, 'sdtContent') ?? c);
            break;
          }
          case 'ins': case 'customXml': visit(c); break;
          case 'sectPr': case 'tcPr': case 'sdtPr': case 'customXmlPr': break;
          default: items.push({ node: { type: 'rawBlock', attrs: { xml: toXml(c), label: c.localName === 'altChunk' ? 'Embedded document' : '' } } });
        }
      }
    };
    visit(parent);
    return nestLists(items);
  }

  const content = blocks(body);
  // Remember the headings a contents list was made from, to tell when it is out of date.
  const list = JSON.stringify(headings({ type: 'doc', content }));
  walk({ type: 'doc', content }, (n) => { if (n.type === 'toc') n.attrs!.was = list; });
  const header = readStrip(pkg, main, body, 'header'), footer = readStrip(pkg, main, body, 'footer');
  const sect = kid(body, 'sectPr');
  const pg = kid(sect, 'pgSz'), mar = kid(sect, 'pgMar');
  const tw = (e: Element | null, n: string, d: number) => { const v = num(e, n); return v == null ? d : round(Math.abs(v) / 20, 1); };
  return {
    data: {
      kind: 'doc',
      body: { type: 'doc', content: content.length ? content : [{ type: 'paragraph' }] },
      page: { width: tw(pg, 'w', A4.width), height: tw(pg, 'h', A4.height), top: tw(mar, 'top', 72), right: tw(mar, 'right', 72), bottom: tw(mar, 'bottom', 72), left: tw(mar, 'left', 72) },
      defaults,
      ...(header.strip ? { header: header.strip } : {}), ...(footer.strip ? { footer: footer.strip } : {}), ...(header.rich || footer.rich ? { richHf: true } : {}),
    },
    lossy: [...lossy],
  };
}

/* ---------- headers and footers ---------- */

const sections = (body: Element) => all(body, 'sectPr').filter((s) => !s.parentElement || s.parentElement.localName !== 'sectPrChange');
/** The words of the ordinary header or footer. `rich` if it holds more than one line of text. */
function readStrip(pkg: Pkg, main: string, body: Element, kind: 'header' | 'footer'): { strip?: Strip; rich?: boolean } {
  const rels = new Map(pkg.rels(main).map((r) => [r.id, r.target])), ref = sections(body).flatMap((s) => kids(s, kind + 'Reference')).find((e) => (attr(e, 'type') ?? 'default') === 'default');
  const root = pkg.xml(rels.get(attr(ref, 'id') ?? ''))?.documentElement;
  if (!root) return {};
  const line = (p: Element): Strip => {
    let out = '';
    const tag = (c: string) => (/^\s*NUMPAGES\b/i.test(c) ? '{pages}' : /^\s*PAGE\b/i.test(c) ? '{page}' : ''), open: { code: string; shows: boolean; ours: boolean }[] = [];
    for (const e of Array.from(p.getElementsByTagName('*'))) {
      const f = open[open.length - 1], kind = e.localName === 'fldChar' ? attr(e, 'fldCharType') : null;
      if (e.localName === 'fldSimple') out += tag(attr(e, 'instr') ?? '');
      else if (kind === 'begin') open.push({ code: '', shows: false, ours: false });
      else if (kind === 'separate' && f) { f.shows = true; f.ours = !!tag(f.code); out += tag(f.code); }
      else if (kind === 'end' && f) { open.pop(); if (!f.shows) out += tag(f.code); }
      else if (e.localName === 'instrText' && f) f.code += e.textContent;
      else if (e.localName === 't') {
        // The number a page code last showed is not part of the words.
        let simple = false;
        for (let q = e.parentElement; q && q !== p; q = q.parentElement) if (q.localName === 'fldSimple' && tag(attr(q, 'instr') ?? '')) simple = true;
        if (!simple && open.every((x) => x.shows && !x.ours)) out += e.textContent;
      } else if ((e.localName === 'tab' && e.parentElement?.localName === 'r') || e.localName === 'ptab') out += '\t';
    }
    const t = out.split('\t'), jc = attr(kid(p, 'pPr', 'jc'), 'val');
    if (t.length === 1) return jc === 'center' ? ['', out, ''] : jc === 'right' || jc === 'end' ? ['', '', out] : [out, '', ''];
    return [t[0], t[1], t.slice(2).join(' ')];
  };
  const lines = all(root, 'p').map(line).filter((l) => l.some((x) => x.trim()));
  return { ...(lines[0] ? { strip: lines[0].map((x) => x.trim()) as Strip } : {}), rich: lines.length > 1 || ['drawing', 'pict', 'tbl', 'object'].some((n) => all(root, n).length > 0) };
}
function writeStrip(pkg: Pkg, main: string, kind: 'header' | 'footer', s: Strip | undefined, d: DocData): (sect: Element) => void {
  const wide = d.page.width - d.page.left - d.page.right, field = (n: string) => `<w:fldSimple w:instr=" ${n} "><w:r><w:t>1</w:t></w:r></w:fldSimple>`;
  let id = '';
  if (!blankStrip(s)) {
    const part = pkg.free(`word/${kind}`, '.xml'), tag = kind === 'header' ? 'hdr' : 'ftr';
    pkg.set(part, `${XML_HEAD}<w:${tag} ${NS}><w:p><w:pPr><w:tabs><w:tab w:val="center" w:pos="${Math.round(wide * 10)}"/><w:tab w:val="right" w:pos="${Math.round(wide * 20)}"/></w:tabs><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>${s!.map((x) => pieces(x).map((p) => (p === '{page}' ? field('PAGE') : p === '{pages}' ? field('NUMPAGES') : `<w:r><w:t xml:space="preserve">${esc(p)}</w:t></w:r>`)).join('')).join('<w:r><w:tab/></w:r>')}</w:p></w:${tag}>`);
    pkg.addType(part, CT + `wordprocessingml.${kind}+xml`);
    id = pkg.addRel(main, kind, part);
  }
  return (sect) => {
    for (const e of kids(sect, kind + 'Reference')) if ((attr(e, 'type') ?? 'default') === 'default') e.remove();
    if (!id) return;
    const e = sect.ownerDocument.createElementNS(W, `w:${kind}Reference`);
    e.setAttributeNS(W, 'w:type', 'default'); e.setAttributeNS(R, 'r:id', id);
    sect.insertBefore(e, sect.firstChild);
  };
}

/* ---------- writing ---------- */

function blankDocx(d: DocData): Pkg {
  const t = CT + 'wordprocessingml.';
  const pkg = Pkg.blank('word/document.xml', t + 'document.main+xml', { 'word/styles.xml': t + 'styles+xml', 'word/numbering.xml': t + 'numbering+xml', 'word/settings.xml': t + 'settings+xml' });
  pkg.addRel('word/document.xml', 'styles', 'word/styles.xml');
  pkg.addRel('word/document.xml', 'numbering', 'word/numbering.xml');
  pkg.addRel('word/document.xml', 'settings', 'word/settings.xml');
  const D = d.defaults;
  pkg.set('word/document.xml', `${XML_HEAD}<w:document ${NS}><w:body><w:sectPr><w:pgSz w:w="1" w:h="1"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`);
  pkg.set('word/settings.xml', `${XML_HEAD}<w:settings xmlns:w="${W}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`);
  pkg.set('word/numbering.xml', `${XML_HEAD}<w:numbering xmlns:w="${W}"></w:numbering>`);
  pkg.set('word/styles.xml', `${XML_HEAD}<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${esc(D.font)}" w:hAnsi="${esc(D.font)}" w:eastAsia="${esc(D.font)}" w:cs="${esc(D.font)}"/><w:color w:val="${D.color.slice(1)}"/><w:sz w:val="${Math.round(D.size * 2)}"/><w:szCs w:val="${Math.round(D.size * 2)}"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="${Math.round(D.after * 20)}" w:line="${Math.round(D.line * 240)}" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style><w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>${Object.entries(HEADINGS)
    .map(([n, h]) => `<w:style w:type="paragraph" w:styleId="Heading${n}"><w:name w:val="heading ${n}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="${h.before * 20}" w:after="${h.after * 20}"/><w:outlineLvl w:val="${+n - 1}"/></w:pPr><w:rPr><w:color w:val="${h.color.slice(1)}"/><w:sz w:val="${h.size * 2}"/><w:szCs w:val="${h.size * 2}"/></w:rPr></w:style>`)
    .join('')}</w:styles>`);
  return pkg;
}

/** Only what the paragraph's style doesn't already say. Element order follows the schema. */
function rPr(r: Run, b: Run): string {
  let x = '';
  if (r.font !== b.font) x += `<w:rFonts w:ascii="${esc(r.font)}" w:hAnsi="${esc(r.font)}" w:cs="${esc(r.font)}"/>`;
  const flag = (tag: string, v?: boolean, d?: boolean) => { if (!!v !== !!d) x += v ? `<w:${tag}/>` : `<w:${tag} w:val="0"/>`; };
  flag('b', r.b, b.b); flag('i', r.i, b.i); flag('strike', r.s, b.s);
  const color = r.link && r.color === b.color ? '#0563c1' : r.color;
  if (color !== b.color) x += `<w:color w:val="${color!.slice(1)}"/>`;
  if (r.size !== b.size) x += `<w:sz w:val="${Math.round(r.size! * 2)}"/><w:szCs w:val="${Math.round(r.size! * 2)}"/>`;
  if (!!(r.u || r.link) !== !!b.u) x += `<w:u w:val="${r.u || r.link ? 'single' : 'none'}"/>`;
  if (r.hl !== b.hl) x += `<w:shd w:val="clear" w:color="auto" w:fill="${r.hl ? r.hl.slice(1) : 'auto'}"/>`;
  if (r.va !== b.va) x += `<w:vertAlign w:val="${r.va === 'sub' ? 'subscript' : r.va === 'super' ? 'superscript' : 'baseline'}"/>`;
  return x ? `<w:rPr>${x}</w:rPr>` : '';
}

/** Workbooks for the charts that need one, made ahead because zipping is asynchronous. */
async function chartBooks(n: Node, out = new Map<Chart, Uint8Array>(), seen = new Set<string>()): Promise<Map<Chart, Uint8Array>> {
  if (n.type === 'chart' && n.attrs?.chart) {
    if (n.attrs.was !== JSON.stringify(n.attrs.chart) || seen.has(n.attrs.raw)) out.set(n.attrs.chart, await chartBook(n.attrs.chart));
    seen.add(n.attrs.raw);
  }
  for (const c of n.content ?? []) await chartBooks(c, out, seen);
  return out;
}
export async function writeDocx(d: DocData, origin?: Uint8Array, ext = 'docx'): Promise<Uint8Array> {
  const pkg = origin ? await Pkg.open(origin) : blankDocx(d);
  const main = pkg.rel('', 'officeDocument') ?? 'word/document.xml';
  const dx = pkg.xml(main)!;
  const body = kid(dx.documentElement, 'body')!;
  const styles = new Styles(pkg.xml(pkg.rel(main, 'styles')), pkg.xml(pkg.rel(main, 'theme')));
  const numPath = pkg.rel(main, 'numbering') ?? 'word/numbering.xml';
  const numDoc = pkg.xml(numPath) ?? parseXml(`<w:numbering xmlns:w="${W}"/>`);
  const oldNums = new Numbering(numDoc);
  let nextNum = Math.max(0, ...kids(numDoc.documentElement, 'num').map((n) => num(n, 'numId') ?? 0)) + 1;
  let nextAbs = Math.max(-1, ...kids(numDoc.documentElement, 'abstractNum').map((n) => num(n, 'abstractNumId') ?? 0)) + 1;
  const books = await chartBooks(d.body);
  const newAbs: string[] = [], newNums: string[] = [];
  let docPr = Math.max(0, ...all(dx, 'docPr').map((e) => num(e, 'id') ?? 0)) + 1000;
  const links = new Map<string, string>(), media = new Map<string, string>();

  const newList = (ordered: boolean, type: string, start: number) => {
    const fmt = ({ a: 'lowerLetter', A: 'upperLetter', i: 'lowerRoman', I: 'upperRoman' } as Record<string, string>)[type] ?? 'decimal';
    const lv = Array.from({ length: 9 }, (_, i) => `<w:lvl w:ilvl="${i}"><w:start w:val="${start}"/><w:numFmt w:val="${ordered ? fmt : 'bullet'}"/><w:lvlText w:val="${ordered ? `%${i + 1}.` : ['•', '◦', '▪'][i % 3]}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr></w:lvl>`).join('');
    newAbs.push(`<w:abstractNum xmlns:w="${W}" w:abstractNumId="${nextAbs}"><w:multiLevelType w:val="hybridMultilevel"/>${lv}</w:abstractNum>`);
    newNums.push(`<w:num xmlns:w="${W}" w:numId="${nextNum}"><w:abstractNumId w:val="${nextAbs++}"/></w:num>`);
    return nextNum++;
  };
  const shown = new Set<string>();
  const drawing = (a: Record<string, any>): string => {
    if (origin && a.raw) {
      const e = parseXml(a.raw).documentElement, first = a.raw;
      // An edited chart gets a fresh part (and workbook) in the same place on the page.
      if (a.chart && (a.was !== JSON.stringify(a.chart) || shown.has(a.raw))) { setChartRid(e, pkg.addRel(main, 'chart', addChart(pkg, 'word', a.chart, books.get(a.chart)))); a = { ...a, raw: toXml(e) }; }
      shown.add(first);
      const x = all(e, 'extent')[0];
      if (Math.round(num(x, 'cx')! / 9525) === a.width && Math.round(num(x, 'cy')! / 9525) === a.height) return a.raw;
      for (const s of [x, ...all(e, 'xfrm').map((f) => kid(f, 'ext')!)].filter(Boolean)) { s.setAttribute('cx', String(a.width * 9525)); s.setAttribute('cy', String(a.height * 9525)); }
      return toXml(e);
    }
    if (a.chart) {
      const n = docPr++;
      return `<w:drawing ${NS}><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${Math.round((a.width || 480) * 9525)}" cy="${Math.round((a.height || 288) * 9525)}"/><wp:docPr id="${n}" name="Chart ${n}" descr="${esc(chartLabel(a.chart))}"/><wp:cNvGraphicFramePr/>${chartGraphic(pkg.addRel(main, 'chart', addChart(pkg, 'word', a.chart, books.get(a.chart))))}</wp:inline></w:drawing>`;
    }
    const img = parseDataUrl(a.src ?? '');
    if (!img) return '';
    let id = media.get(a.src);
    if (!id) {
      const path = pkg.free('word/media/image', '.' + img.ext);
      pkg.set(path, img.bytes);
      pkg.addExt(img.ext, img.mime);
      id = pkg.addRel(main, 'image', path);
      media.set(a.src, id);
    }
    const cx = Math.round((a.width || 300) * 9525), cy = Math.round((a.height || 200) * 9525), n = docPr++;
    return `<w:drawing ${NS}><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${n}" name="Picture ${n}" descr="${esc(a.alt)}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${n}" name="Picture ${n}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`;
  };

  const strips = (['header', 'footer'] as const).filter((k) => { const old = readStrip(pkg, main, body, k).strip; return blankStrip(d[k]) ? !blankStrip(old) : JSON.stringify(old) !== JSON.stringify(d[k]); }).map((k) => writeStrip(pkg, main, k, d[k], d));
  /* Notes live in a part of their own, which also has to say how the line above them looks. */
  let footDoc: Document | null = null, footPart = pkg.rel(main, 'footnotes');
  const usedNotes = new Set<string>();
  const footnote = (a: Record<string, any>): string => {
    const words = String(a.text ?? '');
    if (origin && a.xml && a.was === words && !usedNotes.has(a.xml)) { usedNotes.add(a.xml); return a.xml; }
    if (!footDoc) {
      footDoc = pkg.xml(footPart) ?? null;
      if (!footDoc) { footPart = 'word/footnotes.xml'; footDoc = parseXml(`<w:footnotes ${NS}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote></w:footnotes>`); pkg.addRel(main, 'footnotes', footPart); pkg.addType(footPart, CT + 'wordprocessingml.footnotes+xml'); }
    }
    const id = Math.max(0, ...kids(footDoc.documentElement, 'footnote').map((f) => num(f, 'id') ?? 0)) + 1, up = '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>', small = '<w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr>';
    footDoc.documentElement.appendChild(footDoc.importNode(parseXml(`<w:footnote ${NS} w:id="${id}">${words.split('\n').map((l, i) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>${i ? '' : `<w:r>${up}<w:footnoteRef/></w:r>`}<w:r>${small}<w:t xml:space="preserve">${i ? '' : ' '}${esc(l)}</w:t></w:r></w:p>`).join('')}</w:footnote>`).documentElement, true));
    return `<w:r>${up}<w:footnoteReference w:id="${id}"/></w:r>`;
  };
  const toc = (a: Record<string, any>): string => {
    const list = headings(d.body);
    // Word redraws a list marked as out of date when it opens the file.
    if (origin && a.xml) return a.was === JSON.stringify(list) ? a.xml : a.xml.replace(/ w:dirty="\w+"/g, '').replace(/w:fldCharType="begin"/, 'w:fldCharType="begin" w:dirty="true"');
    const ch = (t: string, more = '') => `<w:r><w:fldChar w:fldCharType="${t}"${more}/></w:r>`, start = `${ch('begin', ' w:dirty="true"')}<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r>${ch('separate')}`;
    return `<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>${a.title ? `<w:p><w:r><w:rPr><w:sz w:val="28"/></w:rPr><w:t>${esc(a.title)}</w:t></w:r></w:p>` : ''}${(list.length ? list : [{ level: 1, text: '' }]).map((h, i) => `<w:p><w:pPr><w:spacing w:after="80"/><w:ind w:left="${(h.level - 1) * 280}"/></w:pPr>${i ? '' : start}<w:r><w:t xml:space="preserve">${esc(h.text)}</w:t></w:r></w:p>`).join('')}<w:p>${ch('end')}</w:p></w:sdtContent></w:sdt>`;
  };

  const inline = (nodes: Node[] | undefined, node: Node, base: Run): string => {
    const b = baseFor(node, d.defaults);
    let out = '';
    for (const n of nodes ?? []) {
      if (n.type === 'text') {
        const r = runOf(n.marks, b);
        const text = (n.text ?? '').split('\t').map((t) => (t ? `<w:t xml:space="preserve">${esc(t)}</w:t>` : '')).join('<w:tab/>');
        const x = `<w:r>${rPr(r, base)}${text}</w:r>`;
        const href = safeHref(r.link);
        if (!href) out += x;
        else if (href.startsWith('#')) out += `<w:hyperlink w:anchor="${esc(href.slice(1))}">${x}</w:hyperlink>`;
        else {
          if (!links.has(href)) links.set(href, pkg.addRel(main, 'hyperlink', href, true));
          out += `<w:hyperlink r:id="${links.get(href)}" xmlns:r="${R}">${x}</w:hyperlink>`;
        }
      } else if (n.type === 'hardBreak') out += '<w:r><w:br/></w:r>';
      else if (n.type === 'pageBreak') out += '<w:r><w:br w:type="page"/></w:r>';
      else if (n.type === 'image' || n.type === 'chart') { const g = drawing(n.attrs ?? {}); if (g) out += `<w:r>${g}</w:r>`; }
      else if (n.type === 'footnote') out += footnote(n.attrs ?? {});
      else if (n.type === 'rawInline') out += origin ? n.attrs?.xml ?? '' : n.attrs?.label ? `<w:r><w:t xml:space="preserve">${esc(n.attrs.label)}</w:t></w:r>` : '';
    }
    return out;
  };

  const para = (node: Node, numPr: string, lead = false): string => {
    const a = node.attrs ?? {};
    let sid: string | null = null;
    if (node.type === 'heading') sid = origin && a.pStyle && styles.level(a.pStyle) === a.level ? a.pStyle : styles.headingId(a.level ?? 1);
    else if (origin && a.pStyle && !styles.level(a.pStyle)) sid = a.pStyle;
    const st = styles.resolve(sid ?? styles.normal);
    const want = paraOf(node, d.defaults);
    let x = sid && sid !== styles.normal ? `<w:pStyle w:val="${esc(sid)}"/>` : '';
    if (a.breakBefore) x += '<w:pageBreakBefore/>';
    x += numPr;
    if (a.pBdr && origin) x += a.pBdr;
    const sp: string[] = [];
    if (want.before !== (st.p.before ?? 0)) sp.push(`w:before="${Math.round(want.before * 20)}"`);
    if (want.after !== (st.p.after ?? 0)) sp.push(`w:after="${Math.round(want.after * 20)}"`);
    if (want.line !== (st.p.line ?? 1)) sp.push(`w:line="${Math.round(want.line * 240)}" w:lineRule="auto"`);
    if (sp.length) x += `<w:spacing ${sp.join(' ')}/>`;
    if (!numPr && !lead && (want.indent !== (st.p.indent ?? 0) || want.first !== (st.p.first ?? 0)))
      x += `<w:ind w:left="${Math.round(want.indent * 20)}" ${want.first < 0 ? `w:hanging="${Math.round(-want.first * 20)}"` : `w:firstLine="${Math.round(want.first * 20)}"`}/>`;
    if (want.align !== (st.p.align ?? 'left')) x += `<w:jc w:val="${want.align === 'justify' ? 'both' : want.align}"/>`;
    if (node.type === 'heading' && !styles.level(sid)) x += `<w:outlineLvl w:val="${(a.level ?? 1) - 1}"/>`;
    if (a.sectPr && origin) { if (strips.length) { const e = parseXml(a.sectPr).documentElement; strips.forEach((f) => f(e)); x += toXml(e); } else x += a.sectPr; }
    return `<w:p>${x ? `<w:pPr>${x}</w:pPr>` : ''}${inline(node.content, node, st.r)}</w:p>`;
  };

  const tableXml = (t: Node): string => {
    const rows = t.content ?? [];
    // Lay the cells on a grid so row spans can be written as vertical merges.
    const grid: { cell: Node; first: boolean; start: boolean }[][] = rows.map(() => []);
    rows.forEach((r, ri) => {
      let c = 0;
      for (const cell of r.content ?? []) {
        while (grid[ri][c]) c++;
        const cs = cell.attrs?.colspan ?? 1, rs = cell.attrs?.rowspan ?? 1;
        for (let y = 0; y < rs && ri + y < rows.length; y++) for (let x = 0; x < cs; x++) grid[ri + y][c + x] = { cell, first: y === 0, start: x === 0 };
        c += cs;
      }
    });
    const cols = Math.max(1, ...grid.map((g) => g.length));
    const width = (d.page.width - d.page.left - d.page.right) / 0.75;
    const ws: number[] = Array(cols).fill(0);
    for (const row of grid) row.forEach((g, i) => { if (g?.start && g.cell.attrs?.colwidth) (g.cell.attrs.colwidth as number[]).forEach((w, k) => (ws[i + k] ||= w)); });
    const rest = Math.max(60, (width - ws.reduce((a, b) => a + b, 0)) / Math.max(1, ws.filter((w) => !w).length));
    const W15 = ws.map((w) => Math.round((w || rest) * 15));
    const line = (n: string) => `<w:${n} w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>`;
    const props = origin && t.attrs?.props ? t.attrs.props : `<w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(line).join('')}</w:tblBorders></w:tblPr>`;
    return `<w:tbl>${props}<w:tblGrid>${W15.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>${rows
      .map((r, ri) => {
        let x = '';
        for (let c = 0; c < cols; c++) {
          const g = grid[ri][c];
          if (!g) { x += `<w:tc><w:tcPr><w:tcW w:w="${W15[c]}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`; continue; }
          if (!g.start) continue;
          const a = g.cell.attrs ?? {}, cs = a.colspan ?? 1;
          const old = origin && a.props ? kids(parseXml(a.props).documentElement) : [];
          const keep = (...n: string[]) => old.filter((e) => n.includes(e.localName)).map(toXml).join('');
          const shd = a.background ? `<w:shd w:val="clear" w:color="auto" w:fill="${a.background.slice(1)}"/>` : '';
          x += `<w:tc><w:tcPr>${keep('cnfStyle')}<w:tcW w:w="${W15.slice(c, c + cs).reduce((p, q) => p + q, 0)}" w:type="dxa"/>${cs > 1 ? `<w:gridSpan w:val="${cs}"/>` : ''}${(a.rowspan ?? 1) > 1 ? `<w:vMerge${g.first ? ' w:val="restart"' : ''}/>` : ''}${keep('tcBorders')}${shd}${keep('noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign')}</w:tcPr>`;
          const inner = g.first ? blocks(g.cell.content ?? []) : '<w:p/>';
          x += `${inner}${/<\/w:p>$|<w:p\/>$/.test(inner) ? '' : '<w:p/>'}</w:tc>`;
        }
        return `<w:tr>${origin && r.attrs?.props ? r.attrs.props : ''}${x}</w:tr>`;
      })
      .join('')}</w:tbl>`;
  };

  function blocks(nodes: Node[]): string {
    let out = '';
    const ids = new Map<number, number>();
    for (const { node, list } of flattenLists(nodes)) {
      if (node.type === 'table') { out += tableXml(node); if (list || nodes[nodes.length - 1] === node) out += '<w:p/>'; continue; }
      if (node.type === 'toc') { out += toc(node.attrs ?? {}); continue; }
      if (node.type === 'rawBlock') { out += origin ? node.attrs?.xml ?? '' : ''; continue; }
      if (node.type === 'horizontalRule') { out += '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="A6A6A6"/></w:pBdr></w:pPr></w:p>'; continue; }
      if (node.type === 'image' || node.type === 'chart') { out += para({ type: 'paragraph', content: [node] }, ''); continue; }
      let n = '';
      const [oid, olv] = String(node.attrs?.numPr ?? '').split(':');
      const old = origin && oid ? oldNums.level(oid, +olv) : null;
      if (list?.first) {
        const lv = Math.min(8, list.level);
        if (old && +olv === lv && old.ordered === list.ordered && (!list.ordered || old.type === list.type)) n = `<w:numPr><w:ilvl w:val="${lv}"/><w:numId w:val="${oid}"/></w:numPr>`;
        else {
          if (!ids.has(list.id)) ids.set(list.id, newList(list.ordered, list.type, list.start));
          n = `<w:numPr><w:ilvl w:val="${lv}"/><w:numId w:val="${ids.get(list.id)}"/></w:numPr>`;
        }
      } else if (!list && node.type === 'heading' && old) n = `<w:numPr><w:ilvl w:val="${olv}"/><w:numId w:val="${oid}"/></w:numPr>`;
      else if (node.type !== 'heading' && !list && origin && node.attrs?.pStyle && styles.resolve(node.attrs.pStyle).num) n = '<w:numPr><w:numId w:val="0"/></w:numPr>';
      let nd = node;
      if (list && !list.first) nd = { ...node, attrs: { ...node.attrs, indent: (list.level + 1) * 36 } };
      if (node.type === 'codeBlock') nd = { type: 'paragraph', attrs: { ...node.attrs }, content: (node.content ?? []).flatMap((t) => (t.text ?? '').split('\n').flatMap((s, i) => [...(i ? [{ type: 'hardBreak' }] : []), ...(s ? [{ type: 'text', text: s, marks: [{ type: 'code' }] }] : [])])) };
      out += para(nd, n);
    }
    return out;
  }

  const xml = blocks(d.body.content ?? []);
  let sect = kids(body, 'sectPr').pop() ?? null;
  if (!sect) { sect = dx.createElementNS(W, 'w:sectPr'); }
  const ensure = (name: string) => { let e = kid(sect, name); if (!e) { e = dx.createElementNS(W, 'w:' + name); sect!.appendChild(e); } return e; };
  const tw = (e: Element, name: string, v: number) => { const t = Math.round(v * 20); if (Math.abs((num(e, name) ?? -1e9) - t) > 1) e.setAttributeNS(W, 'w:' + name, String(t)); };
  const pg = ensure('pgSz'), mar = ensure('pgMar');
  tw(pg, 'w', d.page.width); tw(pg, 'h', d.page.height);
  if (d.page.width > d.page.height) pg.setAttributeNS(W, 'w:orient', 'landscape'); else pg.removeAttributeNS(W, 'orient');
  tw(mar, 'left', d.page.left); tw(mar, 'right', d.page.right);
  if (Math.abs(num(mar, 'top') ?? 0) !== Math.round(d.page.top * 20)) tw(mar, 'top', d.page.top);
  if (Math.abs(num(mar, 'bottom') ?? 0) !== Math.round(d.page.bottom * 20)) tw(mar, 'bottom', d.page.bottom);
  strips.forEach((f) => f(sect!));
  if (footDoc) pkg.set(footPart!, footDoc);
  while (body.firstChild) body.removeChild(body.firstChild);
  body.appendChild(dx.createTextNode('@@BODY@@'));
  body.appendChild(sect);
  pkg.set(main, XML_HEAD + toXml(dx.documentElement).replace('@@BODY@@', () => xml));

  if (newAbs.length) {
    const root = numDoc.documentElement;
    const firstNum = kids(root).find((k) => k.localName === 'num' || k.localName === 'numIdMacAtCleanup') ?? null;
    for (const a of newAbs) root.insertBefore(numDoc.importNode(parseXml(a).documentElement, true), firstNum);
    const tail = kid(root, 'numIdMacAtCleanup');
    for (const n of newNums) root.insertBefore(numDoc.importNode(parseXml(n).documentElement, true), tail);
    pkg.set(numPath, numDoc);
    if (!pkg.rel(main, 'numbering')) { pkg.addRel(main, 'numbering', numPath); pkg.addType(numPath, CT + 'wordprocessingml.numbering+xml'); }
  }
  dropCharts(pkg, main);
  setOfficeType(pkg, main, 'word', ext);
  return pkg.save();
}

/** Word refuses a .docx whose content type says "template", and vice versa. */
export function setOfficeType(pkg: Pkg, main: string, app: 'word' | 'excel' | 'powerpoint', ext: string) {
  const macro = 'application/vnd.ms-';
  const types: Record<string, string> = {
    docx: CT + 'wordprocessingml.document.main+xml', dotx: CT + 'wordprocessingml.template.main+xml',
    docm: macro + 'word.document.macroEnabled.main+xml', dotm: macro + 'word.template.macroEnabledTemplate.main+xml',
    xlsx: CT + 'spreadsheetml.sheet.main+xml', xltx: CT + 'spreadsheetml.template.main+xml',
    xlsm: macro + 'excel.sheet.macroEnabled.main+xml', xltm: macro + 'excel.template.macroEnabled.main+xml',
    pptx: CT + 'presentationml.presentation.main+xml', potx: CT + 'presentationml.template.main+xml', ppsx: CT + 'presentationml.slideshow.main+xml',
    pptm: macro + 'powerpoint.presentation.macroEnabled.main+xml', potm: macro + 'powerpoint.template.macroEnabled.main+xml', ppsm: macro + 'powerpoint.slideshow.macroEnabled.main+xml',
  };
  if (types[ext]) pkg.setMainType(main, types[ext]);
  if (/^(docx|dotx|xlsx|xltx|pptx|potx|ppsx)$/.test(ext)) {
    // Macros are only allowed in the "m" formats.
    const vba = pkg.rels(main).find((r) => r.type === 'vbaProject');
    if (vba) { pkg.removeRel(main, vba.id); pkg.delete(vba.target); }
  }
}
