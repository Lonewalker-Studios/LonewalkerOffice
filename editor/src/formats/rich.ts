import { chartSvg } from '../chart/svg';
import { HEADINGS, type Mark, type Node, type TextDefaults } from '../types';
import { esc } from './xml';

/** Fully resolved run formatting; the bridge between editor marks and each file format. */
export interface Run {
  b?: boolean; i?: boolean; u?: boolean; s?: boolean;
  color?: string; size?: number; font?: string; hl?: string;
  va?: 'sub' | 'super'; link?: string;
}
export interface Para { align?: string; indent?: number; first?: number; before?: number; after?: number; line?: number }

export function baseFor(node: Node | null, d: TextDefaults): Required<Pick<Run, 'color' | 'size' | 'font'>> & Required<Pick<Para, 'before' | 'after' | 'line'>> {
  const h = node?.type === 'heading' ? HEADINGS[node.attrs?.level ?? 1] : null;
  return {
    font: d.font, line: d.line, before: h?.before ?? 0, after: h?.after ?? d.after,
    size: node?.attrs?.fontSize ?? h?.size ?? d.size, color: h?.color ?? d.color,
  };
}

export function marksOf(r: Run, base: { color: string; size: number; font: string }): Mark[] {
  const m: Mark[] = [];
  if (r.link) m.push({ type: 'link', attrs: { href: r.link } });
  if (r.b) m.push({ type: 'bold' });
  if (r.i) m.push({ type: 'italic' });
  if (r.u && !r.link) m.push({ type: 'underline' });
  if (r.s) m.push({ type: 'strike' });
  if (r.va) m.push({ type: r.va === 'sub' ? 'subscript' : 'superscript' });
  if (r.hl) m.push({ type: 'highlight', attrs: { color: r.hl } });
  const st: Record<string, any> = {};
  if (r.color && r.color.toLowerCase() !== base.color.toLowerCase() && !(r.link && r.color === base.color)) st.color = r.color;
  if (r.size && Math.abs(r.size - base.size) > 0.01) st.fontSize = `${r.size}pt`;
  if (r.font && r.font !== base.font) st.fontFamily = r.font;
  if (Object.keys(st).length) m.push({ type: 'textStyle', attrs: st });
  return m;
}

export const toPt = (v: unknown): number | undefined => {
  const m = /^([\d.]+)\s*(pt|px|em|rem)?$/.exec(String(v ?? '').trim());
  if (!m) return undefined;
  const x = parseFloat(m[1]);
  return m[2] === 'px' || !m[2] ? x * 0.75 : m[2] === 'pt' ? x : x * 12;
};
export function hex(c: string | null | undefined): string | undefined {
  if (!c) return undefined;
  if (/^#[0-9a-f]{6}/i.test(c)) return c.slice(0, 7).toLowerCase();
  const s = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/i.exec(c);
  if (s) return `#${s[1]}${s[1]}${s[2]}${s[2]}${s[3]}${s[3]}`.toLowerCase();
  const m = /^rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)/.exec(c);
  if (m) return '#' + [m[1], m[2], m[3]].map((x) => (+x).toString(16).padStart(2, '0')).join('');
  const named: Record<string, string> = { black: '#000000', white: '#ffffff', red: '#ff0000', green: '#008000', blue: '#0000ff', yellow: '#ffff00' };
  return named[c.toLowerCase()];
}
export const cleanFont = (f?: string | null) => f?.split(',')[0].trim().replace(/^["']|["']$/g, '') || undefined;

export function runOf(marks: Mark[] | undefined, base: { color: string; size: number; font: string }): Run {
  const r: Run = { color: base.color, size: base.size, font: base.font };
  for (const m of marks ?? []) {
    const a = m.attrs ?? {};
    switch (m.type) {
      case 'bold': r.b = true; break;
      case 'italic': r.i = true; break;
      case 'underline': r.u = true; break;
      case 'strike': r.s = true; break;
      case 'subscript': r.va = 'sub'; break;
      case 'superscript': r.va = 'super'; break;
      case 'code': r.font = 'Consolas'; break;
      case 'link': r.link = a.href; break;
      case 'highlight': r.hl = hex(a.color) ?? '#ffff00'; break;
      case 'textStyle':
        if (a.color) r.color = hex(a.color) ?? r.color;
        if (a.fontSize) r.size = toPt(a.fontSize) ?? r.size;
        if (a.fontFamily) r.font = cleanFont(a.fontFamily) ?? r.font;
    }
  }
  return r;
}
export function paraOf(node: Node, d: TextDefaults): Required<Para> {
  const a = node.attrs ?? {}, b = baseFor(node, d);
  return {
    align: a.textAlign ?? 'left', indent: a.indent ?? 0, first: a.first ?? 0,
    before: a.before ?? b.before, after: a.after ?? b.after, line: a.line ?? b.line,
  };
}
/** Paragraph attributes that differ from the editor's defaults. */
export function paraAttrs(pr: Para, node: Node, d: TextDefaults): Record<string, any> {
  const b = baseFor(node, d), out: Record<string, any> = {};
  if (pr.align && pr.align !== 'left') out.textAlign = pr.align;
  if (pr.indent) out.indent = pr.indent;
  if (pr.first) out.first = pr.first;
  for (const k of ['before', 'after', 'line'] as const) if (pr[k] != null && Math.abs(pr[k]! - b[k]) > 0.01) out[k] = pr[k];
  return out;
}

/** Adjacent text with identical marks becomes one node. */
export function joinText(nodes: Node[]): Node[] {
  const out: Node[] = [];
  for (const n of nodes) {
    if (n.type === 'text' && !n.text) continue;
    const last = out[out.length - 1];
    if (n.type === 'text' && last?.type === 'text' && JSON.stringify(last.marks ?? []) === JSON.stringify(n.marks ?? [])) last.text += n.text!;
    else out.push({ ...n });
  }
  return out;
}

export interface ListInfo { ordered: boolean; level: number; type?: string; start?: number; key?: string }
/** Files store lists as flat, levelled paragraphs; the editor nests them. */
export function nestLists(items: { node: Node; list?: ListInfo }[]): Node[] {
  const out: Node[] = [];
  let stack: { list: Node; level: number; ordered: boolean; key?: string }[] = [];
  const make = (l: ListInfo): Node => ({
    type: l.ordered ? 'orderedList' : 'bulletList',
    ...(l.ordered ? { attrs: { start: l.start ?? 1, type: l.type && l.type !== '1' ? l.type : null } } : {}),
    content: [],
  });
  for (const { node, list } of items) {
    if (!list) { stack = []; out.push(node); continue; }
    while (stack.length && stack[stack.length - 1].level > list.level) stack.pop();
    let top = stack[stack.length - 1];
    if (top && top.level === list.level && (top.ordered !== list.ordered || top.key !== list.key)) { stack.pop(); top = stack[stack.length - 1]; }
    if (!top || top.level < list.level) {
      const l = make(list);
      if (top) top.list.content![top.list.content!.length - 1].content!.push(l);
      else out.push(l);
      top = { list: l, level: list.level, ordered: list.ordered, key: list.key };
      stack.push(top);
    }
    top.list.content!.push({ type: 'listItem', content: [node] });
  }
  return out;
}
export interface FlatItem { node: Node; list?: { ordered: boolean; level: number; type: string; start: number; index: number; id: number; first: boolean } }
/** The reverse of nestLists. Continuation paragraphs in an item come back with first=false. */
export function flattenLists(nodes: Node[]): FlatItem[] {
  const out: FlatItem[] = [];
  let ids = 0;
  const walk = (list: Node, level: number) => {
    const id = ++ids, ordered = list.type === 'orderedList';
    (list.content ?? []).forEach((item, index) => {
      (item.content ?? []).forEach((c, ci) => {
        if (c.type === 'bulletList' || c.type === 'orderedList') walk(c, level + 1);
        else out.push({ node: c, list: { ordered, level, type: list.attrs?.type ?? '1', start: list.attrs?.start ?? 1, index, id, first: ci === 0 } });
      });
    });
  };
  for (const n of nodes) {
    if (n.type === 'bulletList' || n.type === 'orderedList') walk(n, 0);
    else if (n.type === 'blockquote') for (const c of flattenLists(n.content ?? [])) out.push({ ...c, node: { ...c.node, attrs: { ...c.node.attrs, indent: (c.node.attrs?.indent ?? 0) + 24, quote: true } } });
    else out.push({ node: n });
  }
  return out;
}

export function plainText(n: Node | undefined): string {
  if (!n) return '';
  if (n.type === 'text') return n.text ?? '';
  if (n.type === 'hardBreak') return '\n';
  if (n.type === 'slideNum') return '#';
  const inner = (n.content ?? []).map(plainText);
  if (n.type === 'tableRow') return inner.map((t) => t.trim()).join('\t') + '\n';
  return inner.join('') + (n.type === 'paragraph' || n.type === 'heading' || n.type === 'codeBlock' ? '\n' : '');
}

const FALLBACK: Record<string, string> = {
  'aptos narrow': 'Calibri, Carlito, Arial, sans-serif', 'aptos display': 'Calibri, Carlito, Arial, sans-serif',
  calibri: 'Carlito, Arial, sans-serif', cambria: 'Caladea, Georgia, serif', aptos: 'Calibri, Carlito, Arial, sans-serif',
  'times new roman': 'Tinos, "Liberation Serif", serif', georgia: 'serif', garamond: 'Georgia, serif',
  consolas: '"Courier New", monospace', 'courier new': 'Cousine, monospace', courier: 'monospace',
};
export const fontStack = (f: string) => `"${f.replace(/["\\;<>{}]/g, '')}", ${FALLBACK[f.toLowerCase()] ?? 'Arial, sans-serif'}`;
export const safeHref = (h: unknown) => (/^(https?:|mailto:|tel:|#)/i.test(String(h ?? '')) ? String(h) : null);
const safeSrc = (s: unknown) => (/^data:image\//i.test(String(s ?? '')) ? String(s) : '');

export function paraCss(a: Record<string, any> = {}): string {
  const c: string[] = [];
  if (a.textAlign) c.push(`text-align:${a.textAlign}`);
  if (a.indent) c.push(`margin-left:${+a.indent}pt`);
  if (a.first) c.push(`text-indent:${+a.first}pt`);
  if (a.before != null) c.push(`margin-top:${+a.before}pt`);
  if (a.after != null) c.push(`margin-bottom:${+a.after}pt`);
  // Office's "single" spacing is the font's own line height, roughly 1.2em.
  if (a.line != null) c.push(`line-height:calc(${+a.line} * var(--lh, 1.2))`);
  if (a.fontSize) c.push(`font-size:${+a.fontSize}pt`);
  return c.join(';');
}

/** Render rich text as an HTML string: slide previews, printing, HTML export. Everything is escaped. */
export function toHtml(n: Node): string {
  const inner = () => (n.content ?? []).map(toHtml).join('');
  const a = n.attrs ?? {};
  const st = (s: string) => (s ? ` style="${esc(s)}"` : '');
  switch (n.type) {
    case 'text': {
      let h = esc(n.text);
      const css: string[] = [];
      for (const m of n.marks ?? []) {
        const t = ({ bold: 'strong', italic: 'em', underline: 'u', strike: 's', subscript: 'sub', superscript: 'sup', code: 'code' } as Record<string, string>)[m.type];
        if (t) h = `<${t}>${h}</${t}>`;
        else if (m.type === 'highlight') h = `<mark style="background-color:${esc(hex(m.attrs?.color) ?? '#ffff00')}">${h}</mark>`;
        else if (m.type === 'link' && safeHref(m.attrs?.href)) h = `<a href="${esc(m.attrs!.href)}">${h}</a>`;
        else if (m.type === 'textStyle') {
          if (hex(m.attrs?.color)) css.push(`color:${hex(m.attrs!.color)}`);
          if (toPt(m.attrs?.fontSize)) css.push(`font-size:${toPt(m.attrs!.fontSize)}pt`);
          if (m.attrs?.fontFamily) css.push(`font-family:${fontStack(cleanFont(m.attrs.fontFamily)!)}`);
        }
      }
      return css.length ? `<span${st(css.join(';'))}>${h}</span>` : h;
    }
    case 'paragraph': return `<p${st(paraCss(a))}>${inner() || '<br>'}</p>`;
    case 'heading': return `<h${+a.level || 1}${st(paraCss(a))}>${inner() || '<br>'}</h${+a.level || 1}>`;
    case 'bulletList': return `<ul>${inner()}</ul>`;
    case 'orderedList': return `<ol start="${+(a.start ?? 1)}"${a.type ? ` type="${esc(a.type)}"` : ''}>${inner()}</ol>`;
    case 'listItem': return `<li>${inner()}</li>`;
    case 'blockquote': return `<blockquote>${inner()}</blockquote>`;
    case 'codeBlock': return `<pre>${inner()}</pre>`;
    case 'horizontalRule': return '<hr>';
    case 'hardBreak': return '<br>';
    case 'pageBreak': return '<span class="page-break" style="display:block;break-after:page"></span>';
    case 'chart': return `<span class="chart">${chartSvg(a.chart, a.width || 480, a.height || 288)}</span>`;
    case 'image': return `<img src="${esc(safeSrc(a.src))}" alt="${esc(a.alt)}"${a.width ? ` width="${+a.width}"` : ''}${a.height ? ` height="${+a.height}"` : ''}>`;
    case 'table': {
      const widths = (n.content?.[0]?.content ?? []).flatMap((c) => c.attrs?.colwidth ?? Array(c.attrs?.colspan ?? 1).fill(null));
      const cols = widths.every(Boolean) && widths.length ? `<colgroup>${widths.map((w) => `<col style="width:${+w}px">`).join('')}</colgroup>` : '';
      return `<table>${cols}<tbody>${inner()}</tbody></table>`;
    }
    case 'tableRow': return `<tr>${inner()}</tr>`;
    case 'tableCell': case 'tableHeader': {
      const bg = hex(a.background);
      return `<td${a.colspan > 1 ? ` colspan="${+a.colspan}"` : ''}${a.rowspan > 1 ? ` rowspan="${+a.rowspan}"` : ''}${bg ? ` style="background-color:${bg}"` : ''}>${inner()}</td>`;
    }
    // Numbers and entries are filled in by docHtml, which sees the whole document.
    case 'footnote': return `<sup class="fn" data-text="${esc(a.text)}"></sup>`;
    case 'slideNum': return toHtml({ type: 'text', text: '\ue000', marks: n.marks }).replace('\ue000', '<span class="slide-num"></span>');
    case 'toc': return `<div class="toc" title="${esc(a.title)}"></div>`;
    case 'rawInline': case 'rawBlock': return a.label ? `<span class="raw">${esc(a.label)}</span>` : '';
    default: return inner();
  }
}
