/** Things a document has besides its running text: headings list, notes, header and footer. */
import type { Node, Strip } from '../types';
import { toHtml } from './rich';
import { esc } from './xml';

export const walk = (n: Node, f: (n: Node) => void) => { f(n); n.content?.forEach((c) => walk(c, f)); };
const words = (n: Node): string => (n.type === 'text' ? n.text ?? '' : n.type === 'hardBreak' ? ' ' : (n.content ?? []).map(words).join(''));
/** `i` counts every heading, empty ones too, so it can serve as an address. */
export function headings(body: Node, deep = 3) {
  const out: { i: number; level: number; text: string }[] = [];
  let i = 0;
  walk(body, (n) => { if (n.type !== 'heading') return; const text = words(n).trim(), level = n.attrs?.level ?? 1; if (text && level <= deep) out.push({ i, level, text }); i++; });
  return out;
}
export const notes = (body: Node) => { const out: string[] = []; walk(body, (n) => { if (n.type === 'footnote') out.push(n.attrs?.text ?? ''); }); return out; };
export const tocHtml = (list: ReturnType<typeof headings>, title = '') => (title ? `<p style="font-size:14pt;margin:0 0 6pt">${esc(title)}</p>` : '') + (list.length ? list.map((h) => `<p style="margin:0 0 4pt ${(h.level - 1) * 14}pt"><a href="#h-${h.i}">${esc(h.text)}</a></p>`).join('') : '<p>Headings in the document are listed here.</p>');
/** The document as a page: numbered notes with their text at the end, and a contents list that links to the headings. */
export function docHtml(body: Node): string {
  let i = 0, k = 0;
  const list = notes(body);
  return toHtml(body).replace(/<h([1-6])(?=[ >])/g, (m) => `${m} id="h-${i++}"`).replace(/<sup class="fn"[^>]*><\/sup>/g, () => `<sup>${++k}</sup>`).replace(/<div class="toc" title="([^"]*)"><\/div>/g, (_m, t) => `<div class="toc">${tocHtml(headings(body)).replace(/^/, t ? `<p style="font-size:14pt;margin:0 0 6pt">${t}</p>` : '')}</div>`)
    + (list.length ? `<div class="fn-list">${list.map((t, n) => `<p><sup>${n + 1}</sup> ${esc(t)}</p>`).join('')}</div>` : '');
}
export const blankStrip = (s: Strip | undefined) => !s || s.every((x) => !x.trim());
/** Split a header's text at its page number codes. */
export const pieces = (s: string) => s.split(/(\{pages?\})/).filter(Boolean);
/** Page headers and footers for printing, drawn in the margins. */
export function marginCss(header?: Strip, footer?: Strip, font = 'Calibri,Carlito,Arial,sans-serif'): string {
  const box = (at: string, s: string) => (s.trim() ? `@${at}{content:${pieces(s).map((p) => (p === '{page}' ? 'counter(page)' : p === '{pages}' ? 'counter(pages)' : `"${p.replace(/["\\<\n]/g, (c) => '\\' + c.charCodeAt(0).toString(16) + ' ')}"`)).join(' ')};font:10pt ${font};color:#444}` : '');
  return [header, footer].map((s, i) => (s ? ['left', 'center', 'right'].map((k, j) => box(`${i ? 'bottom' : 'top'}-${k}`, s[j])).join('') : '')).join('');
}
