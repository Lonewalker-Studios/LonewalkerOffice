import { generateJSON } from '@tiptap/core';
import { marked } from 'marked';
import { extensions } from '../doc/extensions';
import { docOf, newDoc, p, type DocData, type Node } from '../types';
import { docHtml, headings, notes } from './docparts';
import { fontStack, plainText } from './rich';
import { esc } from './xml';
import { decodeText } from './xlsx';

export function readText(b: Uint8Array): DocData {
  const lines = decodeText(b).replace(/^\ufeff/, '').replace(/\r\n?/g, '\n').replace(/\n$/, '').split('\n');
  return { ...newDoc(), defaults: { ...newDoc().defaults, after: 0 }, body: docOf(...lines.map(p)) };
}
/** Parsed inertly (scripts never run); anything the editor has no node for is dropped. */
export function readHtml(b: Uint8Array | string): DocData {
  const d = new DOMParser().parseFromString(typeof b === 'string' ? b : decodeText(b), 'text/html');
  d.querySelectorAll('script,style,head,template,noscript').forEach((e) => e.remove());
  const json = generateJSON(d.body.innerHTML, extensions) as Node;
  return { ...newDoc(), body: json.content?.length ? json : docOf() };
}
export const readMd = (b: Uint8Array) => readHtml(marked.parse(decodeText(b), { async: false }));

export const writeText = (d: DocData) => new TextEncoder().encode((d.body.content ?? []).map((n) => plainTextList(n, 0)).join('').replace(/\n/g, '\r\n'));
function plainTextList(n: Node, depth: number): string {
  if (n.type !== 'bulletList' && n.type !== 'orderedList') return plainText(n);
  return (n.content ?? []).map((it, i) => (it.content ?? []).map((c, k) => (c.type.endsWith('List') ? plainTextList(c, depth + 1) : '  '.repeat(depth) + (k ? '   ' : n.type === 'orderedList' ? `${(n.attrs?.start ?? 1) + i}. ` : '- ') + plainText(c))).join('')).join('');
}
export const DOC_CSS = `table{border-collapse:collapse;margin:0 0 8pt}td{border:1px solid #bfbfbf;padding:4px 7px;vertical-align:top}p,h1,h2,h3,h4,h5,h6{margin:0 0 8pt}h1{font-size:20pt}h2{font-size:16pt}h3{font-size:13pt}h1,h2,h3{font-weight:400;color:#1f3a5f}img{max-width:100%}blockquote{margin:0 0 0 24pt;color:#444}td p{margin:0}`;
export function writeHtml(d: DocData, title: string): Uint8Array {
  return new TextEncoder().encode(`<!DOCTYPE html>\n<html><head><meta charset="utf-8"><title>${esc(title)}</title><style>body{max-width:48em;margin:2em auto;padding:0 1em;font:${d.defaults.size}pt/${Math.round(d.defaults.line * 120) / 100} ${fontStack(d.defaults.font)}}${DOC_CSS}</style></head><body>\n${docHtml(d.body)}\n</body></html>`);
}
export function writeMd(d: DocData): Uint8Array {
  let fn = 0;
  const inline = (n: Node): string => (n.content ?? []).map((c) => {
    if (c.type === 'hardBreak') return '  \n';
    if (c.type === 'footnote') return `[^${++fn}]`;
    if (c.type === 'image') return `![${c.attrs?.alt ?? ''}](${c.attrs?.src})`;
    if (c.type !== 'text') return c.attrs?.label ?? '';
    let t = c.text!.replace(/([\\`*_[\]<>#|])/g, '\\$1');
    const has = (m: string) => c.marks?.find((x) => x.type === m);
    // Emphasis markers may not touch white space.
    const [, a, mid, z] = /^(\s*)([\s\S]*?)(\s*)$/.exec(t)!;
    if (!mid) return t;
    t = has('code') ? '`' + c.text!.trim() + '`' : mid;
    if (has('bold')) t = `**${t}**`; if (has('italic')) t = `*${t}*`; if (has('strike')) t = `~~${t}~~`;
    if (has('link')) t = `[${t}](${has('link')!.attrs!.href})`;
    return a + t + z;
  }).join('');
  const block = (n: Node, ind = ''): string => {
    switch (n.type) {
      case 'heading': return '#'.repeat(n.attrs?.level ?? 1) + ' ' + inline(n) + '\n\n';
      case 'bulletList': case 'orderedList': return (n.content ?? []).map((it, i) => { const m = n.type === 'bulletList' ? '- ' : `${(n.attrs?.start ?? 1) + i}. `; return ind + m + (it.content ?? []).map((c, k) => (c.type.endsWith('List') ? '\n' + block(c, ind + ' '.repeat(m.length)).replace(/\n+$/, '') : (k ? '\n\n' + ind + ' '.repeat(m.length) : '') + inline(c))).join('') + '\n'; }).join('') + (ind ? '' : '\n');
      case 'blockquote': return (n.content ?? []).map((c) => block(c)).join('').trimEnd().split('\n').map((l) => '> ' + l).join('\n') + '\n\n';
      case 'codeBlock': return '```\n' + plainText(n) + '```\n\n';
      case 'horizontalRule': return '---\n\n';
      case 'table': { const rows = (n.content ?? []).map((r) => '| ' + (r.content ?? []).map((c) => (c.content ?? []).map(inline).join(' ').replace(/\n/g, ' ')).join(' | ') + ' |'); const w = n.content?.[0]?.content?.length ?? 1; rows.splice(1, 0, '|' + ' --- |'.repeat(w)); return rows.join('\n') + '\n\n'; }
      case 'toc': return headings(d.body).map((h) => '  '.repeat(h.level - 1) + '- ' + h.text.replace(/([\\`*_[\]<>#|])/g, '\\$1')).join('\n') + '\n\n';
      case 'rawBlock': return n.attrs?.label ? n.attrs.label + '\n\n' : '';
      default: return inline(n) + '\n\n';
    }
  };
  return new TextEncoder().encode((d.body.content ?? []).map((n) => block(n)).join('').trimEnd() + '\n' + notes(d.body).map((t, i) => `\n[^${i + 1}]: ${t.replace(/\n/g, ' ')}\n`).join(''));
}
